"""People / Contacts agent — a curated "speed dial" of people you contact often.

Contacts are stored server-side in people.json (gitignored, like the other JSON
state files) so they survive browser-cache clears and are available regardless
of which browser opens the dashboard. Each contact carries a display name and an
SMTP address; the frontend turns those into Teams call / Teams chat / Outlook
email deep links.

GAL resolution is best-effort and OOM-guard-safe: we resolve a typed name via
Namespace.CreateRecipient(...).Resolve() and read the SMTP address through the
whitelisted PR_SMTP_ADDRESS proptag (the same non-guarded path outlook_agent
uses for recipients). We deliberately avoid AddressEntry.GetExchangeUser()/
.Address / .Name, which trip Outlook's Object Model Guard on this managed device.
"""

import json
import logging
import time
from pathlib import Path

from agents.outlook_agent import (
    _com_apartment,
    _get_outlook,
    _recipient_smtp,
    _name_from_smtp,
)

logger = logging.getLogger("daily-hub")

_ROOT = Path(__file__).parent.parent
_PEOPLE_FILE = _ROOT / "people.json"


def _load() -> list[dict]:
    if not _PEOPLE_FILE.exists():
        return []
    try:
        data = json.loads(_PEOPLE_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except Exception as e:
        logger.warning("[people] failed to read %s: %s", _PEOPLE_FILE, e)
        return []


def _save(contacts: list[dict]) -> None:
    _PEOPLE_FILE.write_text(json.dumps(contacts, indent=2), encoding="utf-8")


def list_contacts() -> list[dict]:
    """Contacts in their stored order (drag-to-reorder persists this order)."""
    return _load()


def add_contact(name: str, email: str, external: bool = False,
                phone: str = "", im: str = "") -> dict:
    """Add a contact. Dedupes on email (case-insensitive); updates fields if changed.

    phone : optional telephone number (used for a tel: dial action).
    im    : optional Teams IM/SIP address; when set, Teams chat/call deep links
            target it instead of the email (useful for federated/external people
            whose Teams identity differs from their SMTP address).
    """
    name = (name or "").strip()
    email = (email or "").strip()
    phone = (phone or "").strip()
    im = (im or "").strip()
    if not email or "@" not in email:
        raise ValueError("A valid email address is required")
    if not name:
        name = _name_from_smtp(email)

    contacts = _load()
    for c in contacts:
        if (c.get("email") or "").lower() == email.lower():
            c["name"] = name
            c["external"] = external
            c["phone"] = phone
            c["im"] = im
            _save(contacts)
            return c

    contact = {
        "id": "pc-" + str(int(time.time() * 1000)),
        "name": name,
        "email": email,
        "external": external,
        "phone": phone,
        "im": im,
    }
    contacts.append(contact)
    _save(contacts)
    return contact


def delete_contact(contact_id: str) -> bool:
    contacts = _load()
    remaining = [c for c in contacts if c.get("id") != contact_id]
    if len(remaining) == len(contacts):
        return False
    _save(remaining)
    return True


def update_contact(contact_id: str, name: str, email: str, external: bool = False,
                   phone: str = "", im: str = "") -> dict:
    """Update every field of an existing contact (identified by id).

    Unlike add_contact this keeps the contact's id and list position, so an edit
    never reorders the list. The email may be changed; it must stay valid and
    must not collide with a *different* contact's email.
    """
    name = (name or "").strip()
    email = (email or "").strip()
    phone = (phone or "").strip()
    im = (im or "").strip()
    if not email or "@" not in email:
        raise ValueError("A valid email address is required")
    if not name:
        name = _name_from_smtp(email)

    contacts = _load()
    target = next((c for c in contacts if c.get("id") == contact_id), None)
    if target is None:
        raise KeyError("Contact not found")
    for c in contacts:
        if c is not target and (c.get("email") or "").lower() == email.lower():
            raise ValueError("Another contact already uses that email")

    target.update({"name": name, "email": email, "external": external,
                   "phone": phone, "im": im})
    _save(contacts)
    return target


def reorder(ordered_ids: list[str]) -> list[dict]:
    """Persist a new contact order. Ids not listed keep their relative order at the end."""
    contacts = _load()
    by_id = {c.get("id"): c for c in contacts}
    reordered = [by_id[i] for i in ordered_ids if i in by_id]
    seen = set(ordered_ids)
    reordered += [c for c in contacts if c.get("id") not in seen]
    _save(reordered)
    return reordered


def resolve_gal(query: str) -> dict:
    """Resolve a typed name/alias against the GAL without tripping the OOM guard.

    Returns {"found": bool, "name": str, "email": str, "ambiguous": bool}.
    Uses CreateRecipient().Resolve() + the whitelisted PR_SMTP_ADDRESS proptag;
    never touches guarded AddressEntry members.
    """
    query = (query or "").strip()
    if not query:
        return {"found": False, "name": "", "email": "", "ambiguous": False}

    with _com_apartment():
        ns = _get_outlook()
        try:
            recipient = ns.CreateRecipient(query)
            recipient.Resolve()
        except Exception as e:
            logger.info("[people] GAL resolve error for %r: %s", query, e)
            return {"found": False, "name": query, "email": "", "ambiguous": False}

        resolved = bool(getattr(recipient, "Resolved", False))
        # AmbiguousNames: when set, the alias matched multiple GAL entries.
        ambiguous = False
        try:
            ambiguous = not resolved and \
                len(getattr(recipient, "AmbiguousNames", []) or []) > 1
        except Exception:
            ambiguous = False

        if not resolved:
            return {"found": False, "name": query, "email": "", "ambiguous": ambiguous}

        email = _recipient_smtp(recipient)
        # Recipient.Name is guarded; derive a friendly name from the SMTP local part.
        name = _name_from_smtp(email) if email else query
        return {
            "found": bool(email),
            "name": name or query,
            "email": email,
            "ambiguous": False,
        }
