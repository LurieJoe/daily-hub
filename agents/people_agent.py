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
import threading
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
_GROUPS_FILE = _ROOT / "groups.json"
_RESOLVE_CACHE_FILE = _ROOT / "people_resolve_cache.json"

# Persistent GAL-resolution cache. Resolving a typed name against the directory
# via CreateRecipient().Resolve() trips Outlook's Object Model Guard on this
# managed device (the "access email address information" prompt). We can't avoid
# the prompt on a genuine directory lookup, but we only ever need it ONCE per
# person: the resolved {name,email} is cached to disk here and served from memory
# on every subsequent search, so previously-looked-up people never re-prompt.
# Only successful resolves are cached (negative results aren't, so someone who
# couldn't be resolved yet can still resolve later).
_resolve_cache: dict[str, dict] | None = None
_resolve_cache_lock = threading.Lock()


def _load_resolve_cache() -> dict[str, dict]:
    global _resolve_cache
    if _resolve_cache is not None:
        return _resolve_cache
    data: dict[str, dict] = {}
    if _RESOLVE_CACHE_FILE.exists():
        try:
            raw = json.loads(_RESOLVE_CACHE_FILE.read_text(encoding="utf-8"))
            if isinstance(raw, dict):
                data = {
                    str(k): v for k, v in raw.items()
                    if isinstance(v, dict) and v.get("email")
                }
        except Exception as e:  # noqa: BLE001
            logger.warning("[people] failed to read resolve cache: %s", e)
    _resolve_cache = data
    return _resolve_cache


def _cache_key(text: str) -> str:
    return (text or "").strip().lower()


def _resolve_cache_get(query: str) -> dict | None:
    """Return a cached {name, email} for a query token, or None (no COM/guard)."""
    key = _cache_key(query)
    if not key:
        return None
    hit = _load_resolve_cache().get(key)
    if hit and hit.get("email"):
        return {"name": hit.get("name") or _name_from_smtp(hit["email"]),
                "email": hit["email"]}
    return None


def _resolve_cache_put(query: str, entry: dict) -> None:
    """Persist a successful resolve under the query, the email, its alias and name."""
    email = (entry.get("email") or "").strip()
    if not email or "@" not in email:
        return
    name = (entry.get("name") or "").strip() or _name_from_smtp(email)
    cache = _load_resolve_cache()
    keys = {
        _cache_key(query),
        _cache_key(email),
        _cache_key(email.split("@", 1)[0]),
        _cache_key(name),
    }
    with _resolve_cache_lock:
        changed = False
        for k in keys:
            if k and cache.get(k, {}).get("email") != email:
                cache[k] = {"name": name, "email": email}
                changed = True
        if changed:
            try:
                _RESOLVE_CACHE_FILE.write_text(
                    json.dumps(cache, indent=2), encoding="utf-8")
            except Exception as e:  # noqa: BLE001
                logger.warning("[people] failed to write resolve cache: %s", e)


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
    # Purge this contact from any groups it belonged to so members stay valid.
    groups = _load_groups()
    changed = False
    for g in groups:
        members = g.get("memberIds", [])
        if contact_id in members:
            g["memberIds"] = [m for m in members if m != contact_id]
            changed = True
    if changed:
        _save_groups(groups)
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


# ── Groups: manual, ad-hoc collections of contacts for group chat/call/email ──
# Stored separately in groups.json (gitignored) as a list of
# {id, name, memberIds:[contactId,...]}. Members reference contact ids so a
# contact's details (email/im/name) always resolve from people.json.

def _load_groups() -> list[dict]:
    if not _GROUPS_FILE.exists():
        return []
    try:
        data = json.loads(_GROUPS_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except Exception as e:
        logger.warning("[people] failed to read %s: %s", _GROUPS_FILE, e)
        return []


def _save_groups(groups: list[dict]) -> None:
    _GROUPS_FILE.write_text(json.dumps(groups, indent=2), encoding="utf-8")


def list_groups() -> list[dict]:
    return _load_groups()


def add_group(name: str, member_ids: list[str] | None = None) -> dict:
    name = (name or "").strip() or "New Group"
    groups = _load_groups()
    group = {
        "id": "pg-" + str(int(time.time() * 1000)),
        "name": name,
        "memberIds": list(dict.fromkeys(member_ids or [])),
    }
    groups.append(group)
    _save_groups(groups)
    return group


def update_group(group_id: str, name: str | None = None,
                 member_ids: list[str] | None = None) -> dict:
    groups = _load_groups()
    target = next((g for g in groups if g.get("id") == group_id), None)
    if target is None:
        raise KeyError("Group not found")
    if name is not None and name.strip():
        target["name"] = name.strip()
    if member_ids is not None:
        target["memberIds"] = list(dict.fromkeys(member_ids))
    _save_groups(groups)
    return target


def delete_group(group_id: str) -> bool:
    groups = _load_groups()
    remaining = [g for g in groups if g.get("id") != group_id]
    if len(remaining) == len(groups):
        return False
    _save_groups(remaining)
    return True


def add_group_member(group_id: str, contact_id: str) -> dict:
    groups = _load_groups()
    target = next((g for g in groups if g.get("id") == group_id), None)
    if target is None:
        raise KeyError("Group not found")
    members = target.setdefault("memberIds", [])
    if contact_id and contact_id not in members:
        members.append(contact_id)
        _save_groups(groups)
    return target


def remove_group_member(group_id: str, contact_id: str) -> dict:
    groups = _load_groups()
    target = next((g for g in groups if g.get("id") == group_id), None)
    if target is None:
        raise KeyError("Group not found")
    members = target.setdefault("memberIds", [])
    if contact_id in members:
        target["memberIds"] = [m for m in members if m != contact_id]
        _save_groups(groups)
    return target


def resolve_gal(query: str) -> dict:
    """Resolve a typed name/alias against the GAL without tripping the OOM guard.

    Returns {"found": bool, "name": str, "email": str, "ambiguous": bool}.
    Uses CreateRecipient().Resolve() + the whitelisted PR_SMTP_ADDRESS proptag;
    never touches guarded AddressEntry members.
    """
    query = (query or "").strip()
    if not query:
        return {"found": False, "name": "", "email": "", "ambiguous": False}

    # Serve previously-resolved people from the persistent cache — no COM call,
    # so no Object Model Guard prompt for anyone already looked up once.
    cached = _resolve_cache_get(query)
    if cached:
        return {"found": True, "name": cached["name"], "email": cached["email"],
                "ambiguous": False}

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
        if email:
            _resolve_cache_put(query, {"name": name or query, "email": email})
        return {
            "found": bool(email),
            "name": name or query,
            "email": email,
            "ambiguous": False,
        }


def _resolve_one(ns, query: str) -> dict | None:
    """Exact-resolve a single name/alias in an already-open namespace -> {name,email} or None.

    Checks the persistent resolve cache first (no COM, no guard prompt); only
    falls through to a directory Resolve() — which trips the OOM guard — for
    names never successfully resolved before, then caches the result.
    """
    cached = _resolve_cache_get(query)
    if cached:
        return cached
    try:
        recipient = ns.CreateRecipient(query)
        recipient.Resolve()
    except Exception:
        return None
    if not bool(getattr(recipient, "Resolved", False)):
        return None
    email = _recipient_smtp(recipient)
    if not email or "@" not in email:
        return None
    result = {"name": _name_from_smtp(email) or query, "email": email}
    _resolve_cache_put(query, result)
    return result


def _search_outlook_contacts(ns, q: str, limit: int = 20) -> list[dict]:
    """Substring-search the user's own Outlook Contacts folder.

    Returns [{name, email}]; entries whose stored address is an Exchange (EX)
    address (or empty) come back with email="" so the caller can resolve them by
    exact name. Guard-safe: only reads properties of the user's OWN contact
    items (FullName/Email1Address), never GAL/other-user objects.
    """
    out: list[dict] = []
    try:
        folder = ns.GetDefaultFolder(10)  # olFolderContacts
        items = folder.Items
        it = items.GetFirst()
    except Exception as e:  # noqa: BLE001
        logger.info("[people] contacts folder unavailable: %s", e)
        return out
    while it is not None:
        try:
            if getattr(it, "Class", 0) == 40:  # olContact
                name = (getattr(it, "FullName", "") or "").strip()
                email = (getattr(it, "Email1Address", "") or "").strip()
                atype = (getattr(it, "Email1AddressType", "") or "").upper()
                if q in f"{name} {email}".lower():
                    if atype == "EX" or "@" not in email:
                        email = ""  # not a usable SMTP — resolve by name later
                    out.append({"name": name, "email": email})
        except Exception:
            pass
        if len(out) >= limit:
            break
        try:
            it = items.GetNext()
        except Exception:
            break
    return out


def search_local(query: str, teams_names: list[str] | None = None, limit: int = 20) -> list[dict]:
    """No-consent local people search.

    Fuzzy-discovers candidates from the user's Outlook Contacts folder and their
    recent Teams chat partners (teams_names), then resolves each to an
    authoritative SMTP via Outlook's GAL exact-resolve. Also exact-resolves the
    raw query itself. All within one COM apartment for speed.

    Returns [{name, email, jobTitle, department}] (job/dept blank — kept so the
    frontend's shared result renderer works). Deduped by email.
    """
    query = (query or "").strip()
    if len(query) < 2:
        return []
    q = query.lower()
    out: dict[str, dict] = {}

    def _add(entry: dict | None) -> None:
        if entry and entry.get("email"):
            out.setdefault(entry["email"].lower(),
                           {"name": entry["name"], "email": entry["email"],
                            "jobTitle": "", "department": ""})

    with _com_apartment():
        ns = _get_outlook()

        # 1) Resolve the query as a name, Exchange alias, or SIP/SMTP address.
        #    Outlook's Resolve() matches all three, so "Dan Andersen", "danderse",
        #    "danderse@microsoft.com" and "sip:danderse@microsoft.com" all work.
        sip = query[4:].strip() if query.lower().startswith("sip:") else query
        tokens = [query]
        if sip != query:
            tokens.append(sip)
        addr_form = "@" in sip
        if addr_form:
            alias = sip.split("@", 1)[0].strip()
            if alias:
                tokens.append(alias)
        for tok in tokens:
            # When the query is an address, skip the literal self-echo Outlook
            # returns for any well-formed SMTP and keep only the alias->GAL match.
            if addr_form and "@" in tok:
                continue
            _add(_resolve_one(ns, tok))

        # 2) Outlook Contacts folder substring matches.
        for c in _search_outlook_contacts(ns, q):
            email = c.get("email") or ""
            name = c.get("name") or ""
            if email and "@" in email:
                _add({"name": name or _name_from_smtp(email), "email": email})
            elif name:
                _add(_resolve_one(ns, name))

        # 3) Recent Teams chat partners whose display name matches -> resolve email.
        for nm in (teams_names or []):
            if len(out) >= limit:
                break
            if q in (nm or "").lower():
                _add(_resolve_one(ns, nm))

    return list(out.values())[:limit]
