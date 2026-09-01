"""Outlook Mail Agent — reads from local Outlook via COM automation (pywin32).

No Graph API permissions needed — reads directly from the desktop Outlook app.
"""

import asyncio
import contextlib
import json
import logging
import os
import re
import threading
import time
from datetime import datetime, timezone
from config import settings
from agents.base import BaseAgent

logger = logging.getLogger("daily-hub")

_MOVE_HISTORY_FILE = os.path.join(os.path.dirname(__file__), "..", "move_history.json")

# Serialize all Outlook COM access to prevent apartment-threading hangs.
# Multiple threads calling COM simultaneously (poll, get_inbox, delete,
# triage, calendar) can deadlock Outlook.
_outlook_com_lock = threading.Lock()

# Track recently deleted entry IDs so they don't reappear from COM/Deleted Items scans
_recently_deleted: dict[str, float] = {}  # entry_id → deletion timestamp
_DELETED_SUPPRESS_TTL = 120  # suppress for 2 minutes


@contextlib.contextmanager
def _com_apartment():
    """Serialize Outlook COM access AND pair CoInitialize with CoUninitialize.

    The dashboard runs continuously and reaches Outlook from a shared thread
    pool. Calling pythoncom.CoInitialize() without a matching CoUninitialize()
    leaks a COM apartment reference on each worker thread for the entire life
    of the server process — which over long uninterrupted runs degrades and
    eventually crashes Outlook. This context manager guarantees the pairing so
    the apartment is released after every COM operation.
    """
    import pythoncom
    with _outlook_com_lock:
        pythoncom.CoInitialize()
        try:
            yield
        finally:
            pythoncom.CoUninitialize()


def _get_outlook():
    """Get Outlook COM object. Outlook must be running.

    Caller MUST be inside a ``_com_apartment()`` block (which holds the lock
    and owns CoInitialize/CoUninitialize).
    """
    import win32com.client
    return win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")


def _com_serialized(fn):
    """Decorator: run a COM-calling function inside a balanced COM apartment."""
    import functools
    @functools.wraps(fn)
    def wrapper(*args, **kwargs):
        with _com_apartment():
            return fn(*args, **kwargs)
    return wrapper


# --- Object Model Guard bypass ------------------------------------------------
# Reading MailItem.SenderEmailAddress / Recipient.Address / CurrentUser.Address
# trips Outlook's "A program is trying to access e-mail address information"
# security prompt (the Object Model Guard). On managed devices the Policies
# registry hive that normally suppresses it is GPO-locked, so we avoid tripping
# the guard entirely: the equivalent SMTP addresses are read through
# PropertyAccessor MAPI proptags, which are NOT on the guarded-property list.
# These proptags also return the true SMTP address for Exchange senders (whose
# SenderEmailAddress is an X.500 legacyExchangeDN), so the data is better too.
_PR_SENDER_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"
_PR_SENT_REPRESENTING_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D02001F"
_PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001F"

_current_user_upn_cache: str | None = None
_graph_id_by_entry_id: dict[str, str] = {}
_graph_inbox_folder_id: str | None = None


def _sender_smtp(msg, default: str = "unknown", allow_representing: bool = False) -> str:
    """Sender SMTP address without tripping the OOM address-information guard.

    Only PR_SENDER_SMTP (0x5D01001F) is read — it is whitelisted and never
    prompts. PR_SENT_REPRESENTING_SMTP (0x5D02001F) is deliberately NOT read:
    it is on the Object Model Guard's protected address-info list and pops the
    "A program is trying to access email address information" modal on this
    managed device. Because the dashboard reads senders on always-on paths
    (60s inbox poll + the Outlook tile's periodic refresh), reading it fell
    through to the guarded proptag whenever PR_SENDER_SMTP was empty and blocked
    a COM worker thread on the modal — the recurring "on its own" prompt.

    When PR_SENDER_SMTP is empty we return ``default``. Mail MCP enrichment
    supplies the human-readable sender name on inbox and message-detail paths.

    ``allow_representing`` is retained for call-site compatibility but is a
    no-op: the representing proptag is never read regardless of its value.
    """
    _ = allow_representing  # intentionally unused; representing SMTP is guarded
    try:
        pa = msg.PropertyAccessor
    except Exception:
        return default
    try:
        val = pa.GetProperty(_PR_SENDER_SMTP)
    except Exception:
        return default
    if val and "@" in str(val):
        return str(val)
    return default


def _graph_sender(message: dict) -> tuple[str, str]:
    sender = message.get("from") or message.get("sender") or {}
    email = sender.get("emailAddress", {}) if isinstance(sender, dict) else {}
    return email.get("address", "") or "", email.get("name", "") or ""


def _graph_mail_record(message: dict) -> dict:
    graph_id = message.get("id", "")
    if graph_id:
        _graph_id_by_entry_id[graph_id] = graph_id
    address, name = _graph_sender(message)
    subject = message.get("subject") or "(no subject)"
    lowered = subject.casefold()
    is_response = lowered.startswith(("accepted:", "declined:", "tentative:"))
    response_type = (
        "accepted" if lowered.startswith("accepted:")
        else "declined" if lowered.startswith("declined:")
        else "tentative" if lowered.startswith("tentative:")
        else ""
    )
    is_cancellation = lowered.startswith(("[cancelled]", "[canceled]", "cancelled:", "canceled:"))
    preview = message.get("bodyPreview", "") or ""
    return {
        "id": graph_id,
        "subject": subject,
        "conversationTopic": "",
        "conversationIndex": message.get("conversationIndex", "") or "",
        "from": {"emailAddress": {"address": address, "name": name}},
        "receivedDateTime": message.get("receivedDateTime", "") or "",
        "bodyPreview": preview,
        "isRead": bool(message.get("isRead", False)),
        "isMeetingRequest": False,
        "isMeetingResponse": is_response,
        "meetingResponseType": response_type,
        "isCancellation": is_cancellation,
        "meetingInfo": {},
        "body": {"content": preview, "contentType": "text"},
        "hasMention": False,
        "inDeletedItems": False,
    }


async def _get_graph_inbox(top: int = 20, skip: int = 0) -> list[dict]:
    from agents.mail_mcp import search_messages
    from datetime import timedelta

    global _graph_inbox_folder_id
    if not _graph_inbox_folder_id:
        recent = await search_messages(
            "?$select=id,parentFolderId,from,subject,receivedDateTime"
            "&$orderby=receivedDateTime desc&$top=50",
            prefer_text_body=True,
        )
        folder_counts: dict[str, int] = {}
        for message in recent:
            folder_id = message.get("parentFolderId", "")
            if folder_id:
                folder_counts[folder_id] = folder_counts.get(folder_id, 0) + 1
        if not folder_counts:
            raise RuntimeError("Could not identify the Inbox folder")
        _graph_inbox_folder_id = max(folder_counts, key=folder_counts.get)
        logger.info(
            "[outlook] Identified Graph Inbox folder from recent-mail distribution"
        )

    page_size = min(max(top + skip, 1), 50)
    recent_cutoff = (
        datetime.now(timezone.utc) - timedelta(days=14)
    ).isoformat(timespec="seconds").replace("+00:00", "Z")
    query = (
        "?$select=id,conversationIndex,from,sender,subject,receivedDateTime,"
        "isRead,bodyPreview&$filter="
        f"receivedDateTime ge {recent_cutoff} and "
        f"parentFolderId eq '{_graph_inbox_folder_id}'"
        f"&$orderby=receivedDateTime desc&$top={page_size}"
    )
    messages = await search_messages(query, prefer_text_body=True)
    records = [_graph_mail_record(message) for message in messages]
    deleted_meetings = await asyncio.to_thread(_get_deleted_meeting_updates_sync)
    if deleted_meetings:
        deleted_meetings = await _enrich_mail_records(
            deleted_meetings,
            "?$select=id,from,sender,subject,receivedDateTime,isRead,bodyPreview"
            "&$orderby=receivedDateTime desc&$top=50",
        )
        existing_ids = {record.get("id") for record in records}
        records.extend(
            record for record in deleted_meetings
            if record.get("id") not in existing_ids
        )
    records.sort(key=lambda item: item.get("receivedDateTime", ""), reverse=True)
    return records[skip:skip + top]


@_com_serialized
def _get_deleted_meeting_updates_sync() -> list[dict]:
    """Read only recent meeting updates/cancellations from Deleted Items."""
    from datetime import timedelta

    ns = _get_outlook()
    deleted = ns.GetDefaultFolder(3)
    messages = deleted.Items
    messages.Sort("[ReceivedTime]", True)
    cutoff = datetime.now() - timedelta(days=7)
    results = []

    for i in range(min(25, messages.Count)):
        msg = messages.Item(i + 1)
        try:
            received = msg.ReceivedTime
            if received < cutoff:
                break
            message_class = getattr(msg, "MessageClass", "") or ""
            is_request = message_class == "IPM.Schedule.Meeting.Request"
            is_cancellation = message_class == "IPM.Schedule.Meeting.Canceled"
            if not (is_request or is_cancellation):
                continue
            results.append({
                "id": msg.EntryID,
                "subject": msg.Subject or "(no subject)",
                "conversationTopic": "",
                "conversationIndex": "",
                "from": {"emailAddress": {"address": "", "name": ""}},
                "receivedDateTime": _com_date_to_iso(received),
                "bodyPreview": "",
                "isRead": msg.UnRead is False,
                "isMeetingRequest": is_request,
                "isMeetingResponse": False,
                "meetingResponseType": "",
                "isCancellation": is_cancellation,
                "meetingInfo": {},
                "body": {"content": "", "contentType": "text"},
                "hasMention": False,
                "inDeletedItems": True,
            })
        except Exception:
            continue
    return results


def _remember_graph_id(entry_id: str, graph_message: dict) -> None:
    graph_id = graph_message.get("id", "")
    if entry_id and graph_id:
        _graph_id_by_entry_id[entry_id] = graph_id


def _mail_timestamp(value: str) -> float | None:
    try:
        parsed = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
        if parsed.tzinfo is None:
            parsed = parsed.replace(tzinfo=datetime.now().astimezone().tzinfo)
        return parsed.timestamp()
    except (TypeError, ValueError):
        return None


async def _enrich_mail_records(
    records: list[dict],
    query_parameters: str = "?$select=id,internetMessageId,from,sender,subject,receivedDateTime,isRead,bodyPreview,toRecipients&$top=20",
) -> list[dict]:
    """Merge guard-free Graph body/sender data into local Outlook metadata."""
    if not records:
        return records
    from agents.mail_mcp import search_messages

    graph_messages = await search_messages(query_parameters, prefer_text_body=True)
    by_internet_id = {
        str(item.get("internetMessageId", "")).casefold(): item
        for item in graph_messages
        if item.get("internetMessageId")
    }
    by_subject: dict[str, list[dict]] = {}
    for item in graph_messages:
        subject = str(item.get("subject", "")).casefold()
        if subject:
            by_subject.setdefault(subject, []).append(item)
    used_graph_ids: set[str] = set()

    for record in records:
        internet_id = str(record.pop("_internetMessageId", "") or "").casefold()
        graph = by_internet_id.get(internet_id)
        if not graph:
            candidates = [
                item for item in by_subject.get(
                    str(record.get("subject", "")).casefold(), []
                )
                if item.get("id") not in used_graph_ids
            ]
            local_time = _mail_timestamp(
                record.get("receivedDateTime") or record.get("received") or ""
            )
            if candidates and local_time is not None:
                graph = min(
                    candidates,
                    key=lambda item: abs(
                        (_mail_timestamp(item.get("receivedDateTime", "")) or 0) - local_time
                    ),
                )
                graph_time = _mail_timestamp(graph.get("receivedDateTime", ""))
                if graph_time is None or abs(graph_time - local_time) > 300:
                    graph = None
            elif len(candidates) == 1:
                graph = candidates[0]
        if not graph:
            continue
        used_graph_ids.add(graph.get("id", ""))
        _remember_graph_id(record.get("id", ""), graph)
        address, name = _graph_sender(graph)
        preview = graph.get("bodyPreview", "") or ""
        if isinstance(record.get("from"), dict):
            record["from"] = {"emailAddress": {"address": address, "name": name}}
            record["bodyPreview"] = preview
            record["body"] = {"content": preview, "contentType": "text"}
        else:
            record["from"] = address
            record["from_name"] = name
            record["preview"] = preview
    return records


def _recipient_smtp(recipient, default: str = "") -> str:
    """Recipient SMTP address without tripping the OOM address-information guard."""
    try:
        val = recipient.PropertyAccessor.GetProperty(_PR_SMTP_ADDRESS)
    except Exception:
        return default
    if val and "@" in str(val):
        return str(val)
    return default


def _name_from_smtp(addr: str) -> str:
    """Best-effort display name derived from an SMTP local-part (no OOM guard).

    Recipient.Name / display-name proptags are guarded, so we synthesize a name
    from the whitelisted SMTP address, e.g. joe.lurie@microsoft.com -> "Joe Lurie".
    """
    if not addr or "@" not in addr:
        return addr or ""
    local = addr.split("@", 1)[0]
    parts = [p for p in re.split(r"[._\-]+", local) if p]
    return " ".join(p.capitalize() for p in parts) or addr


def _recipient_entry(recipient) -> dict:
    """Recipient {emailAddress:{address,name}} using only the whitelisted SMTP proptag."""
    addr = _recipient_smtp(recipient)
    return {"emailAddress": {"address": addr, "name": _name_from_smtp(addr)}}


def _current_user_upn() -> str:
    """Logged-on user's UPN from Windows/Entra (no Outlook COM, no guard).

    Used for @mention matching in place of the guarded CurrentUser.Address.
    """
    global _current_user_upn_cache
    if _current_user_upn_cache is not None:
        return _current_user_upn_cache
    upn = ""
    try:
        import win32api
        # NameUserPrincipal (8) → user@domain
        u = win32api.GetUserNameEx(8)
        if u and "@" in u:
            upn = u.strip()
    except Exception:
        pass
    _current_user_upn_cache = upn
    return upn


_current_user_cache: dict | None = None


def _windows_display_name() -> str | None:
    """Fallback identity from the Windows/Entra account, no Outlook needed.

    Tries the AD/Entra display name ("Joe Lurie"); falls back to the username.
    """
    try:
        import win32api
        # NameDisplay (3) → friendly display name for domain/Entra accounts
        name = win32api.GetUserNameEx(3)
        if name and name.strip():
            return name.strip()
    except Exception:
        pass
    return os.environ.get("USERNAME") or None


def get_user_identity() -> dict:
    """Resolve the toolbar identity plus a safeguard for profile mismatch.

    Returns {name, source, mismatch, windows_name}:
      - name: display name to show (Outlook profile owner, else Windows account)
      - source: "outlook" | "windows"
      - mismatch: True if the loaded Outlook profile owner differs from the
        Windows/Entra sign-in (i.e. Daily Hub is reading a different mailbox)
      - windows_name: the Windows/Entra display name (shown in the warning tooltip)
    Cached after first successful resolve.
    """
    global _current_user_cache
    if _current_user_cache is not None:
        return _current_user_cache

    win_name = _windows_display_name()
    win_upn = _current_user_upn()

    # Mailbox owner via the default store's DisplayName. This does NOT trip the
    # Object Model Guard, unlike CurrentUser.Name and Accounts.SmtpAddress, which
    # prompt (and can block /auth/status entirely) on this managed device when the
    # guard is enforcing. DisplayName is typically the owner's SMTP or display name.
    mailbox_id = None
    try:
        with _com_apartment():
            ns = _get_outlook()
            raw = getattr(ns.DefaultStore, "DisplayName", None)
            mailbox_id = raw.strip() if raw else None
    except Exception as e:
        logger.warning("[outlook] mailbox owner via COM unavailable: %s", e)

    if mailbox_id:
        mb = mailbox_id.casefold()
        upn = (win_upn or "").casefold()
        wn = (win_name or "").casefold()
        pretty_mailbox = _name_from_smtp(mailbox_id) if "@" in mailbox_id else mailbox_id
        # Only flag a mismatch when we can compare confidently — email vs email,
        # or display-name vs display-name. Ambiguous cases are treated as a match.
        if "@" in mb and "@" in upn:
            mismatch = mb != upn
            # Alias vs primary-SMTP false positive: the same person may sign into
            # Windows with one address (e.g. jolurie@) while Outlook's default
            # store reports another (e.g. Joe.Lurie@). If the name derived from
            # the mailbox SMTP matches the Windows display name, it's the same
            # user — not a genuinely different mailbox — so don't warn.
            if mismatch and wn and pretty_mailbox.casefold() == wn:
                mismatch = False
        elif "@" not in mb and wn:
            mismatch = mb != wn
        else:
            mismatch = False
        # On mismatch, surface the *other* mailbox owner so it's visible; otherwise
        # show the friendlier Windows display name.
        result = {
            "name": pretty_mailbox if mismatch else (win_name or pretty_mailbox),
            "source": "outlook",
            "mismatch": mismatch,
            "windows_name": win_name,
        }
    else:
        result = {
            "name": win_name,
            "source": "windows",
            "mismatch": False,
            "windows_name": win_name,
        }

    if result.get("name"):
        _current_user_cache = result
    return result


def get_current_user_name() -> str | None:
    """Return just the logged-on user's display name (e.g. "Joe Lurie")."""
    return get_user_identity().get("name")


_mention_names_cache: tuple[str, str] | None = None


def _mention_names() -> tuple[str, str]:
    """(display_name_lower, email_prefix_lower) for @mention matching.

    Uses the cached Windows/Entra identity — never touches ns.CurrentUser.Name,
    which trips Outlook's Object Model Guard on this managed device when read on
    the background poll loop for every message.
    """
    global _mention_names_cache
    if _mention_names_cache is None:
        name = (_windows_display_name() or "").lower()
        upn = _current_user_upn().lower()
        prefix = upn.split("@", 1)[0] if "@" in upn else ""
        _mention_names_cache = (name, prefix)
    return _mention_names_cache


def _check_mention(ns, body_text: str) -> bool:
    """Check if current user is @mentioned in the email body (no OOM guard)."""
    try:
        user_name, email_prefix = _mention_names()
        body_lower = body_text.lower()
        if user_name and f"@{user_name}" in body_lower:
            return True
        if user_name and " " in user_name and f"@{user_name.split()[0]}" in body_lower:
            return True
        if email_prefix and f"@{email_prefix}" in body_lower:
            return True
        return False
    except Exception:
        return False


def _check_conflicts(ns, start_time, end_time) -> list[dict]:
    """Check for conflicting calendar appointments."""
    # Simplified - just return empty for now to avoid COM hangs
    # TODO: Implement lightweight conflict detection
    return []


def _today_calendar_fingerprint_sync() -> str:
    """Compute a lightweight fingerprint of today's calendar.

    Captures each of today's appointments by id/subject/start/end/response
    status — enough to detect when a same-day meeting is added, removed, or
    changes status. This covers both meetings the user *sends* (added to their
    own calendar) and *receives* (Outlook auto-adds a tentative appointment).
    Reads only scalar fields — no body parsing — to stay cheap on the poll loop.
    """
    import hashlib
    from datetime import timedelta

    with _com_apartment():
        try:
            ns = _get_outlook()
            calendar = ns.GetDefaultFolder(9)  # 9 = olFolderCalendar
            items = calendar.Items
            items.Sort("[Start]")
            items.IncludeRecurrences = True

            today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
            tomorrow = today + timedelta(days=1)
            filter_str = (
                f"[Start] >= '{today.strftime('%m/%d/%Y')}' "
                f"AND [Start] < '{tomorrow.strftime('%m/%d/%Y')}'"
            )
            filtered = items.Restrict(filter_str)

            parts = []
            for appt in filtered:
                try:
                    parts.append("|".join([
                        str(appt.EntryID),
                        str(appt.Subject or ""),
                        str(appt.Start),
                        str(appt.End),
                        str(getattr(appt, "ResponseStatus", 0)),
                    ]))
                except Exception:
                    continue

            parts.sort()
            return hashlib.md5("\n".join(parts).encode()).hexdigest()
        except Exception as e:
            logger.warning(f"[outlook] Today fingerprint error: {e}")
            return ""


class OutlookAgent(BaseAgent):
    name = "outlook"
    poll_interval = settings.OUTLOOK_POLL_INTERVAL
    requires_token = False  # COM-based — no Graph token needed
    _triage_running = False

    def __init__(self):
        super().__init__()
        self._prev_today_fp: str | None = None

    async def poll(self, token: str) -> list[dict]:
        """Fetch unread mail entirely through guard-free Mail MCP."""
        items = await _get_graph_inbox(top=20)
        # Notify the UI if today's schedule changed (same-day meeting sent/received)
        await self._check_today_change()
        # Kick off triage in background (non-blocking)
        if items and not self._triage_running:
            asyncio.create_task(self._run_triage(items))
        return items

    async def _check_today_change(self) -> None:
        """Broadcast a ``today`` SSE event when today's calendar changes.

        Lets the Today tile refresh in near real time whenever a same-day
        meeting request is sent or received, instead of waiting for the tile's
        60s fallback poll.
        """
        try:
            fp = await asyncio.to_thread(_today_calendar_fingerprint_sync)
        except Exception as e:
            logger.warning(f"[outlook] Today change check failed: {e}")
            return
        if not fp:
            return
        if self._prev_today_fp is not None and fp != self._prev_today_fp:
            from agents.base import broadcast
            await broadcast({
                "agent": "outlook",
                "type": "today",
                "timestamp": datetime.now(timezone.utc).isoformat(),
            })
            logger.info("[outlook] Today's schedule changed — refreshing Today tile")
        self._prev_today_fp = fp

    async def _run_triage(self, emails: list[dict]):
        """Run AI triage in background — won't block the poll loop."""
        from agents.triage_engine import triage_emails
        self._triage_running = True
        try:
            await triage_emails(emails)
        except Exception as e:
            logger.warning(f"[outlook] Triage error: {e}")
        finally:
            self._triage_running = False


@_com_serialized
def _poll_inbox_sync() -> list[dict]:
    """Synchronous COM call to read inbox and deleted items for meeting requests (runs in thread)."""
    try:
        ns = _get_outlook()
        inbox = ns.GetDefaultFolder(6)  # 6 = olFolderInbox
        deleted = ns.GetDefaultFolder(3)  # 3 = olFolderDeletedItems
        
        results = []
        
        # Check inbox first
        inbox_messages = inbox.Items
        inbox_messages.Sort("[ReceivedTime]", True)
        for i in range(min(20, inbox_messages.Count)):
            msg = inbox_messages.Item(i + 1)
            try:
                is_read = msg.UnRead is False
                msg_class = getattr(msg, "MessageClass", "") or ""
                is_meeting_request = msg_class == "IPM.Schedule.Meeting.Request"
                is_meeting_response = msg_class.startswith("IPM.Schedule.Meeting.Resp")
                is_cancellation = msg_class == "IPM.Schedule.Meeting.Canceled"
                meeting_response_type = ""
                if is_meeting_response:
                    if msg_class.endswith(".Pos"):
                        meeting_response_type = "accepted"
                    elif msg_class.endswith(".Neg"):
                        meeting_response_type = "declined"
                    elif msg_class.endswith(".Tent"):
                        meeting_response_type = "tentative"
                results.append({
                    "id": msg.EntryID,
                    "subject": msg.Subject or "(no subject)",
                    "from": "unknown",
                    "from_name": "",
                    "received": _com_date_to_iso(msg.ReceivedTime),
                    "preview": "",
                    "is_read": is_read,
                    "isRead": is_read,
                    "isMeetingRequest": is_meeting_request,
                    "isMeetingResponse": is_meeting_response,
                    "meetingResponseType": meeting_response_type,
                    "isCancellation": is_cancellation,
                    "hasMention": False,
                    "inDeletedItems": False,
                })
            except Exception:
                continue
        
        # Check deleted items for meeting requests (modified meetings often land here)
        # Limit to 5 most recent to avoid performance issues
        # Only include UNREAD meeting requests to avoid showing already-responded items
        try:
            deleted_messages = deleted.Items
            deleted_messages.Sort("[ReceivedTime]", True)
            for i in range(min(5, deleted_messages.Count)):
                msg = deleted_messages.Item(i + 1)
                try:
                    msg_class = getattr(msg, "MessageClass", "") or ""
                    is_meeting_request = msg_class == "IPM.Schedule.Meeting.Request"
                    is_cancellation = msg_class == "IPM.Schedule.Meeting.Canceled"
                    
                    # Only include meeting requests and cancellations from deleted items
                    if not (is_meeting_request or is_cancellation):
                        continue
                    
                    is_read = msg.UnRead is False
                    
                    # Skip if already read (likely already responded to)
                    if is_read:
                        continue
                    
                    results.append({
                        "id": msg.EntryID,
                        "subject": msg.Subject or "(no subject)",
                        "from": "unknown",
                        "from_name": "",
                        "received": _com_date_to_iso(msg.ReceivedTime),
                        "preview": "",
                        "is_read": is_read,
                        "isRead": is_read,
                        "isMeetingRequest": is_meeting_request,
                        "isMeetingResponse": False,
                        "meetingResponseType": "",
                        "isCancellation": is_cancellation,
                        "hasMention": False,
                        "inDeletedItems": True,
                    })
                except Exception:
                    continue
        except Exception as e:
            logger.warning(f"[outlook] Error checking deleted items: {e}")
        
        # Sort all results by received time
        results.sort(key=lambda x: x["received"], reverse=True)
        
        unread = [m for m in results if not m["is_read"]]
        return unread if unread else results[:20]
    except Exception as e:
        logger.error(f"[outlook] COM error: {e}")
        raise


async def get_inbox(token: str = None, top: int = 20, skip: int = 0) -> list[dict]:
    """Get unread inbox mail entirely through guard-free Mail MCP."""
    return await _get_graph_inbox(top=top, skip=skip)


@_com_serialized
def _get_inbox_sync(top: int = 20, skip: int = 0) -> list[dict]:
    """Read inbox messages and deleted items meeting requests from local Outlook."""
    ns = _get_outlook()
    inbox = ns.GetDefaultFolder(6)
    deleted = ns.GetDefaultFolder(3)
    
    # Prune expired entries from recently-deleted set
    now = time.time()
    expired = [eid for eid, ts in _recently_deleted.items() if now - ts > _DELETED_SUPPRESS_TTL]
    for eid in expired:
        del _recently_deleted[eid]
    
    results = []
    
    # Get inbox messages
    inbox_messages = inbox.Items
    inbox_messages.Sort("[ReceivedTime]", True)
    start = skip
    end = min(skip + top, inbox_messages.Count)
    for i in range(start, end):
        msg = inbox_messages.Item(i + 1)
        try:
            # Skip recently-deleted items (COM may return stale data)
            if getattr(msg, "EntryID", "") in _recently_deleted:
                continue
            msg_class = getattr(msg, "MessageClass", "") or ""
            is_meeting_request = msg_class == "IPM.Schedule.Meeting.Request"
            is_meeting_response = msg_class.startswith("IPM.Schedule.Meeting.Resp")
            is_cancellation = msg_class == "IPM.Schedule.Meeting.Canceled"
            is_meeting = is_meeting_request or is_meeting_response or is_cancellation
            meeting_response_type = ""
            if is_meeting_response:
                if msg_class.endswith(".Pos"):
                    meeting_response_type = "accepted"
                elif msg_class.endswith(".Neg"):
                    meeting_response_type = "declined"
                elif msg_class.endswith(".Tent"):
                    meeting_response_type = "tentative"
                else:
                    meeting_response_type = "unknown"
            results.append({
                "id": msg.EntryID,
                "subject": msg.Subject or "(no subject)",
                "conversationTopic": "",
                "conversationIndex": "",
                "from": {
                    "emailAddress": {
                        "address": "",
                        "name": "",
                    }
                },
                "receivedDateTime": _com_date_to_iso(msg.ReceivedTime),
                "bodyPreview": "",
                "isRead": msg.UnRead is False,
                "isMeetingRequest": is_meeting_request,
                "isMeetingResponse": is_meeting_response,
                "meetingResponseType": meeting_response_type,
                "isCancellation": is_cancellation,
                "meetingInfo": {},
                "body": {"content": "", "contentType": "text"},
                "hasMention": False,
                "inDeletedItems": False,
            })
        except Exception:
            continue
    
    # Also check deleted items for meeting requests (modified meetings often land here)
    # Limit to 5 most recent to avoid performance issues
    try:
        deleted_messages = deleted.Items
        deleted_messages.Sort("[ReceivedTime]", True)
        for i in range(min(5, deleted_messages.Count)):
            msg = deleted_messages.Item(i + 1)
            try:
                # Skip recently-deleted items
                if getattr(msg, "EntryID", "") in _recently_deleted:
                    continue
                msg_class = getattr(msg, "MessageClass", "") or ""
                is_meeting_request = msg_class == "IPM.Schedule.Meeting.Request"
                is_cancellation = msg_class == "IPM.Schedule.Meeting.Canceled"
                
                # Only include meeting requests and cancellations from deleted items
                if not (is_meeting_request or is_cancellation):
                    continue
                
                # Skip if already read (likely already responded to)
                if msg.UnRead is False:
                    continue
                
                results.append({
                    "id": msg.EntryID,
                    "subject": msg.Subject or "(no subject)",
                    "conversationTopic": "",
                    "conversationIndex": "",
                    "from": {
                        "emailAddress": {
                            "address": "",
                            "name": "",
                        }
                    },
                    "receivedDateTime": _com_date_to_iso(msg.ReceivedTime),
                    "bodyPreview": "",
                    "isRead": msg.UnRead is False,
                    "isMeetingRequest": is_meeting_request,
                    "isMeetingResponse": False,
                    "meetingResponseType": "",
                    "isCancellation": is_cancellation,
                    "meetingInfo": {},
                    "body": {"content": "", "contentType": "text"},
                    "hasMention": False,
                    "inDeletedItems": True,
                })
            except Exception:
                continue
    except Exception as e:
        logger.warning(f"[outlook] Error checking deleted items in get_inbox: {e}")
    
    # Sort all results by received time
    results.sort(key=lambda x: x["receivedDateTime"], reverse=True)
    return results[:top]


async def get_message(token: str = None, message_id: str = "") -> dict:
    """Get a full message through Mail MCP without protected Outlook reads."""
    graph_id = _graph_id_by_entry_id.get(message_id)
    if not graph_id and message_id.startswith("AAMk"):
        graph_id = message_id
        _graph_id_by_entry_id[message_id] = message_id
    local = {
        "subject": "(no subject)",
        "receivedDateTime": "",
        "isRead": False,
    }
    if not graph_id:
        local = await asyncio.to_thread(_get_message_sync, message_id)
        await _enrich_mail_records([local])
        graph_id = _graph_id_by_entry_id.get(message_id)
    if not graph_id:
        raise RuntimeError("Message is not available through the guard-free Mail service")

    from agents.mail_mcp import get_message as get_mail_message
    graph = await get_mail_message(graph_id, prefer_html=True)
    address = graph.get("from", "") or ""
    return {
        "id": message_id,
        "subject": graph.get("subject") or local.get("subject", "(no subject)"),
        "from": {
            "emailAddress": {
                "address": address,
                "name": _name_from_smtp(address),
            }
        },
        "toRecipients": [
            {"emailAddress": {"address": value, "name": _name_from_smtp(value)}}
            for value in graph.get("toRecipients", [])
        ],
        "receivedDateTime": graph.get("receivedDateTime") or local.get("receivedDateTime", ""),
        "body": {"content": graph.get("body", "") or "", "contentType": "html"},
        "isRead": bool(graph.get("isRead", local.get("isRead", False))),
    }


@_com_serialized
def _get_message_sync(entry_id: str) -> dict:
    ns = _get_outlook()
    msg = ns.GetItemFromID(entry_id)
    return {
        "id": msg.EntryID,
        "subject": msg.Subject or "(no subject)",
        "from": {
            "emailAddress": {
                "address": "",
                "name": "",
            }
        },
        "toRecipients": [],
        "receivedDateTime": _com_date_to_iso(msg.ReceivedTime),
        "body": {"content": "", "contentType": "text"},
        "isRead": msg.UnRead is False,
    }


async def send_email(token: str = None, to: str = "", subject: str = "", body: str = "") -> bool:
    """Send email through Mail MCP."""
    from agents.mail_mcp import send_message
    recipients = [address.strip() for address in to.split(",") if address.strip()]
    await send_message(recipients, subject, body)
    return True


@_com_serialized
def _send_email_sync(to: str, subject: str, body: str) -> bool:
    import win32com.client
    app = win32com.client.Dispatch("Outlook.Application")
    mail = app.CreateItem(0)  # 0 = olMailItem
    mail.Subject = subject
    mail.Body = body
    for addr in to.split(","):
        mail.Recipients.Add(addr.strip())
    mail.Send()
    return True


async def reply_to_email(token: str = None, message_id: str = "", body: str = "") -> bool:
    """Reply through Mail MCP without reading Outlook's protected reply body."""
    graph_id = _graph_id_by_entry_id.get(message_id)
    if not graph_id:
        await get_message(message_id=message_id)
        graph_id = _graph_id_by_entry_id.get(message_id)
    if not graph_id:
        raise RuntimeError("Message is not available through the guard-free Mail service")
    from agents.mail_mcp import reply_to_message
    await reply_to_message(graph_id, body)
    return True


@_com_serialized
def _reply_sync(entry_id: str, body: str) -> bool:
    ns = _get_outlook()
    msg = ns.GetItemFromID(entry_id)
    reply = msg.Reply()
    reply.Body = body + "\n\n" + reply.Body
    reply.Send()
    return True


async def mark_read(token: str = None, message_id: str = "") -> bool:
    """Mark as read via local Outlook."""
    return await asyncio.to_thread(_mark_read_sync, message_id)


@_com_serialized
def _mark_read_sync(entry_id: str) -> bool:
    ns = _get_outlook()
    msg = ns.GetItemFromID(entry_id)
    msg.UnRead = False
    msg.Save()
    return True


# Meeting response constants
OL_MEETING_TENTATIVE = 2
OL_MEETING_ACCEPTED = 3
OL_MEETING_DECLINED = 4


async def respond_to_meeting(message_id: str = "", response: str = "accept", send_response: bool = True) -> bool:
    """Respond to a meeting request: accept, decline, or tentative."""
    return await asyncio.to_thread(_respond_meeting_sync, message_id, response, send_response)


@_com_serialized
def _respond_meeting_sync(entry_id: str, response: str, send_response: bool = True) -> bool:
    ns = _get_outlook()
    msg = ns.GetItemFromID(entry_id)
    try:
        appt = msg.GetAssociatedAppointment(True)
    except Exception:
        appt = msg
    response_map = {
        "accept": OL_MEETING_ACCEPTED,
        "decline": OL_MEETING_DECLINED,
        "tentative": OL_MEETING_TENTATIVE,
    }
    resp_type = response_map.get(response, OL_MEETING_ACCEPTED)
    
    if send_response:
        # Send response to organizer
        reply = appt.Respond(resp_type, True)  # True = don't show response UI
        if reply:
            reply.Send()
        else:
            appt.Respond(resp_type, False)
        logger.info(f"[outlook] Meeting '{msg.Subject}' — responded: {response} (sent response)")
    else:
        # Just update calendar, don't send response to organizer
        appt.Respond(resp_type, False)  # False = don't send response
        logger.info(f"[outlook] Meeting '{msg.Subject}' — responded: {response} (no response sent)")
    
    # Delete the meeting request from inbox after responding
    try:
        msg.Delete()
        logger.info(f"[outlook] Deleted meeting request from inbox")
    except Exception as e:
        logger.warning(f"[outlook] Could not delete meeting request: {e}")
    return True


async def process_cancellation(message_id: str = "") -> bool:
    """Process a meeting cancellation — remove from calendar and delete the message."""
    return await asyncio.to_thread(_process_cancellation_sync, message_id)


@_com_serialized
def _process_cancellation_sync(entry_id: str) -> bool:
    ns = _get_outlook()
    msg = ns.GetItemFromID(entry_id)
    # Try to remove the associated calendar item
    try:
        appt = msg.GetAssociatedAppointment(False)
        if appt:
            appt.Delete()
            logger.info(f"[outlook] Removed cancelled meeting '{msg.Subject}' from calendar")
    except Exception as e:
        logger.warning(f"[outlook] Could not remove calendar item: {e}")
    # Delete the cancellation message
    msg.Delete()
    return True


async def delete_email(message_id: str = "") -> bool:
    """Delete Graph-backed messages without touching protected Outlook fields."""
    graph_id = _graph_id_by_entry_id.get(message_id)
    if not graph_id and message_id.startswith("AAMk"):
        graph_id = message_id
    if graph_id:
        from agents.mail_mcp import delete_message
        await delete_message(graph_id)
        _recently_deleted[message_id] = time.time()
        return True
    return await asyncio.to_thread(_delete_sync, message_id)


@_com_serialized
def _delete_sync(entry_id: str) -> bool:
    ns = _get_outlook()
    msg = ns.GetItemFromID(entry_id)
    msg.Delete()
    # Track so refresh doesn't re-show from stale COM data or Deleted Items scan
    _recently_deleted[entry_id] = time.time()
    return True


async def move_email(message_id: str = "", folder_path: str = "") -> bool:
    """Move email to a specified folder via local Outlook."""
    return await asyncio.to_thread(_move_sync, message_id, folder_path)


@_com_serialized
def _move_sync(entry_id: str, folder_path: str) -> bool:
    ns = _get_outlook()
    msg = ns.GetItemFromID(entry_id)
    target = _resolve_folder(ns, folder_path)
    msg.Move(target)
    # Track so refresh doesn't re-show from stale COM data
    _recently_deleted[entry_id] = time.time()
    # Record folder usage for MRU sorting
    _record_folder_usage(folder_path)
    return True


def _resolve_folder(ns, folder_path: str):
    """Resolve a folder by path like 'Inbox/Subfolder' or top-level name."""
    parts = folder_path.replace("\\", "/").strip("/").split("/")
    # Start from the default store root
    root = ns.GetDefaultFolder(6).Parent  # inbox's parent = mailbox root
    folder = root
    for part in parts:
        folder = folder.Folders(part)
    return folder


async def get_folders() -> list[dict]:
    """Get list of mail folders from local Outlook."""
    return await asyncio.to_thread(_get_folders_sync)


async def search_inbox(query: str, top: int = 20) -> list[dict]:
    """Search inbox messages by subject, sender, or body via COM Restrict."""
    return await asyncio.to_thread(_search_inbox_sync, query, top)


def _record_folder_usage(folder_path: str):
    """Record that a folder was used for a move operation (MRU tracking)."""
    try:
        history = {}
        if os.path.isfile(_MOVE_HISTORY_FILE):
            with open(_MOVE_HISTORY_FILE, "r", encoding="utf-8") as f:
                history = json.load(f)
        history[folder_path] = time.time()
        with open(_MOVE_HISTORY_FILE, "w", encoding="utf-8") as f:
            json.dump(history, f)
    except Exception:
        pass


def _get_folder_usage() -> dict[str, float]:
    """Load folder usage timestamps."""
    try:
        if os.path.isfile(_MOVE_HISTORY_FILE):
            with open(_MOVE_HISTORY_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception:
        pass
    return {}


@_com_serialized
def _get_folders_sync() -> list[dict]:
    ns = _get_outlook()
    root = ns.GetDefaultFolder(6).Parent  # mailbox root
    results = []
    _walk_folders(root, "", results, depth=0, max_depth=3)

    # Filter out Deleted Items and its children
    results = [r for r in results if not r["path"].startswith("Deleted Items")]

    # Sort by most recently used first, then alphabetical
    usage = _get_folder_usage()
    results.sort(key=lambda r: (-usage.get(r["path"], 0), r["path"].lower()))

    return results


def _walk_folders(folder, prefix: str, results: list, depth: int, max_depth: int):
    """Recursively list folders up to max_depth."""
    if depth > max_depth:
        return
    try:
        for i in range(folder.Folders.Count):
            f = folder.Folders.Item(i + 1)
            path = f"{prefix}/{f.Name}" if prefix else f.Name
            results.append({"name": f.Name, "path": path, "depth": depth})
            _walk_folders(f, path, results, depth + 1, max_depth)
    except Exception:
        pass


def _com_date_to_iso(com_date) -> str:
    """Convert COM date to ISO string (naive local time).

    pywintypes.datetime carries misleading UTC tzinfo; strip it so the
    browser treats the value as local time.
    """
    try:
        if hasattr(com_date, "isoformat"):
            return com_date.replace(tzinfo=None).isoformat()
        return str(com_date)
    except Exception:
        return ""


@_com_serialized
def _search_inbox_sync(query: str, top: int = 20) -> list[dict]:
    """Search all mail folders using Outlook AdvancedSearch (uses Windows Search index)."""
    import win32com.client
    import time
    app = win32com.client.Dispatch("Outlook.Application")
    ns = app.GetNamespace("MAPI")

    # Build scope: default store root
    store = ns.GetDefaultFolder(6).Store
    scope = f"'{store.GetRootFolder().FolderPath}'"

    q = query.replace("'", "''")
    dasl = (
        f"\"urn:schemas:httpmail:subject\" LIKE '%{q}%'"
        f" OR \"urn:schemas:httpmail:fromemail\" LIKE '%{q}%'"
        f" OR \"urn:schemas:httpmail:fromname\" LIKE '%{q}%'"
    )

    tag = f"DailyHub_{id(query)}"
    search = app.AdvancedSearch(scope, dasl, True, tag)

    # Wait for AdvancedSearch to populate results (uses Windows Search index)
    deadline = time.time() + 12
    prev_count = 0
    stable_ticks = 0
    while time.time() < deadline:
        pythoncom.PumpWaitingMessages()
        time.sleep(0.15)
        cur_count = search.Results.Count
        if cur_count > 0 and cur_count == prev_count:
            stable_ticks += 1
            if stable_ticks >= 3:  # count stable for ~0.5s — search is done
                break
        else:
            stable_ticks = 0
        prev_count = cur_count

    results_table = search.Results
    results = []
    skip_folders = {"Calendar", "Deleted Items", "Tasks", "Drafts", "Junk Email", "Outbox", "Sync Issues",
                    "Conflicts", "Local Failures", "Server Failures", "RSS Feeds"}
    count = results_table.Count
    for i in range(count):
        if len(results) >= top:
            break
        msg = results_table.Item(i + 1)
        try:
            # Skip non-mail folders
            parent_folder = ""
            try:
                parent_folder = msg.Parent.Name
            except Exception:
                pass
            if parent_folder in skip_folders:
                continue

            msg_class = getattr(msg, "MessageClass", "") or ""
            if not msg_class.startswith("IPM.Note") and not msg_class.startswith("IPM.Schedule"):
                continue
            is_meeting_request = msg_class == "IPM.Schedule.Meeting.Request"
            is_meeting_response = msg_class.startswith("IPM.Schedule.Meeting.Resp")
            is_cancellation = msg_class == "IPM.Schedule.Meeting.Canceled"
            meeting_response_type = ""
            if is_meeting_response:
                if msg_class.endswith(".Pos"):
                    meeting_response_type = "accepted"
                elif msg_class.endswith(".Neg"):
                    meeting_response_type = "declined"
                elif msg_class.endswith(".Tent"):
                    meeting_response_type = "tentative"
            results.append({
                "id": msg.EntryID,
                "subject": msg.Subject or "(no subject)",
                "conversationTopic": getattr(msg, "ConversationTopic", "") or "",
                "from": {
                    "emailAddress": {
                        "address": _sender_smtp(msg, allow_representing=not (is_meeting_request or is_meeting_response or is_cancellation)),
                        "name": getattr(msg, "SenderName", ""),
                    }
                },
                "receivedDateTime": _com_date_to_iso(msg.ReceivedTime),
                "bodyPreview": (msg.Body or "")[:200].replace("\r\n", " "),
                "isRead": msg.UnRead is False,
                "isMeetingRequest": is_meeting_request,
                "isMeetingResponse": is_meeting_response,
                "meetingResponseType": meeting_response_type,
                "isCancellation": is_cancellation,
                "body": {"content": getattr(msg, "HTMLBody", msg.Body or ""), "contentType": "html" if getattr(msg, "HTMLBody", None) else "text"},
                "folder": parent_folder,
            })
        except Exception:
            continue

    try:
        search.Stop()
    except Exception:
        pass
    return results


# ===== Today Tile Helper Functions =====

async def get_recent_emails_for_action() -> list[dict]:
    """Get recent unread emails from the guard-free inbox read path."""
    from datetime import timedelta

    today = datetime.now()
    if today.weekday() in (5, 6):
        return []
    scan_days = 3 if today.weekday() == 0 else 1
    cutoff = datetime.now(timezone.utc) - timedelta(days=scan_days)

    messages = await get_inbox(top=50)
    recent = []
    for message in messages:
        if message.get("isRead") or message.get("isMeetingRequest") or \
                message.get("isMeetingResponse") or message.get("isCancellation"):
            continue
        try:
            received = datetime.fromisoformat(
                str(message.get("receivedDateTime", "")).replace("Z", "+00:00")
            )
            if received.tzinfo is None:
                received = received.replace(tzinfo=timezone.utc)
            if received < cutoff:
                continue
        except (TypeError, ValueError):
            continue
        recent.append({
            "id": message.get("id", ""),
            "subject": message.get("subject", "(no subject)"),
            "from": message.get("from", {}),
            "receivedDateTime": message.get("receivedDateTime", ""),
            "bodyPreview": message.get("bodyPreview", ""),
            "body": (message.get("body", {}) or {}).get("content", ""),
        })
    return recent


@_com_serialized
def _get_recent_emails_for_action_sync() -> list[dict]:
    """Scan inbox for recent emails excluding Deleted Items and Junk."""
    from datetime import datetime, timedelta
    
    ns = _get_outlook()
    inbox = ns.GetDefaultFolder(6)  # Inbox
    
    # Determine scan duration based on day of week
    today = datetime.now()
    if today.weekday() == 0:  # Monday
        scan_days = 3  # Last 3 days (covers weekend)
    elif today.weekday() in [5, 6]:  # Saturday or Sunday
        return []  # No scanning on weekends
    else:  # Tuesday-Friday
        scan_days = 1  # Last 1 day
    
    cutoff = datetime.now() - timedelta(days=scan_days)
    
    try:
        messages = inbox.Items
        messages.Sort("[ReceivedTime]", True)
        
        results = []
        for i in range(min(50, messages.Count)):  # Check last 50 messages
            msg = messages.Item(i + 1)
            try:
                received = msg.ReceivedTime
                if received < cutoff:
                    break  # Stop scanning older messages
                
                # Skip meeting requests, responses, notifications
                msg_class = getattr(msg, "MessageClass", "") or ""
                if msg_class.startswith("IPM.Schedule.Meeting"):
                    continue
                
                # Skip if already read (likely already handled)
                if msg.UnRead is False:
                    continue
                
                results.append({
                    "id": msg.EntryID,
                    "subject": msg.Subject or "(no subject)",
                    "from": {
                        "emailAddress": {
                            "address": _sender_smtp(msg),
                            "name": getattr(msg, "SenderName", ""),
                        }
                    },
                    "receivedDateTime": _com_date_to_iso(received),
                    "bodyPreview": (msg.Body or "")[:300].replace("\r\n", " "),
                    "body": msg.Body or "",
                })
            except Exception:
                continue
        
        return results
    except Exception as e:
        logger.error(f"[outlook] Error getting recent emails: {e}")
        return []


async def get_sent_awaiting_reply() -> list[dict]:
    """Get emails sent recently that haven't gotten replies yet."""
    return await asyncio.to_thread(_get_sent_awaiting_reply_sync)


@_com_serialized
def _get_sent_awaiting_reply_sync() -> list[dict]:
    """Check Sent Items for messages without replies."""
    from datetime import datetime, timedelta
    
    ns = _get_outlook()
    sent_folder = ns.GetDefaultFolder(5)  # 5 = olFolderSentMail
    
    cutoff = datetime.now() - timedelta(days=2)  # Last 48 hours
    
    try:
        messages = sent_folder.Items
        messages.Sort("[SentOn]", True)
        
        results = []
        for i in range(min(30, messages.Count)):
            msg = messages.Item(i + 1)
            try:
                sent_date = getattr(msg, "SentOn", None)
                if not sent_date or sent_date < cutoff:
                    break
                
                # Check if conversation has replies
                conv_index = getattr(msg, "ConversationIndex", "")
                if not conv_index:
                    continue
                
                # Simple heuristic: if this is the only message in the conversation
                # we sent, it likely has no reply yet
                # (More sophisticated: check inbox for replies in same conversation)
                
                results.append({
                    "id": msg.EntryID,
                    "subject": msg.Subject or "(no subject)",
                    "to": [],
                    "sentDateTime": _com_date_to_iso(sent_date),
                })
            except Exception:
                continue
        
        return results
    except Exception as e:
        logger.error(f"[outlook] Error getting sent emails: {e}")
        return []


async def get_flagged_emails() -> list[dict]:
    """Get flagged emails from inbox."""
    return await asyncio.to_thread(_get_flagged_emails_sync)


@_com_serialized
def _get_flagged_emails_sync() -> list[dict]:
    """Get all flagged items from inbox."""
    ns = _get_outlook()
    inbox = ns.GetDefaultFolder(6)
    
    try:
        messages = inbox.Items
        messages.Sort("[ReceivedTime]", True)
        
        results = []
        for i in range(min(100, messages.Count)):
            msg = messages.Item(i + 1)
            try:
                flag_status = getattr(msg, "FlagStatus", 0)
                # 0 = NoFlag, 1 = Complete, 2 = Marked (flagged)
                if flag_status != 2:
                    continue
                
                results.append({
                    "id": msg.EntryID,
                    "subject": msg.Subject or "(no subject)",
                    "from": {
                        "emailAddress": {
                            "address": "",
                            "name": "",
                        }
                    },
                    "receivedDateTime": _com_date_to_iso(msg.ReceivedTime),
                    "flagDueDate": _com_date_to_iso(getattr(msg, "FlagDueBy", None)),
                })
            except Exception:
                continue
        
        return results
    except Exception as e:
        logger.error(f"[outlook] Error getting flagged emails: {e}")
        return []
