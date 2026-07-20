"""Calendar Agent — fetches calendar data from Outlook via COM.

On-demand only (no polling) — called from API endpoints.
"""

import asyncio
import logging
import re
from datetime import datetime, timedelta, timezone
from agents.outlook_agent import _com_apartment

logger = logging.getLogger("daily-hub")

# --- Object Model Guard bypass ------------------------------------------------
# Reading AppointmentItem.Organizer / RequiredAttendees / OptionalAttendees, or
# touching the Recipients collection, trips Outlook's "A program is trying to
# access e-mail address information" prompt (the Object Model Guard). On this
# managed device the Policies registry hive that suppresses it is GPO-locked, so
# we avoid the guard in code instead.
#
# On THIS managed device the guard is aggressive: reading the organizer address
# of a meeting organized by *someone else* trips the prompt even through the SMTP
# proptag (PR_SENT_REPRESENTING_SMTP_ADDRESS). Only a *self*-organized item reads
# its organizer without prompting. So we read the organizer SMTP ONLY when the
# item is self-organized (responseStatus == 1); for received meetings organizer is
# left blank. Attendee lists have no whitelisted proptag and every Recipients
# access is guarded, so they are omitted entirely (the Today list shows only the
# organizer anyway). Reading .Body raises a raw com_error (E_ABORT) while the guard
# is engaged, so every risky read is isolated so a single guard denial can never
# drop the whole appointment from the payload.
_PR_SENT_REPRESENTING_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D02001F"
_RESP_ORGANIZER = 1  # olResponseOrganized — item is organized by the current user


def _safe_body(appt) -> str:
    """Read appt.Body, tolerating the OOM guard's E_ABORT (returns '')."""
    try:
        return getattr(appt, "Body", "") or ""
    except Exception:
        return ""


def _organizer_smtp(appt) -> str:
    """Organizer email — only read for self-organized items to avoid the guard."""
    try:
        if getattr(appt, "ResponseStatus", 0) == _RESP_ORGANIZER:
            return _pa_str(appt, _PR_SENT_REPRESENTING_SMTP)
    except Exception:
        pass
    return ""


def _pa_str(appt, tag: str) -> str:
    """Read a string MAPI property via PropertyAccessor (no OOM address prompt)."""
    try:
        val = appt.PropertyAccessor.GetProperty(tag)
        return str(val) if val else ""
    except Exception:
        return ""

# Matches the Teams "Join the meeting" link embedded in invite bodies.
# Covers both the classic "/l/meetup-join/" and the newer "/meet/" link formats.
_TEAMS_JOIN_RE = re.compile(r"https://teams\.microsoft\.com/(?:l/meetup-join/|meet/)[^\s>\"']+")

# Matches the meeting chat thread id used to deep-link to the meeting chat.
# Appears inside invite bodies either single-encoded (19%3ameeting_...%40thread.v2)
# in classic join links, or double-encoded (19%253ameeting_...%2540thread.v2) in the
# "Meeting options" link of newer "/meet/"-format invites.
_TEAMS_THREAD_RE = re.compile(
    r"19(?:%253a|%3a|:)meeting_[A-Za-z0-9_\-]+(?:%2540|%40|@)thread\.v2",
    re.IGNORECASE,
)


def _extract_join_url(text: str) -> str:
    """Extract a Teams meeting join URL from an invite body, if present."""
    if not text:
        return ""
    match = _TEAMS_JOIN_RE.search(text)
    if not match:
        return ""
    # Strip trailing punctuation that may cling to the URL in plain-text bodies.
    return match.group(0).rstrip(").,>")


def _extract_chat_thread(text: str) -> str:
    """Extract the meeting chat thread id (19:meeting_...@thread.v2) from a body."""
    if not text:
        return ""
    match = _TEAMS_THREAD_RE.search(text)
    if not match:
        return ""
    thread_id = re.sub(r"%253a|%3a", ":", match.group(0), flags=re.IGNORECASE)
    thread_id = re.sub(r"%2540|%40", "@", thread_id, flags=re.IGNORECASE)
    return thread_id


def _extract_chat_url(text: str) -> str:
    """Build a Teams deep link that opens the meeting chat, if a thread id is present."""
    thread_id = _extract_chat_thread(text)
    if not thread_id:
        return ""
    return f"https://teams.microsoft.com/_#/conversations/{thread_id}?ctx=chat"


def _get_outlook():
    """Get Outlook COM object. Outlook must be running.

    Caller MUST be inside a ``_com_apartment()`` block.
    """
    import win32com.client
    return win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")


def _com_date_to_iso(com_date) -> str:
    """Convert COM date to ISO 8601 string (naive local time).

    pywintypes.datetime objects carry a misleading UTC/GMT tzinfo even
    though the values are actually local time.  Strip the tzinfo so the
    browser's ``new Date()`` treats the string as local time.
    """
    if com_date is None:
        return ""
    try:
        return com_date.replace(tzinfo=None).isoformat()
    except Exception:
        return ""


def _get_calendar_items_sync(start_date: datetime, end_date: datetime) -> list[dict]:
    """Fetch calendar appointments between start and end dates."""
    with _com_apartment():
        try:
            ns = _get_outlook()
            calendar = ns.GetDefaultFolder(9)  # 9 = olFolderCalendar
            appointments = calendar.Items
            appointments.Sort("[Start]")
            appointments.IncludeRecurrences = True
            
            # Filter by date range
            filter_str = f"[Start] >= '{start_date.strftime('%m/%d/%Y')}' AND [Start] < '{end_date.strftime('%m/%d/%Y')}'"
            filtered = appointments.Restrict(filter_str)
            
            results = []
            for appt in filtered:
                try:
                    # No Body / organizer reads here: on this managed device every
                    # AppointmentItem.Body and organizer-address read trips the OOM
                    # guard (even the SMTP proptag, even self-organized items), which
                    # popped the security prompt on every Today refresh. The list is
                    # built from scalar, non-guarded properties only. Join/chat URLs
                    # (which live in the guarded Body) are resolved lazily/on demand.
                    results.append({
                        "id": appt.EntryID,
                        "subject": appt.Subject or "(No subject)",
                        "start": _com_date_to_iso(appt.Start),
                        "end": _com_date_to_iso(appt.End),
                        "location": getattr(appt, "Location", "") or "",
                        "organizer": "",  # guarded (OOM prompt) — see note above
                        "requiredAttendees": "",  # guarded (OOM prompt)
                        "optionalAttendees": "",
                        "isAllDayEvent": getattr(appt, "AllDayEvent", False),
                        "responseStatus": getattr(appt, "ResponseStatus", 0),  # 0=None, 1=Organizer, 2=Tentative, 3=Accepted, 4=Declined
                        "busyStatus": getattr(appt, "BusyStatus", 2),  # 0=Free, 1=Tentative, 2=Busy, 3=OOF, 4=WorkingElsewhere
                        "isTeams": "teams meeting" in (getattr(appt, "Location", "") or "").lower(),
                        "joinUrl": "",  # resolved on demand (Body is guarded)
                        "chatUrl": "",
                        "chatId": "",
                    })
                except Exception as e:
                    logger.warning(f"[calendar] Error reading appointment: {e}")
                    continue
            
            return results
        except Exception as e:
            logger.error(f"[calendar] Error fetching calendar: {e}")
            return []


async def get_today_calendar() -> list[dict]:
    """Get today's calendar appointments. Excludes tentative/maybe meetings."""
    today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    tomorrow = today + timedelta(days=1)
    appointments = await asyncio.to_thread(_get_calendar_items_sync, today, tomorrow)
    
    # Filter out tentative meetings (responseStatus == 2)
    confirmed_appointments = [appt for appt in appointments if appt.get("responseStatus", 0) != 2]
    
    return confirmed_appointments


def _get_appointment_detail_sync(entry_id: str) -> dict:
    """Fetch a single appointment's full detail (including body) by EntryID."""
    with _com_apartment():
        ns = _get_outlook()
        appt = ns.GetItemFromID(entry_id)
        body = _safe_body(appt)
        return {
            "id": appt.EntryID,
            "subject": appt.Subject or "(No subject)",
            "start": _com_date_to_iso(appt.Start),
            "end": _com_date_to_iso(appt.End),
            "location": getattr(appt, "Location", "") or "",
            "organizer": _organizer_smtp(appt),
            "requiredAttendees": "",  # omitted: no non-guarded source (see OOM note)
            "optionalAttendees": "",
            "body": body,
            "joinUrl": _extract_join_url(body),
            "chatUrl": _extract_chat_url(body),
            "chatId": _extract_chat_thread(body),
        }


async def get_appointment_detail(entry_id: str) -> dict:
    """Get full detail (description + Teams join link) for one appointment."""
    return await asyncio.to_thread(_get_appointment_detail_sync, entry_id)


async def get_tomorrow_calendar() -> list[dict]:
    """Get tomorrow's calendar appointments."""
    today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    tomorrow = today + timedelta(days=1)
    day_after = tomorrow + timedelta(days=1)
    return await asyncio.to_thread(_get_calendar_items_sync, tomorrow, day_after)


async def get_next_workday_calendar() -> tuple[str, list[dict]]:
    """Get next business day's calendar. On Friday, returns Monday. Returns (day_name, appointments).
    Excludes tentative/maybe meetings."""
    today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    current_weekday = today.weekday()  # 0=Mon, 4=Fri, 5=Sat, 6=Sun
    
    # Determine next business day
    if current_weekday == 4:  # Friday
        next_day = today + timedelta(days=3)  # Monday
    elif current_weekday == 5:  # Saturday
        next_day = today + timedelta(days=2)  # Monday
    elif current_weekday == 6:  # Sunday
        next_day = today + timedelta(days=1)  # Monday
    else:  # Monday-Thursday
        next_day = today + timedelta(days=1)  # Tomorrow
    
    day_after_next = next_day + timedelta(days=1)
    day_name = next_day.strftime('%A')  # e.g., "Monday", "Wednesday"
    
    appointments = await asyncio.to_thread(_get_calendar_items_sync, next_day, day_after_next)
    
    # Filter out tentative meetings (responseStatus == 2)
    # Response status: 0=None, 1=Organizer, 2=Tentative, 3=Accepted, 4=Declined
    confirmed_appointments = [appt for appt in appointments if appt.get("responseStatus", 0) != 2]
    
    logger.info(f"[calendar] Next workday ({day_name}): {len(confirmed_appointments)} confirmed meetings ({len(appointments) - len(confirmed_appointments)} tentative excluded)")
    
    return day_name, confirmed_appointments


def detect_conflicts(appointments: list[dict]) -> list[dict]:
    """Detect overlapping meetings in a list of appointments. Returns flattened list of conflicting meetings."""
    # Only consider meetings that actually block time (not "Show As: Free")
    blocking = [a for a in appointments if a.get("busyStatus", 2) != 0]
    conflicts = []
    seen = set()  # Track which meetings we've already added
    
    for i, appt1 in enumerate(blocking):
        for appt2 in blocking[i+1:]:
            try:
                start1 = datetime.fromisoformat(appt1["start"])
                end1 = datetime.fromisoformat(appt1["end"])
                start2 = datetime.fromisoformat(appt2["start"])
                end2 = datetime.fromisoformat(appt2["end"])
                
                # Check if meetings overlap
                if start1 < end2 and start2 < end1:
                    # Add both meetings to conflicts list (only once each)
                    appt1_id = appt1.get("id", appt1.get("subject", ""))
                    appt2_id = appt2.get("id", appt2.get("subject", ""))
                    
                    if appt1_id not in seen:
                        conflicts.append(appt1)
                        seen.add(appt1_id)
                    
                    if appt2_id not in seen:
                        conflicts.append(appt2)
                        seen.add(appt2_id)
            except Exception:
                continue
    
    return conflicts


# Outlook BusyStatus values: 0=Free, 1=Tentative, 2=Busy, 3=OutOfOffice, 4=WorkingElsewhere
_OOF_BUSY_STATUS = 3


def detect_oof_day(appointments: list[dict]) -> dict | None:
    """Detect whether the user is marked Out-of-Office for a day.

    Looks for an appointment shown as Out of Office (busyStatus == 3) that is
    either an all-day event or spans most of the workday (>= 6 hours) — the
    typical shape of an OOF/vacation block. Returns a small descriptor of that
    block, or None if the user is not OOF that day.
    """
    for a in appointments:
        if a.get("busyStatus") != _OOF_BUSY_STATUS:
            continue
        if a.get("isAllDayEvent"):
            return {"subject": a.get("subject") or "Out of Office", "allDay": True}
        try:
            start = datetime.fromisoformat(a["start"])
            end = datetime.fromisoformat(a["end"])
            if (end - start) >= timedelta(hours=6):
                return {"subject": a.get("subject") or "Out of Office", "allDay": False}
        except Exception:
            continue
    return None


def prep_candidates(appointments: list[dict]) -> list[dict]:
    """Filter to actual meetings worth prepping for.

    Excludes all-day blocks and entries shown as Free (0) or Out of Office (3),
    so an OOF/vacation banner is never itself treated as something to prep.
    """
    out = []
    for a in appointments:
        if a.get("isAllDayEvent"):
            continue
        if a.get("busyStatus") in (0, _OOF_BUSY_STATUS):
            continue
        out.append(a)
    return out
