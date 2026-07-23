"""Teams API router — chats, messages, send via agency.exe MCP proxy.

Uses WorkIQ's agency.exe as an MCP server (HTTP transport) to access
Microsoft Teams via Graph API.  Agency handles all M365 SSO auth,
so no device-code / MSAL flow is needed.
"""

import asyncio
import json
import logging
import os
import re
import subprocess
import signal
import time
from difflib import SequenceMatcher
from typing import Any
from urllib.parse import unquote

import httpx
from fastapi import APIRouter, HTTPException
from pydantic import BaseModel

logger = logging.getLogger("daily-hub")
router = APIRouter(prefix="/api/teams", tags=["teams"])

# ── Agency MCP proxy management ────────────────────────────
AGENCY_EXE = os.path.join(os.environ["APPDATA"], "agency", "CurrentVersion", "agency.exe")
AGENCY_PORT = 9100
_agency_proc: subprocess.Popen | None = None


async def start_agency_proxy():
    """Launch agency.exe MCP proxy for Teams (HTTP mode)."""
    global _agency_proc, _mcp_initialized, _agency_started_at
    if _agency_proc and _agency_proc.poll() is None:
        return  # already running
    _mcp_initialized = False

    # Check if agency.exe is already running on our port (e.g. from a prior server)
    try:
        async with httpx.AsyncClient() as client:
            test = {"jsonrpc": "2.0", "id": 0, "method": "initialize",
                    "params": {"protocolVersion": "2024-11-05", "capabilities": {},
                               "clientInfo": {"name": "probe", "version": "1.0"}}}
            resp = await client.post(f"http://localhost:{AGENCY_PORT}/",
                                     json=test, timeout=5)
            if resp.status_code == 200:
                logger.info(f"[teams] agency.exe already running on port {AGENCY_PORT}, reusing")
                _agency_proc = True  # type: ignore[assignment]
                _agency_started_at = time.time()
                return
    except Exception:
        pass  # Not running, we'll start it

    if not os.path.isfile(AGENCY_EXE):
        logger.error(f"[teams] agency.exe not found at {AGENCY_EXE}")
        return
    logger.info(f"[teams] Starting agency.exe MCP Teams proxy on port {AGENCY_PORT}")
    _agency_proc = subprocess.Popen(
        [AGENCY_EXE, "mcp", "teams", "--transport", "http", "--port", str(AGENCY_PORT)],
        stdout=subprocess.PIPE, stderr=subprocess.PIPE,
        creationflags=subprocess.CREATE_NO_WINDOW,
    )
    _agency_started_at = time.time()
    # Wait for the proxy to be ready (auth can take several seconds)
    import socket
    for attempt in range(12):                       # up to ~12 seconds
        await asyncio.sleep(1)
        if isinstance(_agency_proc, subprocess.Popen) and _agency_proc.poll() is not None:
            stderr = _agency_proc.stderr.read().decode(errors="replace")
            logger.error(f"[teams] agency.exe exited immediately: {stderr}")
            _agency_proc = None
            return
        try:
            s = socket.create_connection(("localhost", AGENCY_PORT), timeout=1)
            s.close()
            pid = _agency_proc.pid if isinstance(_agency_proc, subprocess.Popen) else "?"
            logger.info(f"[teams] agency.exe ready on port {AGENCY_PORT} (PID {pid}, attempt {attempt+1})")
            return
        except OSError:
            pass
    logger.warning(f"[teams] agency.exe started but port {AGENCY_PORT} not ready after 12s")


def stop_agency_proxy():
    """Stop the agency.exe MCP proxy."""
    global _agency_proc, _mcp_initialized
    if _agency_proc is True:
        # Reused existing process — don't kill it
        logger.info("[teams] agency.exe was reused (not ours to stop)")
    elif _agency_proc and _agency_proc.poll() is None:
        logger.info(f"[teams] Stopping agency.exe MCP proxy (PID {_agency_proc.pid})")
        _agency_proc.terminate()
        try:
            _agency_proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            _agency_proc.kill()
    _agency_proc = None
    _mcp_initialized = False


def _proxy_alive() -> bool:
    if _agency_proc is True:
        # Reuse sentinel — verify port is actually responding
        import socket
        try:
            s = socket.create_connection(("localhost", AGENCY_PORT), timeout=1)
            s.close()
            return True
        except OSError:
            return False
    return isinstance(_agency_proc, subprocess.Popen) and _agency_proc.poll() is None


_mcp_id = 0
_mcp_initialized = False
_mcp_lock = asyncio.Lock()  # serialize MCP init handshake only
_agency_started_at: float = 0  # time.time() when agency was last started/reused
_AGENCY_MAX_AGE = 60 * 60  # restart agency after 60 minutes to prevent zombie state


async def _mcp_initialize():
    """Send MCP initialize + notifications/initialized handshake."""
    global _mcp_id, _mcp_initialized
    async with _mcp_lock:
        if _mcp_initialized:
            return
        _mcp_id += 1
        init_payload = {
            "jsonrpc": "2.0", "id": _mcp_id,
            "method": "initialize",
            "params": {"protocolVersion": "2024-11-05", "capabilities": {},
                       "clientInfo": {"name": "daily-hub", "version": "1.0"}},
        }
        try:
            async with httpx.AsyncClient(timeout=15.0) as client:
                resp = await client.post(f"http://localhost:{AGENCY_PORT}/", json=init_payload)
                resp.raise_for_status()
                _mcp_id += 1
                notif = {"jsonrpc": "2.0", "id": _mcp_id, "method": "notifications/initialized", "params": {}}
                # This is a JSON-RPC *notification* — agency returns no body and may
                # hold the SSE stream open. Fire-and-forget with a short timeout and
                # treat a read timeout as success (no response is expected).
                try:
                    await client.post(f"http://localhost:{AGENCY_PORT}/", json=notif,
                                      timeout=httpx.Timeout(5.0, read=2.0))
                except httpx.TimeoutException:
                    pass
        except (httpx.TimeoutException, httpx.ConnectError) as exc:
            # Reused agency is in a stale/zombie state — recycle it so the caller's
            # retry gets a clean session instead of hanging the whole request.
            logger.warning(f"[teams] MCP initialize failed ({exc}); recycling agency...")
            _kill_agency()
            raise
        _mcp_initialized = True
        logger.info("[teams] MCP handshake complete")


async def _mcp_call(tool_name: str, arguments: dict[str, Any] | None = None, _retry: bool = True, timeout: float = 30.0) -> Any:
    """Call a tool on the agency MCP proxy and return the text result."""
    return await _mcp_call_inner(tool_name, arguments, _retry, timeout=timeout)


async def _mcp_call_inner(tool_name: str, arguments: dict[str, Any] | None = None, _retry: bool = True, timeout: float = 30.0) -> Any:
    """Inner implementation of MCP call."""
    global _mcp_id, _agency_proc, _mcp_initialized
    # Proactively restart agency if it's been running too long (prevents zombie state)
    if _agency_started_at and (time.time() - _agency_started_at) > _AGENCY_MAX_AGE:
        logger.info(f"[teams] agency.exe exceeded max age ({_AGENCY_MAX_AGE}s), recycling...")
        _kill_agency()
    if not _proxy_alive():
        if _agency_proc is True:
            _agency_proc = None
            _mcp_initialized = False
        await start_agency_proxy()
    if not _proxy_alive():
        raise HTTPException(status_code=503, detail="Teams MCP proxy not running — is agency.exe installed?")
    try:
        await _mcp_initialize()
    except (httpx.TimeoutException, httpx.ConnectError) as exc:
        # _mcp_initialize already recycled the agency. Retry once with a fresh one.
        if _retry:
            logger.warning(f"[teams] MCP init failed ({exc}); restarting agency and retrying...")
            await start_agency_proxy()
            return await _mcp_call_inner(tool_name, arguments, _retry=False, timeout=timeout)
        raise HTTPException(status_code=504, detail="Teams MCP proxy init timed out")

    _mcp_id += 1
    payload = {
        "jsonrpc": "2.0",
        "id": _mcp_id,
        "method": "tools/call",
        "params": {"name": tool_name, "arguments": arguments or {}},
    }
    try:
        async with httpx.AsyncClient(timeout=timeout) as client:
            resp = await client.post(f"http://localhost:{AGENCY_PORT}/", json=payload)
            resp.raise_for_status()
            body = resp.text
    except (httpx.TimeoutException, httpx.ConnectError) as exc:
        # Agency is zombie — kill and retry once
        logger.warning(f"[teams] MCP call timed out ({exc}), restarting agency...")
        _kill_agency()
        if _retry:
            await start_agency_proxy()
            return await _mcp_call_inner(tool_name, arguments, _retry=False, timeout=timeout)
        raise HTTPException(status_code=504, detail="Teams MCP proxy timed out")
    # Agency wraps in SSE "data: " prefix — may have multiple lines
    lines = body.strip().splitlines()
    json_line = ""
    for ln in reversed(lines):
        stripped = ln.strip()
        if stripped.startswith("data: "):
            stripped = stripped[6:]
        if stripped:
            json_line = stripped
            break
    if not json_line:
        raise HTTPException(status_code=502, detail="Empty response from agency")
    result = json.loads(json_line)
    if "error" in result:
        raise HTTPException(status_code=502, detail=result["error"].get("message", str(result["error"])))
    content_parts = result.get("result", {}).get("content", [])
    text = content_parts[0].get("text", "") if content_parts else ""
    if text.startswith("Error:"):
        raise HTTPException(status_code=502, detail=text)
    return json.loads(text) if text.strip().startswith("{") or text.strip().startswith("[") else text


def _kill_agency():
    """Force-kill agency.exe and reset state — kills ALL agency on our port."""
    global _agency_proc, _mcp_initialized
    if isinstance(_agency_proc, subprocess.Popen):
        try:
            _agency_proc.kill()
        except Exception:
            pass
    # Also kill any agency.exe listening on our port (handles reused/orphaned processes)
    try:
        import re as _re
        out = subprocess.check_output(
            ["netstat", "-ano"], text=True, creationflags=subprocess.CREATE_NO_WINDOW
        )
        for line in out.splitlines():
            if f":{AGENCY_PORT}" in line and "LISTENING" in line:
                parts = line.split()
                pid = int(parts[-1])
                try:
                    subprocess.run(["taskkill", "/F", "/PID", str(pid)],
                                   capture_output=True, creationflags=subprocess.CREATE_NO_WINDOW)
                    logger.info(f"[teams] Killed agency.exe on port {AGENCY_PORT} (PID {pid})")
                except Exception:
                    pass
    except Exception:
        pass
    _agency_proc = None
    _mcp_initialized = False


# ── Helpers ────────────────────────────────────────────────
def _clean_html(html: str) -> str:
    text = re.sub(r"<[^>]+>", "", html or "")
    return text.replace("&nbsp;", " ").replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">").strip()


def _format_chat(c: dict, contact_names: dict[str, str] | None = None) -> dict:
    """Normalise a chat object from the MCP response.

    *contact_names* is an optional {chat_id: display_name} map built from
    the contacts cache so 1:1 chats show the other person's name.
    """
    topic = c.get("topic") or ""
    cid = c.get("id", "")
    chat_type = c.get("chatType", "") or c.get("chat_type", "") or c.get("type", "")
    preview = c.get("lastMessagePreview") or {}
    preview_body = preview.get("body", "")
    preview_from = preview.get("from", "")
    preview_time = preview.get("createdDateTime", "")

    # Infer chat type when MCP doesn't provide it
    if not chat_type:
        if "meeting_" in cid:
            chat_type = "meeting"
        elif topic:
            chat_type = "group"
        elif cid in _learned_chat_types:
            chat_type = _learned_chat_types[cid]
        # else: leave empty — shows 💬 until user opens the chat

    if not topic:
        if contact_names and cid in contact_names:
            topic = contact_names[cid]
        elif preview_from and not _is_self(preview_from):
            topic = preview_from
        else:
            topic = "Chat"
    return {
        "id": cid,
        "topic": topic,
        "chat_type": chat_type,
        "has_unread": c.get("hasUnreadMessages", False),
        "last_message": _clean_html(preview_body)[:200],
        "last_from": preview_from,
        "last_time": preview_time,
    }


def _sender_name(val) -> str:
    """Extract display name from a sender field (may be str or dict)."""
    if isinstance(val, dict):
        return (val.get("displayName") or "").strip()
    return (str(val) if val else "").strip()


def _body_text(val) -> str:
    """Extract body text from a body field (may be str or dict)."""
    if isinstance(val, dict):
        return val.get("content") or ""
    return str(val) if val else ""


def _format_message(m: dict) -> dict:
    """Normalise a message object from the MCP response."""
    sender = _sender_name(m.get("from") or m.get("sender"))
    body = _body_text(m.get("body") or m.get("content") or "")
    mentions = m.get("mentions") or []
    attachments = m.get("attachments") or []
    att_labels = []
    for a in attachments:
        if isinstance(a, dict):
            name = a.get("name") or a.get("contentType") or "file"
        else:
            name = "file"
        att_labels.append(name)
    return {
        "id": m.get("id", ""),
        "from": sender,
        "body": _clean_html(body),
        "subject": (m.get("subject") or "").strip(),
        "created": m.get("createdDateTime") or m.get("timestamp") or "",
        "last_modified": m.get("lastModifiedDateTime") or "",
        "mentions": [mn.get("displayName", "") if isinstance(mn, dict) else str(mn) for mn in mentions],
        "has_mention": bool(mentions),
        "attachments": att_labels,
    }


# ── Routes ─────────────────────────────────────────────────
class SendMessageRequest(BaseModel):
    content: str
    user_upn: str | None = None  # for new chats by UPN


@router.get("/status")
async def teams_status():
    """Check if agency.exe proxy is alive (auth is handled by SSO)."""
    return {
        "authenticated": _proxy_alive(),
    }


# Cache for ListChats to prevent auto-refresh from hammering agency.exe
_chats_cache: dict | None = None
_chats_cache_time: float = 0
_learned_chat_types: dict[str, str] = {}  # chat_id → "oneOnOne" | "group" (learned when user opens chat)
_CHATS_CACHE_TTL = 60  # serve cached data for 60s between actual agency calls

# Per-chat messages cache  {chat_id: {"data": ..., "time": float}}
_messages_cache: dict[str, dict] = {}
_MESSAGES_CACHE_TTL = 60  # cache messages for 60s per chat
_chats_fetch_in_progress = False  # prevent concurrent ListChats calls


@router.get("/chats")
async def chats():
    """Get recent chats with unread indicators."""
    global _chats_cache, _chats_cache_time, _chats_fetch_in_progress

    # Return cached data if fresh enough
    age = time.time() - _chats_cache_time
    if _chats_cache is not None and age < _CHATS_CACHE_TTL:
        return _chats_cache

    # If another request is already fetching, return stale cache or empty
    if _chats_fetch_in_progress:
        if _chats_cache is not None:
            return _chats_cache
        return {"chats": [], "error": ""}

    _chats_fetch_in_progress = True
    try:
        data = await _mcp_call("ListChats")
        logger.info(f"[teams] ListChats returned type={type(data).__name__}, keys={list(data.keys()) if isinstance(data, dict) else 'N/A'}")
        raw_chats = data.get("chats", []) if isinstance(data, dict) else []

        # Use existing contacts cache (instant) — refresh in background.
        # Seed from the durable learned-names map first so 1:1 chats where I sent
        # the last message still show the other person's name (not mine).
        contact_names = dict(_known_chat_names)
        contact_names.update({ct["chat_id"]: ct["name"] for ct in _contacts_cache})
        # Also build a quick inline map for chats where someone else sent last
        # (so 1:1 detection works even on first load before contacts cache fills)
        for chat in raw_chats:
            cid = chat.get("id", "")
            if cid in contact_names or "meeting_" in cid:
                continue
            topic = (chat.get("topic") or "").strip()
            if topic:
                continue
            preview = chat.get("lastMessagePreview") or {}
            from_name = (preview.get("from") or "").strip()
            if from_name and not _is_self(from_name):
                contact_names[cid] = from_name
                _known_chat_names[cid] = from_name
        # Fire-and-forget background refresh so chats return immediately
        asyncio.create_task(_build_contacts(raw_chats))

        formatted = [_format_chat(c, contact_names) for c in raw_chats]
        unread = sum(1 for c in formatted if c["has_unread"])
        result = {"chats": formatted, "unread_count": unread}
        _chats_cache = result
        _chats_cache_time = time.time()
        return result
    except HTTPException:
        _chats_fetch_in_progress = False
        raise
    except Exception as e:
        logger.exception("[teams] Error fetching chats")
        _chats_fetch_in_progress = False
        return {"chats": [], "error": str(e)}
    finally:
        _chats_fetch_in_progress = False


async def warm_chats():
    """Background startup warmup: prime the chats cache so the user's first
    Teams view is instant. If a reused/orphaned agency is stale, this runs the
    slow recycle path here (invisibly) instead of on the user's first click."""
    try:
        logger.info("[teams] Warming up chats cache in background...")
        result = await chats()
        n = len(result.get("chats", [])) if isinstance(result, dict) else 0
        logger.info(f"[teams] Warmup complete — {n} chats cached")
    except Exception as e:
        logger.warning(f"[teams] Chats warmup failed (will retry on demand): {e}")


# ── Graph 429 throttle cooldown (account-wide) ───────────────────────────────
# Graph throttling is per-account, not per-chat: once ListChatMessages returns a
# 429, every direct call keeps 429-ing for the Retry-After window. Track a single
# global cooldown so we skip the (doomed) direct call and go straight to the
# search fallback — this halves Graph load during throttling and lets the limit
# clear instead of feeding it (previously every chat open did direct(429)+search).
_direct_cooldown_until: float = 0.0
_THROTTLE_DEFAULT_BACKOFF = 60.0  # seconds, when Retry-After can't be parsed


def _throttle_backoff(exc: Exception) -> float | None:
    """If exc is a Graph 429/throttle error, return backoff seconds; else None."""
    msg = (getattr(exc, "detail", None) or str(exc) or "").lower()
    if "429" not in msg and "throttl" not in msg and "too many requests" not in msg:
        return None
    m = re.search(r"after\s+(\d+)\s*(second|minute)", msg)
    if m:
        n = int(m.group(1))
        return float(n * 60 if m.group(2) == "minute" else n)
    return _THROTTLE_DEFAULT_BACKOFF


def _in_direct_cooldown() -> float:
    """Seconds remaining in the direct-call 429 cooldown (0 if not throttled)."""
    return max(0.0, _direct_cooldown_until - time.time())


@router.get("/chats/{chat_id}/messages")
async def messages(chat_id: str):
    """Get messages from a specific chat (cached for 60s).

    Primary path is a direct ListChatMessages call (full, in-order thread).
    Falls back to SearchTeamMessagesQueryParameters (KQL keyword search) only
    if the direct call fails or returns nothing.
    """
    try:
        cached = _messages_cache.get(chat_id)
        if cached and (time.time() - cached["time"]) < cached.get("ttl", _MESSAGES_CACHE_TTL):
            return cached["data"]

        # ── Primary: direct ListChatMessages (complete, in-order history) ──
        # This returns the full recent thread. The KQL search below is a legacy
        # fallback from when ListChatMessages timed out (IcM 810952328, since
        # resolved); search only surfaces messages matching a member's name, so
        # it silently drops messages in busy group chats. Prefer the direct call.
        formatted_msgs = []
        error = None
        global _direct_cooldown_until
        cooldown = _in_direct_cooldown()
        if cooldown > 0:
            # Account is throttled — the direct call would just 429 again. Skip
            # straight to search so we don't waste a Graph call feeding the limit.
            logger.info(f"[teams] Skipping direct ListChatMessages for "
                        f"{chat_id[:40]}… — 429 cooldown {cooldown:.0f}s left; using search")
        else:
            try:
                direct = await _mcp_call("ListChatMessages", {"chatId": chat_id}, timeout=60.0)
                raw_direct = direct.get("messages", []) if isinstance(direct, dict) else []
                for m in raw_direct:
                    fm = _format_message(m)
                    # Skip Teams system events (call started/ended, members added) —
                    # they have no body text and no attachments.
                    if not fm["body"] and not fm["attachments"]:
                        continue
                    formatted_msgs.append(fm)
                # Newest first (matches the existing tile ordering).
                formatted_msgs.sort(key=lambda x: x.get("created", ""), reverse=True)
            except Exception as e:
                backoff = _throttle_backoff(e)
                if backoff:
                    _direct_cooldown_until = time.time() + backoff
                    logger.warning(f"[teams] Direct ListChatMessages throttled (429) for "
                                   f"{chat_id[:40]}… — pausing direct calls {backoff:.0f}s, using search")
                else:
                    logger.warning(f"[teams] Direct ListChatMessages failed for "
                                   f"{chat_id[:40]}… — falling back to search: {e}")

        # ── Fallback: KQL keyword search (only if direct yielded nothing) ──
        if not formatted_msgs:
            data = await _search_fetch_messages(chat_id)
            raw_msgs = data.get("messages", []) if isinstance(data, dict) else []
            error = data.get("error") if isinstance(data, dict) else None
            formatted_msgs = [_format_message(m) for m in raw_msgs]

        result = {"messages": formatted_msgs}
        if error:
            result["error"] = error

        # Learn chat type from message senders (excludes bots/system)
        if formatted_msgs and chat_id not in _learned_chat_types:
            senders = {m.get("from", "") for m in formatted_msgs if m.get("from")}
            # Filter out empty/system senders
            senders.discard("")
            if len(senders) > 2:
                _learned_chat_types[chat_id] = "group"
            elif len(senders) <= 2:
                _learned_chat_types[chat_id] = "oneOnOne"
            # Invalidate chats cache so next render picks up the learned type
            global _chats_cache_time
            _chats_cache_time = 0
        # Cache errors for only 15s so retries happen sooner
        ttl = 15 if error else _MESSAGES_CACHE_TTL
        _messages_cache[chat_id] = {"data": result, "time": time.time(), "ttl": ttl}
        return result
    except HTTPException:
        raise
    except Exception as e:
        logger.exception("[teams] Error fetching messages")
        return {"messages": [], "error": str(e)}


# Per-thread cache for direct ListChatMessages fetches {chat_id: {data, time}}
_direct_messages_cache: dict[str, dict] = {}
_DIRECT_MESSAGES_TTL = 30  # seconds


@router.get("/chat-messages/{chat_id:path}")
async def chat_messages_direct(chat_id: str):
    """Fetch messages for a chat/meeting thread directly via ListChatMessages.

    Unlike /chats/{id}/messages (which uses KQL search keyed on a person's name),
    this calls ListChatMessages directly by thread id. It works reliably for
    meeting chats and is used by the Today tile's per-meeting "Chat" button.
    Teams system event messages (call started/ended, members added) are filtered out.
    """
    global _direct_cooldown_until
    try:
        cached = _direct_messages_cache.get(chat_id)
        if cached and (time.time() - cached["time"]) < _DIRECT_MESSAGES_TTL:
            return cached["data"]
        cooldown = _in_direct_cooldown()
        if cooldown > 0:
            # Account is throttled — don't spend a 60s call that will 429. Return a
            # clear, retryable message so the UI can show "rate-limited" not "empty".
            return {"messages": [], "error": (
                f"Microsoft Teams is rate-limiting requests — retry in "
                f"{cooldown:.0f}s.")}
        data = await _mcp_call("ListChatMessages", {"chatId": chat_id}, timeout=60.0)
        raw_msgs = data.get("messages", []) if isinstance(data, dict) else []
        formatted = []
        for m in raw_msgs:
            fm = _format_message(m)
            # System event messages have no body text and no attachments — skip them.
            if not fm["body"] and not fm["attachments"]:
                continue
            formatted.append(fm)
        formatted.sort(key=lambda x: x.get("created", ""))  # oldest first (newest at bottom)
        result = {"messages": formatted}
        _direct_messages_cache[chat_id] = {"data": result, "time": time.time()}
        return result
    except Exception as e:
        # A 429 surfaces as HTTPException(502) with a throttle message — catch it
        # here (before re-raising other HTTPExceptions) so the cooldown is set.
        backoff = _throttle_backoff(e)
        if backoff:
            _direct_cooldown_until = time.time() + backoff
            logger.warning(f"[teams] Direct ListChatMessages throttled (429) for "
                           f"{chat_id[:40]}… — pausing direct calls {backoff:.0f}s")
            return {"messages": [], "error": (
                f"Microsoft Teams is rate-limiting requests — retry in {backoff:.0f}s.")}
        if isinstance(e, HTTPException):
            raise
        logger.exception("[teams] Error fetching chat messages directly")
        return {"messages": [], "error": str(e)}


# ── Search-based message fetching (fallback for non-meeting 1:1/group chats) ──


async def _search_fetch_messages(chat_id: str) -> dict:
    """Fetch chat messages using SearchTeamMessagesQueryParameters.

    Since agency.exe's ListChatMessages is broken (IcM 810952328 — backend
    timeouts), we use KQL search to find recent messages involving the chat
    members.
    """
    t0 = time.time()

    # ── Step 1: Determine the other person's name from cached chat list ──
    # We prefer display names for search (KQL keyword search is more reliable
    # than from: email, and GetChat/ListChatMembers don't return emails).
    person_name = None
    chat_type = None

    # Check formatted chat cache first (fast, no API call)
    if _chats_cache:
        for c in _chats_cache.get("chats", []):
            if c.get("id") == chat_id:
                chat_type = c.get("chat_type", "")
                topic = c.get("topic", "")
                last_from = c.get("last_from", "")
                # For 1:1 chats, topic is the other person's name
                if topic and topic not in ("1:1 Chat", "Group Chat", "Meeting Chat", "Chat"):
                    person_name = topic
                elif last_from and not _is_self(last_from):
                    person_name = last_from
                break

    # If cache miss, try ListChatMembers to get member names directly
    if person_name is None:
        try:
            logger.info(f"[teams] Cache miss — calling ListChatMembers for {chat_id[:40]}…")
            members_data = await _mcp_call("ListChatMembers", {"chatId": chat_id}, timeout=60.0)
            logger.info(f"[teams] ListChatMembers type={type(members_data).__name__}, "
                         f"snippet={str(members_data)[:500]}")
            members_list = []
            if isinstance(members_data, dict):
                members_list = (members_data.get("members") or members_data.get("value")
                                or members_data.get("results") or [])
            elif isinstance(members_data, list):
                members_list = members_data
            for m in members_list:
                if not isinstance(m, dict):
                    continue
                name = m.get("displayName") or m.get("name") or ""
                if not name:
                    ea = m.get("emailAddress")
                    if isinstance(ea, dict):
                        name = ea.get("name") or ea.get("address") or ""
                if name and not _is_self(name):
                    person_name = name
                    logger.info(f"[teams] Found member: {person_name}")
                    # Remember it so the chat list shows this person even on polls
                    # where I sent the last message.
                    if len(members_list) <= 2:
                        _known_chat_names[chat_id] = person_name
                    break
        except Exception as e:
            logger.warning(f"[teams] ListChatMembers failed: {e}")

    if not person_name:
        return {"messages": [], "error": "Could not determine chat members — click a different chat or try search"}

    # ── Step 2: Single keyword search + chatId filtering ──
    # Strip parenthetical like "(UEM CAT)" — search splits into individual terms
    # and "CAT" / "UEM" match messages in unrelated chats
    search_name = re.sub(r"\s*\(.*?\)\s*", " ", person_name).strip()
    if not search_name:
        search_name = person_name  # fallback to original if nothing left

    # Use just the person's first name as keyword — broader match, catches both
    # sides of conversation. chatId filtering removes cross-chat noise.
    # Using full name in quotes for precision, first name alone as fallback.
    query = f'"{search_name}"'
    try:
        logger.info(f"[teams] Searching: {query} (chatId filter: {chat_id[:40]}…)")
        result = await _mcp_call("SearchTeamMessagesQueryParameters", {
            "queryString": query,
            "size": 25,
        }, timeout=90.0)
        elapsed = time.time() - t0
        logger.info(f"[teams] Search OK in {elapsed:.1f}s")
    except Exception as e:
        elapsed = time.time() - t0
        logger.warning(f"[teams] Search failed ({elapsed:.1f}s): {e}")
        # Fallback: Try natural language search via M365 Copilot
        try:
            logger.info(f"[teams] Falling back to NL search for '{person_name}'")
            result = await _mcp_call("SearchTeamsMessages", {
                "message": f"recent messages in my chat with {search_name}",
            }, timeout=90.0)
        except Exception as e2:
            elapsed = time.time() - t0
            logger.warning(f"[teams] NL search also failed ({elapsed:.1f}s): {e2}")
            return {"messages": [], "error": f"Search failed — {e2}"}

    messages = _parse_search_results(result, chat_id=chat_id)

    # If exact phrase returned nothing for this chat, retry with just first name
    # (broader match — "Dan" instead of "Dan Andersen")
    if not messages:
        first_name = search_name.split()[0] if " " in search_name else ""
        if first_name and len(first_name) >= 3:
            try:
                logger.info(f"[teams] No matches — retrying with first name: {first_name!r}")
                result2 = await _mcp_call("SearchTeamMessagesQueryParameters", {
                    "queryString": first_name,
                    "size": 25,
                }, timeout=90.0)
                messages = _parse_search_results(result2, chat_id=chat_id)
            except Exception:
                pass

    messages.sort(key=lambda m: m.get("createdDateTime", ""), reverse=True)
    elapsed = time.time() - t0
    logger.info(f"[teams] Total {len(messages)} messages in {elapsed:.1f}s")
    return {"messages": messages}

def _parse_search_results(result: Any, chat_id: str = None) -> list[dict]:
    """Parse SearchTeamMessagesQueryParameters output into message objects.

    Response shape from agency.exe:
    {rawResponse: '{"value":[{"hitsContainers":[{"hits":[
        {"summary":"...", "resource":{"id":"...", "createdDateTime":"...",
         "from":{"emailAddress":{"name":"...","address":"..."}},
         "body":{"content":"..."}, ...}}
    ]}]}]}'}

    If *chat_id* is given, only messages whose resource.chatId matches are kept.
    """
    messages = []
    if not result:
        return messages

    # Unwrap rawResponse if present
    data = result
    if isinstance(data, dict) and "rawResponse" in data:
        try:
            data = json.loads(data["rawResponse"])
        except (json.JSONDecodeError, TypeError):
            logger.warning("[teams] Failed to parse rawResponse JSON")
            return messages

    if isinstance(data, str):
        try:
            data = json.loads(data)
        except (json.JSONDecodeError, TypeError):
            return messages

    if not isinstance(data, dict):
        return messages

    logged_keys = False
    skipped = 0

    # Navigate: value[*].hitsContainers[*].hits[*]
    for val in data.get("value", [data]):
        if not isinstance(val, dict):
            continue
        for hc in val.get("hitsContainers", [val]):
            if not isinstance(hc, dict):
                continue
            for hit in hc.get("hits", []):
                if not isinstance(hit, dict):
                    continue
                resource = hit.get("resource", hit)
                summary = hit.get("summary", "")

                # Log keys from the first resource for debugging
                if not logged_keys and isinstance(resource, dict):
                    logger.info(f"[teams] First result resource keys: {sorted(resource.keys())}")
                    web_link = resource.get("webLink", "")
                    res_chat_id = resource.get("chatId", "")
                    logger.info(f"[teams] chatId={res_chat_id!r}, webLink={web_link[:120]}")
                    logged_keys = True

                # ── Filter by chatId if provided ──
                if chat_id and isinstance(resource, dict):
                    res_chat_id = resource.get("chatId") or ""
                    if res_chat_id and res_chat_id != chat_id:
                        skipped += 1
                        continue
                    # Also try extracting from webLink if no chatId field
                    if not res_chat_id:
                        web_link = resource.get("webLink") or ""
                        if web_link:
                            # webLink: https://teams.../l/message/{threadId}/{msgId}?...
                            # threadId is URL-encoded chat identifier
                            m_link = re.search(r"/message/([^/]+)/", web_link)
                            if m_link:
                                link_thread = unquote(m_link.group(1))
                                if link_thread != chat_id:
                                    skipped += 1
                                    continue

                # Extract sender — may be {emailAddress: {name, address}} or {user: {displayName}}
                sender_raw = resource.get("from") or resource.get("sender") or ""
                sender = ""
                if isinstance(sender_raw, dict):
                    ea = sender_raw.get("emailAddress") or sender_raw.get("user") or sender_raw
                    sender = ea.get("name") or ea.get("displayName") or ea.get("address") or ""
                elif isinstance(sender_raw, str):
                    sender = sender_raw

                # Extract body — may be {content: "..."} or plain string
                body_raw = resource.get("body") or ""
                if isinstance(body_raw, dict):
                    body = body_raw.get("content") or ""
                else:
                    body = str(body_raw) if body_raw else ""
                # Fall back to hit summary if body is empty
                if not body and summary:
                    body = summary

                created = (resource.get("createdDateTime")
                           or resource.get("lastModifiedDateTime") or "")

                if sender or body:
                    messages.append({
                        "id": resource.get("id", ""),
                        "from": sender,
                        "body": body,
                        "createdDateTime": created,
                        "mentions": [],
                        "has_mention": False,
                        "attachments": [],
                    })

    # Sort by time descending (newest first)
    messages.sort(key=lambda m: m.get("createdDateTime", ""), reverse=True)
    if skipped:
        logger.info(f"[teams] Filtered out {skipped} messages from other chats")
    return messages


@router.post("/chats/{chat_id}/send")
async def send(chat_id: str, req: SendMessageRequest):
    """Send a message to an existing chat."""
    try:
        await _mcp_call("SendMessageToChat", {"chatId": chat_id, "content": req.content})
        return {"status": "sent"}
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@router.post("/send-to-user")
async def send_to_user(req: SendMessageRequest):
    """Send a message directly to a user by UPN (creates/gets 1:1 chat)."""
    if not req.user_upn:
        raise HTTPException(status_code=400, detail="user_upn is required")
    try:
        await _mcp_call("SendMessageToUser", {"userIdOrUpn": req.user_upn, "content": req.content})
        return {"status": "sent"}
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


# ── Contacts cache (name → chat_id) from chat previews ────
_contacts_cache: list[dict] = []
_contacts_cache_time: float = 0
_CONTACTS_TTL = 600  # 10 minutes
# Manually added names from UPN sends (upn → display_name) for immediate resolution
_upn_send_names: dict[str, str] = {}
# Durable {chat_id → other person's display name} for 1:1 chats. Unlike the
# contacts cache (rebuilt every poll from current previews), this accumulates and
# never drops a learned name, so a 1:1 chat still shows the other person even on
# polls where *I* sent the last message (otherwise the title would fall back to
# my own name or a generic "Chat").
_known_chat_names: dict[str, str] = {}


async def _build_contacts(raw_chats: list[dict] | None = None) -> list[dict]:
    """Build contacts from recent chat previews (fast, no extra API calls).

    Each contact has {name, chat_id} so we can send via SendMessageToChat
    without needing to resolve emails (which requires slow ListChatMembers calls).
    """
    global _contacts_cache, _contacts_cache_time
    if _contacts_cache and (time.time() - _contacts_cache_time) < _CONTACTS_TTL:
        return _contacts_cache

    # Use pre-fetched data if provided, otherwise fetch
    if raw_chats is None:
        try:
            data = await _mcp_call("ListChats")
        except Exception:
            logger.warning("[teams] Failed to fetch chats for contacts cache")
            return _contacts_cache or []
        raw_chats = data.get("chats", []) if isinstance(data, dict) else []

    seen_names: set[str] = set()
    contacts: list[dict] = []

    # Pass 1: Extract names from lastMessagePreview (instant)
    # Filter to likely 1:1 chats: no topic, and not a meeting chat
    unknown_cids: list[str] = []  # chats where Joe sent last — name unknown
    for chat in raw_chats:
        cid = chat.get("id", "")
        topic = (chat.get("topic") or "").strip()
        # Skip meeting chats
        if "meeting_" in cid:
            continue
        # Skip group chats (they have a topic set by users)
        if topic:
            continue
        preview = chat.get("lastMessagePreview") or {}
        from_name = (preview.get("from") or "").strip()
        if not from_name or _is_self(from_name):
            unknown_cids.append(cid)
        elif from_name.lower() not in seen_names:
            seen_names.add(from_name.lower())
            contacts.append({"name": from_name, "chat_id": cid})
            _known_chat_names[cid] = from_name

    # Pass 2 removed — ListChatMessages calls take 30-65s each and monopolize
    # agency, blocking user-initiated message loads. Contacts with unknown names
    # are simply omitted; they'll resolve when the user clicks that chat.

    contacts.sort(key=lambda c: c["name"].lower())
    _contacts_cache = contacts
    _contacts_cache_time = time.time()
    logger.info(f"[teams] Built contacts cache: {len(contacts)} contacts from chat previews")
    return contacts


def _get_current_user_hints() -> tuple[str, str]:
    """Get current user's alias and display name (guard-safe).

    Alias comes from %USERNAME%; the display name comes from
    outlook_agent.get_current_user_name(), which avoids the Outlook Object
    Model Guard address prompt. Result is cached on first success.
    """
    username = os.environ.get("USERNAME", "").lower()
    cached = getattr(_get_current_user_hints, "_display_name", "")
    # Try to get display name from Outlook COM. Only cache a successful, non-empty
    # result — otherwise a transient COM failure at startup (Outlook not ready yet)
    # would poison the cache for the whole process lifetime and permanently break
    # self-detection, making 1:1 chats show my own name as the title.
    if not cached:
        # Guard-safe: ns.CurrentUser.Name trips Outlook's Object Model Guard
        # ("A program is trying to access email address information") on this
        # managed device. outlook_agent.get_current_user_name() derives the
        # display name from DefaultStore.DisplayName / the Windows identity,
        # which the guard does NOT prompt on. (See outlook_agent.py:198-201.)
        try:
            from agents.outlook_agent import get_current_user_name
            cached = (get_current_user_name() or "").lower()
        except Exception:
            cached = ""
        if cached:
            _get_current_user_hints._display_name = cached
    return username, cached


def _is_self(name: str) -> bool:
    """Check if a name is the current user.

    Matches on the Outlook display name when available, and falls back to
    alias/token heuristics so self-detection still works if the COM lookup is
    temporarily unavailable (aliases are often a first-name fragment + surname,
    e.g. "jolurie" for "Joe Lurie").
    """
    n = (name or "").strip().lower()
    if not n:
        return False
    alias, display = _get_current_user_hints()
    if display and n == display:
        return True
    compact = re.sub(r"[^a-z]", "", n)          # "joe lurie" -> "joelurie"
    if display:
        dcompact = re.sub(r"[^a-z]", "", display)
        if compact and compact == dcompact:
            return True
    if alias:
        if alias in n or alias in compact:
            return True
        parts = n.split()
        if len(parts) >= 2 and alias.endswith(parts[-1]) and alias.startswith(parts[0][0]):
            return True
    return False


def _fuzzy_match(query: str, contacts: list[dict]) -> dict | None:
    """Find the best matching contact by name (case-insensitive).

    Strict matching to avoid sending to the wrong person:
    - Exact match → instant return
    - Starts-with or contains → high confidence
    - SequenceMatcher fallback requires at least one query word in the name
    - Threshold: 0.7 (was 0.5 — too loose)
    """
    query_lower = query.lower().strip()
    if not query_lower:
        return None

    query_words = set(query_lower.split())
    best_match = None
    best_score = 0.0

    for c in contacts:
        name_lower = c["name"].lower()
        name_words = set(name_lower.split())
        # Exact match
        if name_lower == query_lower:
            return c
        # Starts-with match (high priority)
        if name_lower.startswith(query_lower):
            score = 0.95
        # Contains match
        elif query_lower in name_lower:
            score = 0.85
        # Any query word matches a name word exactly (first or last name)
        elif query_words & name_words:
            score = 0.80
        else:
            # SequenceMatcher but ONLY if at least one query word appears
            # as a substring in the name — prevents wild mismatches
            has_overlap = any(qw in name_lower for qw in query_words if len(qw) >= 3)
            if has_overlap:
                score = SequenceMatcher(None, query_lower, name_lower).ratio()
            else:
                score = 0.0  # no word overlap → skip

        if score > best_score:
            best_score = score
            best_match = c

    if best_match and best_score >= 0.7:
        logger.info(f"[teams] Fuzzy match: '{query}' → '{best_match['name']}' (score={best_score:.2f})")
        return best_match
    logger.warning(f"[teams] No match for '{query}' (best_score={best_score:.2f})")
    return None


class SendByNameRequest(BaseModel):
    instruction: str  # natural language e.g. "Send message to Dan Anderson about the project"


@router.get("/contacts")
async def get_contacts():
    """Return cached contacts (name + email) from recent 1:1 chats."""
    try:
        contacts = await _build_contacts()
        return {"contacts": contacts}
    except HTTPException:
        raise
    except Exception as e:
        logger.exception("[teams] Error building contacts")
        return {"contacts": [], "error": str(e)}


# ── AI message composition via Copilot CLI ─────────────────

def _find_copilot_exe() -> str:
    """Auto-discover copilot.exe from WinGet packages."""
    winget_dir = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "WinGet", "Packages")
    if os.path.isdir(winget_dir):
        for d in os.listdir(winget_dir):
            if d.startswith("GitHub.Copilot_"):
                candidate = os.path.join(winget_dir, d, "copilot.exe")
                if os.path.isfile(candidate):
                    return candidate
    return "copilot.exe"


COPILOT_EXE = _find_copilot_exe()


def _compose_message_sync(instruction: str, recipient_name: str) -> str:
    """Call Copilot CLI to compose a friendly Teams chat message from a natural language instruction."""
    prompt = f"""You are composing a short Teams chat message on behalf of the user.

Recipient: {recipient_name}
User's instruction: {instruction}

Write ONLY the chat message text — nothing else. No quotes, no explanation, no metadata.
Keep it conversational, friendly, and concise (1-3 sentences). Use the recipient's first name.
If the instruction says "ask about X", write a friendly question about X.
If the instruction says "tell/let know about X", write an informational message about X.
If the instruction says "remind about X", write a gentle reminder about X.

Example:
Instruction: "ask him how his extended weekend was and what he's working on"
Message: Hey Joe! Hope you had a great extended weekend -- how was it? Also curious what you're working on now. What's on your plate?

Important: Use only plain ASCII characters. Do NOT use em dashes, smart quotes, or other special Unicode characters."""

    try:
        result = subprocess.run(
            [COPILOT_EXE, "-p", prompt, "-s", "--output-format", "json"],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=30,
            cwd=os.path.dirname(os.path.dirname(__file__)),
            creationflags=subprocess.CREATE_NO_WINDOW,
        )
        if result.returncode != 0:
            logger.error(f"[teams] Copilot CLI compose error: {result.stderr[:200]}")
            return ""

        # Parse JSONL — find assistant.message
        for line in result.stdout.strip().splitlines():
            line = line.strip()
            if not line:
                continue
            try:
                obj = json.loads(line)
                if obj.get("type") == "assistant.message":
                    text = obj.get("data", {}).get("content", "")
                    # Strip any markdown quotes or extra whitespace
                    text = text.strip().strip('"').strip("'").strip()
                    # Replace Unicode chars that get mojibaked via MCP/Teams
                    text = text.replace("\u2014", "--")   # em dash
                    text = text.replace("\u2013", "-")    # en dash
                    text = text.replace("\u2018", "'").replace("\u2019", "'")  # smart quotes
                    text = text.replace("\u201c", '"').replace("\u201d", '"')
                    text = text.replace("\u2026", "...")   # ellipsis
                    return text
            except json.JSONDecodeError:
                continue

        # Fallback: try to use raw stdout
        raw = result.stdout.strip()
        if raw and not raw.startswith("{"):
            return raw
        logger.warning(f"[teams] AI compose returned no assistant.message. stdout length={len(result.stdout)}")
        return ""

    except subprocess.TimeoutExpired:
        logger.warning("[teams] Copilot CLI compose timed out")
    except Exception as e:
        logger.error(f"[teams] Copilot CLI compose error: {e}")

    return ""


def _parse_recipient(instruction: str) -> tuple[str, str]:
    """Parse recipient name and message intent from natural language.

    Returns (name, remaining_instruction).
    Patterns:
      "send message to Dan Anderson about the project" → ("Dan Anderson", "about the project")
      "message Dan Anderson. Ask him about X" → ("Dan Anderson", "Ask him about X")
      "Dan Anderson: Hey what's up" → ("Dan Anderson", "Hey what's up")
      "send message to Don Brown congratulating him" → ("Don Brown", "congratulating him")
    """
    text = instruction.strip()

    # Words that signal the end of a person's name and start of the intent.
    # Broad list so we don't miss natural-language verbs/prepositions.
    _INTENT_WORDS = (
        r"about|ask|tell|remind|check|let|see\s+if|find\s+out|follow\s+up|"
        r"saying|and\s+ask|congratulat|thank|wish|invit|inform|updat|notif|"
        r"ping|regarding|re:|that|to\s+(?:ask|check|see|let|find|remind|tell|congratulate|thank)|"
        r"with\s+(?:a|the|an|some)|if\s+|whether\s+|when\s+|where\s+|how\s+|what\s+|"
        r"I\s+|we\s+|he\s+|she\s+|they\s+"
    )

    # Pattern 1: "send [a] message to NAME <intent_word>..." or "send ... to NAME. REST"
    m = re.match(
        r"(?:send\s+(?:a\s+)?(?:message|chat|teams?\s*(?:message|chat)?)\s+to\s+)"
        r"(.+?)(?:\.\s*|\s*,\s*|\s+(?=(?:" + _INTENT_WORDS + r")))"
        r"(.*)",
        text, re.IGNORECASE,
    )
    if m:
        return m.group(1).strip(), m.group(2).strip()

    # Pattern 2: "message NAME. REST"
    m = re.match(r"(?:message\s+)(.+?)(?:\.\s*|\s*,\s*)(.*)", text, re.IGNORECASE)
    if m:
        return m.group(1).strip(), m.group(2).strip()

    # Pattern 3: "NAME: REST"
    m = re.match(r"^([^:]{2,40}):\s*(.+)", text)
    if m:
        return m.group(1).strip(), m.group(2).strip()

    # Pattern 4: "to NAME. REST" or "to NAME, REST"
    m = re.match(r"(?:to\s+)(.+?)(?:\.\s*|\s*,\s*)(.*)", text, re.IGNORECASE)
    if m:
        return m.group(1).strip(), m.group(2).strip()

    return "", text

class ComposeRequest(BaseModel):
    instruction: str


@router.post("/compose")
async def compose_message(req: ComposeRequest):
    """Parse natural language, resolve name, compose message via AI — but DON'T send.
    Returns {recipient, chat_id, message} for the frontend confirmation modal."""
    if not req.instruction:
        raise HTTPException(status_code=400, detail="Instruction is required")

    # 1. Parse recipient + instruction
    name, intent = _parse_recipient(req.instruction)
    if not name:
        # Could not parse structured command — ask for UPN with the whole instruction as context
        logger.info(f"[teams] Could not parse recipient from: '{req.instruction[:80]}', asking for UPN")
        return {
            "recipient": "",
            "chat_id": "",
            "message": "",
            "needs_upn": True,
            "parse_failed": True,
        }

    # 2. Resolve name to contact
    contacts = await _build_contacts()
    match = _fuzzy_match(name, contacts)
    display_name = match["name"] if match else name

    # 3. Check if intent is too vague (e.g. "about Daily Hub") — ask user for more detail
    action_patterns = re.compile(
        r"^(ask|tell|remind|check|let|see if|find out|follow up|inquire|congratulat\w*|thank\w*|wish\w*|invit\w*|say\w*|mention\w*|inform\w*|updat\w*|notify\w*|ping\w*|messag\w*|writ\w*|send\w*|shar\w*|request\w*)",
        re.IGNORECASE,
    )
    if intent and not action_patterns.match(intent) and len(intent.split()) <= 5:
        logger.info(f"[teams] Intent too vague for AI compose: '{intent}', asking for detail")
        return {
            "recipient": display_name,
            "chat_id": match.get("chat_id", "") if match else "",
            "message": "",
            "needs_detail": True,
            "topic": intent,
            "needs_upn": not match,
        }

    # 4. AI-compose the message
    logger.info(f"[teams] Composing AI message for '{display_name}', intent: '{intent[:60]}...'")
    loop = asyncio.get_event_loop()
    composed = await loop.run_in_executor(
        None, _compose_message_sync, req.instruction, display_name
    )
    logger.info(f"[teams] AI composed: {'YES' if composed else 'FAILED (empty)'}")
    message_text = composed or intent or req.instruction

    if not match:
        # Contact not in recent chats — ask for UPN
        return {
            "recipient": name,
            "chat_id": "",
            "message": message_text,
            "needs_upn": True,
        }

    return {
        "recipient": match["name"],
        "chat_id": match.get("chat_id", ""),
        "message": message_text,
    }


class DirectSendRequest(BaseModel):
    chat_id: str = ""
    upn: str = ""
    message: str
    recipient: str = ""


@router.post("/send-direct")
async def send_direct(req: DirectSendRequest):
    """Send a pre-composed message via chat_id or UPN (after user confirmation)."""
    if not req.message:
        raise HTTPException(status_code=400, detail="Message is required")
    if not req.chat_id and not req.upn:
        raise HTTPException(status_code=400, detail="chat_id or upn is required")
    try:
        if req.chat_id:
            await _mcp_call("SendMessageToChat", {"chatId": req.chat_id, "content": req.message})
        else:
            await _mcp_call("SendMessageToUser", {"userIdOrUpn": req.upn, "content": req.message})
            # Invalidate contacts cache so next refresh picks up the new chat
            global _contacts_cache_time
            _contacts_cache_time = 0
            # Remember this name for immediate chat label resolution
            if req.recipient:
                _upn_send_names[req.upn.lower()] = req.recipient
        return {
            "status": "sent",
            "resolved_to": req.recipient,
            "message_sent": req.message,
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@router.post("/send-by-name")
async def send_by_name(req: SendByNameRequest):
    """Parse natural language, resolve name, compose message via AI, and send."""
    if not req.instruction:
        raise HTTPException(status_code=400, detail="Instruction is required")

    # 1. Parse recipient + instruction
    name, intent = _parse_recipient(req.instruction)
    if not name:
        raise HTTPException(
            status_code=400,
            detail='Could not parse a recipient. Try: "Send message to Dan Anderson about the project"',
        )

    # 2. Resolve name to contact
    contacts = await _build_contacts()
    match = _fuzzy_match(name, contacts)
    if not match:
        raise HTTPException(
            status_code=404,
            detail=f"Could not find a contact matching '{name}'. Try using their full name.",
        )

    # 3. Compose message via AI (or use direct text if it looks like a ready message)
    # If the intent looks like a direct message (no action verbs), send as-is
    action_patterns = re.compile(
        r"^(ask|tell|remind|check|let|see if|find out|follow up|inquire|congratulate|thank|wish|invite)",
        re.IGNORECASE,
    )
    if action_patterns.match(intent):
        # Use AI to compose from instruction
        loop = asyncio.get_event_loop()
        composed = await loop.run_in_executor(
            None, _compose_message_sync, req.instruction, match["name"]
        )
        if not composed:
            # Fallback: send the instruction text itself
            composed = intent
        message_text = composed
    else:
        # Direct message text — send as-is
        message_text = intent if intent else req.instruction

    # 4. Send via MCP using chat_id (no email resolution needed)
    chat_id = match.get("chat_id", "")
    try:
        if chat_id:
            await _mcp_call("SendMessageToChat", {"chatId": chat_id, "content": message_text})
        else:
            # Fallback: try SendMessageToUser with display name
            await _mcp_call("SendMessageToUser", {"userIdOrUpn": match["name"], "content": message_text})
        return {
            "status": "sent",
            "resolved_to": match["name"],
            "chat_id": chat_id,
            "message_sent": message_text,
        }
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


# ── Channels: follow list, activity digest, replies ─────────
# The user opts in to specific channels (Teams keeps its own notification
# config private — no API exposes it — so we mirror it once via a follow list).
_FOLLOWS_FILE = os.path.join(os.path.dirname(__file__), "..", "channel_follows.json")

# Caches (channels/teams change rarely; activity polled on the 60s Teams loop).
_teams_cache: list | None = None
_teams_cache_time: float = 0
_TEAMS_CACHE_TTL = 60 * 60

_channels_cache: dict[str, dict] = {}      # team_id -> {"data": [...], "time": float}
_CHANNELS_CACHE_TTL = 60 * 60

_channel_activity_cache: dict | None = None
_channel_activity_cache_time: float = 0
_CHANNEL_ACTIVITY_TTL = 120
_MAX_ACTIVITY_CHANNELS = 25  # safety cap on how many followed channels we poll per digest
_ACTIVITY_ROOTS_PER_CHANNEL = 15  # root posts fetched per channel (candidates for resurfacing)
_ACTIVITY_FETCH_CONCURRENCY = 6   # concurrent per-channel message-list fetches


def _load_follows() -> list[dict]:
    """Return the persisted channel follow list."""
    try:
        with open(_FOLLOWS_FILE, encoding="utf-8") as f:
            data = json.load(f)
        follows = data.get("follows", []) if isinstance(data, dict) else data
        return follows if isinstance(follows, list) else []
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return []


def _save_follows(follows: list[dict]) -> None:
    with open(_FOLLOWS_FILE, "w", encoding="utf-8") as f:
        json.dump({"follows": follows}, f, indent=2)


def _as_list(data: Any, key: str) -> list:
    """Normalise an MCP result that may be {key:[...]} or a bare list."""
    if isinstance(data, dict):
        return data.get(key) or []
    return data if isinstance(data, list) else []


@router.get("/teams")
async def list_teams():
    """List all teams the user belongs to, with a followed-channel count each."""
    global _teams_cache, _teams_cache_time
    try:
        if _teams_cache is not None and (time.time() - _teams_cache_time) < _TEAMS_CACHE_TTL:
            teams = _teams_cache
        else:
            data = await _mcp_call("ListTeams", timeout=60)
            teams = _as_list(data, "teams")
            _teams_cache = teams
            _teams_cache_time = time.time()
        counts: dict[str, int] = {}
        for f in _load_follows():
            counts[f.get("team_id", "")] = counts.get(f.get("team_id", ""), 0) + 1
        out = [{
            "id": t.get("id", ""),
            "name": t.get("displayName") or t.get("name") or "Team",
            "description": t.get("description") or "",
            "followed_count": counts.get(t.get("id", ""), 0),
        } for t in teams if t.get("id")]
        out.sort(key=lambda x: x["name"].lower())
        return {"teams": out}
    except HTTPException:
        raise
    except Exception as e:
        logger.exception("[teams] Error listing teams")
        return {"teams": [], "error": str(e)}


@router.get("/teams/{team_id}/channels")
async def list_channels(team_id: str):
    """List channels in a team (cached per team), flagging which are followed."""
    try:
        cached = _channels_cache.get(team_id)
        if cached and (time.time() - cached["time"]) < _CHANNELS_CACHE_TTL:
            channels = cached["data"]
        else:
            # Big teams can have 150+ channels — allow a generous timeout.
            data = await _mcp_call("ListChannels", {"teamId": team_id}, timeout=90)
            channels = _as_list(data, "channels")
            _channels_cache[team_id] = {"data": channels, "time": time.time()}
        followed_ids = {f.get("channel_id") for f in _load_follows()}
        out = [{
            "id": c.get("id", ""),
            "name": c.get("displayName") or "Channel",
            "description": c.get("description") or "",
            "followed": c.get("id") in followed_ids,
        } for c in channels if c.get("id")]
        out.sort(key=lambda x: x["name"].lower())
        return {"channels": out}
    except HTTPException:
        raise
    except Exception as e:
        logger.exception("[teams] Error listing channels")
        return {"channels": [], "error": str(e)}


@router.get("/follows")
async def get_follows():
    """Return the current channel follow list."""
    return {"follows": _load_follows()}


class FollowsRequest(BaseModel):
    follows: list[dict]


@router.post("/follows")
async def set_follows(req: FollowsRequest):
    """Replace the channel follow list (full set from the settings modal)."""
    global _channel_activity_cache_time
    clean = []
    seen = set()
    for f in req.follows:
        tid, cid = f.get("team_id"), f.get("channel_id")
        if not tid or not cid or cid in seen:
            continue
        seen.add(cid)
        clean.append({
            "team_id": tid,
            "team_name": f.get("team_name", ""),
            "channel_id": cid,
            "channel_name": f.get("channel_name", ""),
        })
    _save_follows(clean)
    _channel_activity_cache_time = 0  # force a fresh digest next poll
    return {"ok": True, "count": len(clean)}


@router.get("/channel-activity")
async def channel_activity():
    """Recent channel threads across all followed channels, sorted by LAST activity.

    A channel post's ``lastModifiedDateTime`` bumps whenever the thread gets a new
    reply, and ListChannelMessages already returns recently-active old threads. So
    we sort by that timestamp (no extra calls) — a fresh reply to a months-old
    thread resurfaces to the top instead of staying buried by its original date.
    Only the top few recently-active threads get an extra reply-count lookup for
    the "N new" indicator, keeping the digest fast.
    """
    global _channel_activity_cache, _channel_activity_cache_time
    if _channel_activity_cache is not None and (time.time() - _channel_activity_cache_time) < _CHANNEL_ACTIVITY_TTL:
        return _channel_activity_cache

    follows = _load_follows()
    if not follows:
        result = {"items": [], "count": 0}
        _channel_activity_cache = result
        _channel_activity_cache_time = time.time()
        return result

    items: list[dict] = []
    errors = 0
    fetch_sem = asyncio.Semaphore(_ACTIVITY_FETCH_CONCURRENCY)

    async def _fetch_channel(f: dict) -> list[dict]:
        async with fetch_sem:
            data = await _mcp_call(
                "ListChannelMessages",
                {"teamId": f["team_id"], "channelId": f["channel_id"], "top": _ACTIVITY_ROOTS_PER_CHANNEL},
                timeout=45,
            )
        out = []
        for m in _as_list(data, "messages"):
            fm = _format_message(m)
            if not fm["body"] and not fm["from"] and not fm["attachments"]:
                continue  # skip empty system messages
            last_activity = fm.get("last_modified") or fm["created"]
            out.append({
                "team_id": f["team_id"],
                "team_name": f.get("team_name", ""),
                "channel_id": f["channel_id"],
                "channel_name": f.get("channel_name", ""),
                "msg_id": fm["id"],
                "from": fm["from"],
                "body": fm["body"],
                "created": fm["created"],
                "last_activity": last_activity,
                "has_activity": bool(fm.get("last_modified") and fm["last_modified"] > (fm["created"] or "")),
                "has_mention": fm["has_mention"],
                "attachments": fm["attachments"],
            })
        return out

    results = await asyncio.gather(
        *(_fetch_channel(f) for f in follows[:_MAX_ACTIVITY_CHANNELS]),
        return_exceptions=True,
    )
    for f, res in zip(follows[:_MAX_ACTIVITY_CHANNELS], results):
        if isinstance(res, Exception):
            errors += 1
            logger.warning(f"[teams] channel-activity fetch failed for {f.get('channel_name')}: {res}")
        else:
            items.extend(res)

    # Order by last activity (newest reply / edit) — the core fix, no extra calls.
    # A post's lastModifiedDateTime bumps when its thread gets a reply, so this
    # resurfaces old threads that just received a reply without any reply lookups
    # (the agency proxy serializes calls, so per-thread reply fetches are too slow
    # for a live-polling digest).
    items.sort(key=lambda x: x.get("last_activity") or x["created"] or "", reverse=True)
    items = items[:40]

    result = {"items": items, "count": len(items)}
    if errors:
        result["partial"] = errors
    _channel_activity_cache = result
    _channel_activity_cache_time = time.time()
    return result


# Persistent subject cache {message_id: subject} — subjects don't change, so
# once resolved a post's title is served instantly on reopen. "" means "looked
# up, no subject" so we don't re-search subject-less posts every time.
_channel_subject_cache: dict[str, str] = {}


async def _fetch_channel_post_subject(team_id: str, channel_id: str,
                                      message_id: str, post_body: str = "") -> str:
    """Resolve a channel post's subject (title) via the search API.

    ListChannelMessages doesn't return subject, but the search resource does and
    its ``id`` matches the channel message id. We search on a distinctive phrase
    from the post body, then match the hit whose resource id == message_id.
    Returns "" if there is no subject or the lookup fails. Cached by message_id.
    """
    if message_id in _channel_subject_cache:
        return _channel_subject_cache[message_id]

    plain = _clean_html(_body_text(post_body or ""))
    words = [w for w in re.split(r"\s+", plain) if w]
    if len(words) < 2:
        _channel_subject_cache[message_id] = ""
        return ""
    query = " ".join(words[:10])

    subject = ""
    try:
        result = await _mcp_call("SearchTeamMessagesQueryParameters",
                                 {"queryString": query, "size": 20}, timeout=45)
        data = result
        if isinstance(data, dict) and "rawResponse" in data:
            try:
                data = json.loads(data["rawResponse"])
            except (json.JSONDecodeError, TypeError):
                data = {}

        def _walk(o):
            if isinstance(o, dict):
                res = o.get("resource")
                if isinstance(res, dict) and str(res.get("id") or "") == str(message_id):
                    return (res.get("subject") or "").strip()
                for v in o.values():
                    r = _walk(v)
                    if r is not None:
                        return r
            elif isinstance(o, list):
                for v in o:
                    r = _walk(v)
                    if r is not None:
                        return r
            return None

        found = _walk(data)
        if found is not None:
            subject = found
    except Exception as e:
        logger.warning(f"[teams] subject lookup failed for {message_id}: {e}")
        return ""  # transient — don't cache failures

    _channel_subject_cache[message_id] = subject
    return subject


@router.get("/channel-post")
async def channel_post(team_id: str, channel_id: str, message_id: str, post_body: str = ""):
    """Fetch replies to a specific channel post (for the post detail modal).

    Also resolves the post's *subject* (title). agency's fast ListChannelMessages
    projection omits subject, so we look it up on demand via the search API and
    cache it by message_id (subjects don't change). This is why the tile list
    doesn't show subjects (would need one slow search per item) but the modal does.
    """
    try:
        subject_task = asyncio.create_task(
            _fetch_channel_post_subject(team_id, channel_id, message_id, post_body)
        )
        data = await _mcp_call(
            "ListChannelMessageReplies",
            {"teamId": team_id, "channelId": channel_id, "messageId": message_id, "maxReplies": 50},
            timeout=45,
        )
        raw = data.get("replies") if isinstance(data, dict) else data
        if raw is None and isinstance(data, dict):
            raw = data.get("messages") or []
        replies = [_format_message(r) for r in (raw or [])]
        replies.sort(key=lambda x: x["created"] or "")  # oldest first
        try:
            subject = await subject_task
        except Exception:
            subject = ""
        return {"replies": replies, "subject": subject}
    except HTTPException:
        raise
    except Exception as e:
        logger.exception("[teams] Error fetching channel replies")
        return {"replies": [], "error": str(e)}


class ChannelReplyRequest(BaseModel):
    team_id: str
    channel_id: str
    message_id: str
    content: str


@router.post("/channel-reply")
async def channel_reply(req: ChannelReplyRequest):
    """Post a threaded reply to a channel message (manual for now; autoreply groundwork)."""
    global _channel_activity_cache_time
    if not req.content.strip():
        raise HTTPException(status_code=400, detail="Message is required")
    try:
        await _mcp_call("ReplyToChannelMessage", {
            "teamId": req.team_id,
            "channelId": req.channel_id,
            "messageId": req.message_id,
            "content": req.content,
        }, timeout=45)
        _channel_activity_cache_time = 0  # refresh digest so the new reply surfaces
        return {"ok": True, "message_sent": req.content}
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


# ── Channel autoreply ──────────────────────────────────────
class AutoreplyConfigRequest(BaseModel):
    mode: str | None = None
    rate_limit_per_hour: int | None = None
    persona: str | None = None
    triggers: dict | None = None
    per_channel: dict | None = None
    per_channel_voice: dict | None = None


class ChannelDraftRequest(BaseModel):
    team_id: str
    team_name: str | None = ""
    channel_id: str
    channel_name: str | None = ""
    message_id: str
    post_from: str | None = ""
    post_body: str


class DraftSendRequest(BaseModel):
    content: str | None = None


@router.get("/autoreply/config")
async def autoreply_get_config():
    from agents import channel_autoreply
    return channel_autoreply.load_config()


@router.post("/autoreply/config")
async def autoreply_set_config(req: AutoreplyConfigRequest):
    from agents import channel_autoreply
    return channel_autoreply.save_config(req.model_dump(exclude_none=True))


@router.get("/autoreply/drafts")
async def autoreply_drafts(history: bool = False):
    from agents import channel_autoreply
    return channel_autoreply.get_drafts(include_history=history)


@router.post("/autoreply/drafts/{draft_id}/send")
async def autoreply_send(draft_id: str, req: DraftSendRequest):
    from agents import channel_autoreply
    result = await channel_autoreply.send_draft(draft_id, req.content)
    if not result.get("ok"):
        raise HTTPException(status_code=400, detail=result.get("error", "Failed"))
    _channel_activity_cache_time_reset()
    return result


@router.post("/autoreply/drafts/{draft_id}/dismiss")
async def autoreply_dismiss(draft_id: str):
    from agents import channel_autoreply
    result = channel_autoreply.dismiss_draft(draft_id)
    if not result.get("ok"):
        raise HTTPException(status_code=400, detail=result.get("error", "Failed"))
    return result


@router.post("/channel-draft")
async def channel_draft(req: ChannelDraftRequest):
    """On-demand: generate a suggested reply for a specific post (manual ✨ button)."""
    from agents import channel_autoreply
    replies = []
    try:
        rdata = await _mcp_call("ListChannelMessageReplies", {
            "teamId": req.team_id, "channelId": req.channel_id,
            "messageId": req.message_id, "maxReplies": 10,
        }, timeout=30)
        raw = rdata.get("replies", []) if isinstance(rdata, dict) else []
        replies = [_format_message(r) for r in raw]
    except Exception:
        pass
    cfg = channel_autoreply.load_config()
    text = await channel_autoreply.generate_draft({
        "channel_name": req.channel_name or "", "team_name": req.team_name or "",
        "post_from": req.post_from or "", "post_body": req.post_body,
        "replies": replies, "persona": channel_autoreply.effective_persona(cfg, req.channel_id),
    })
    if not text:
        return {"ok": True, "draft": "", "declined": True}
    return {"ok": True, "draft": text}


def _channel_activity_cache_time_reset():
    global _channel_activity_cache_time
    _channel_activity_cache_time = 0
