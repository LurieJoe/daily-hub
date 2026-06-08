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

import httpx
from fastapi import APIRouter, HTTPException
from pydantic import BaseModel

logger = logging.getLogger("agent-hub")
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
_AGENCY_MAX_AGE = 20 * 60  # restart agency after 20 minutes to prevent zombie state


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
                       "clientInfo": {"name": "agent-hub", "version": "1.0"}},
        }
        async with httpx.AsyncClient(timeout=15.0) as client:
            resp = await client.post(f"http://localhost:{AGENCY_PORT}/", json=init_payload)
            resp.raise_for_status()
            _mcp_id += 1
            notif = {"jsonrpc": "2.0", "id": _mcp_id, "method": "notifications/initialized", "params": {}}
            await client.post(f"http://localhost:{AGENCY_PORT}/", json=notif)
        _mcp_initialized = True
        logger.info("[teams] MCP handshake complete")


async def _mcp_call(tool_name: str, arguments: dict[str, Any] | None = None, _retry: bool = True) -> Any:
    """Call a tool on the agency MCP proxy and return the text result."""
    return await _mcp_call_inner(tool_name, arguments, _retry)


async def _mcp_call_inner(tool_name: str, arguments: dict[str, Any] | None = None, _retry: bool = True) -> Any:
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
    await _mcp_initialize()

    _mcp_id += 1
    payload = {
        "jsonrpc": "2.0",
        "id": _mcp_id,
        "method": "tools/call",
        "params": {"name": tool_name, "arguments": arguments or {}},
    }
    try:
        async with httpx.AsyncClient(timeout=30.0) as client:
            resp = await client.post(f"http://localhost:{AGENCY_PORT}/", json=payload)
            resp.raise_for_status()
            body = resp.text
    except (httpx.TimeoutException, httpx.ConnectError) as exc:
        # Agency is zombie — kill and retry once
        logger.warning(f"[teams] MCP call timed out ({exc}), restarting agency...")
        _kill_agency()
        if _retry:
            await start_agency_proxy()
            return await _mcp_call_inner(tool_name, arguments, _retry=False)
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
    chat_type = c.get("chatType", "")
    preview = c.get("lastMessagePreview") or {}
    preview_body = preview.get("body", "")
    preview_from = preview.get("from", "")
    preview_time = preview.get("createdDateTime", "")

    if not topic:
        # Try contacts cache first (always has the *other* person's name)
        cid = c.get("id", "")
        if contact_names and cid in contact_names:
            topic = contact_names[cid]
        elif preview_from and not _is_self(preview_from):
            # last_from is not the user, so it's the other person
            topic = preview_from
        else:
            topic = {"oneOnOne": "1:1 Chat", "group": "Group Chat", "meeting": "Meeting Chat"}.get(chat_type, "Chat")
    return {
        "id": c["id"],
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
        "created": m.get("createdDateTime") or m.get("timestamp") or "",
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
    return {"authenticated": _proxy_alive()}


# Cache for ListChats to prevent auto-refresh from hammering agency.exe
_chats_cache: dict | None = None
_chats_cache_time: float = 0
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

        # Use existing contacts cache (instant) — refresh in background
        contact_names = {ct["chat_id"]: ct["name"] for ct in _contacts_cache}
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


@router.get("/chats/{chat_id}/messages")
async def messages(chat_id: str):
    """Get messages from a specific chat (cached for 60s).

    Uses a shorter timeout and does NOT kill agency on timeout — some chats
    (large meeting threads) legitimately take too long and that shouldn't
    nuke the agency process for every other caller.
    """
    try:
        cached = _messages_cache.get(chat_id)
        if cached and (time.time() - cached["time"]) < cached.get("ttl", _MESSAGES_CACHE_TTL):
            return cached["data"]
        data = await _mcp_call_messages(chat_id)
        raw_msgs = data.get("messages", []) if isinstance(data, dict) else []
        error = data.get("error") if isinstance(data, dict) else None
        result = {"messages": [_format_message(m) for m in raw_msgs]}
        if error:
            result["error"] = error
        # Cache errors for only 15s so retries happen sooner
        ttl = 15 if error else _MESSAGES_CACHE_TTL
        _messages_cache[chat_id] = {"data": result, "time": time.time(), "ttl": ttl}
        return result
    except HTTPException:
        raise
    except Exception as e:
        logger.exception("[teams] Error fetching messages")
        return {"messages": [], "error": str(e)}


_MSG_TIMEOUT = 45.0  # Wall-clock timeout for ListChatMessages


import threading

# Track active message-fetch connections so we can force-close on timeout
_active_msg_connections: dict[int, Any] = {}  # mcp_id → http.client.HTTPConnection
_active_msg_lock = threading.Lock()


def _sync_fetch_messages(payload: dict, call_id: int) -> str:
    """Blocking HTTP POST to agency — runs in a thread so the event loop
    can enforce a real wall-clock timeout via asyncio.wait_for.

    Agency uses SSE streaming and keeps connections open.  We stream-read
    line by line and return as soon as we see a "data: {...}" line with
    valid JSON (the actual MCP response).

    The connection is registered in _active_msg_connections so the caller
    can force-close it on timeout, unblocking readline().
    """
    import http.client
    import socket as _socket
    body = json.dumps(payload).encode()
    t0 = time.time()
    conn = http.client.HTTPConnection("localhost", AGENCY_PORT, timeout=120)
    with _active_msg_lock:
        _active_msg_connections[call_id] = conn
    try:
        conn.request("POST", "/", body=body, headers={
            "Content-Type": "application/json",
            "Connection": "close",
        })
        resp = conn.getresponse()
        while True:
            line = resp.readline()
            if not line:
                break
            decoded = line.decode("utf-8", errors="replace").strip()
            if not decoded:
                continue
            check = decoded
            if check.startswith("data: "):
                check = check[6:]
            if check.startswith("{") and '"jsonrpc"' in check:
                try:
                    json.loads(check)
                    logger.info(f"[teams] _sync_fetch: JSON received in {time.time()-t0:.1f}s")
                    return decoded
                except json.JSONDecodeError:
                    pass
        logger.warning(f"[teams] _sync_fetch: no JSON found in {time.time()-t0:.1f}s")
        return ""
    except (_socket.error, OSError, ConnectionError):
        # Expected when socket is force-closed on timeout
        logger.info(f"[teams] _sync_fetch: connection closed (timeout cancel) at {time.time()-t0:.1f}s")
        return ""
    finally:
        with _active_msg_lock:
            _active_msg_connections.pop(call_id, None)
        try:
            conn.close()
        except Exception:
            pass


async def _mcp_call_messages(chat_id: str) -> Any:
    """Fetch chat messages with a hard wall-clock timeout.

    Runs the HTTP call in a thread pool so asyncio.wait_for can truly
    abandon it after _MSG_TIMEOUT seconds — httpx async timeouts don't
    work on Windows with SSE chunked responses.

    On timeout, force-closes the background thread's HTTP connection so
    it exits immediately instead of holding agency hostage for 100+ seconds.
    """
    global _mcp_id
    if not _proxy_alive():
        await start_agency_proxy()
    if not _proxy_alive():
        raise HTTPException(status_code=503, detail="Teams MCP proxy not running")
    await _mcp_initialize()

    _mcp_id += 1
    call_id = _mcp_id
    payload = {
        "jsonrpc": "2.0",
        "id": call_id,
        "method": "tools/call",
        "params": {"name": "ListChatMessages", "arguments": {"chatId": chat_id}},
    }

    loop = asyncio.get_event_loop()
    t0 = time.time()
    try:
        body = await asyncio.wait_for(
            loop.run_in_executor(None, _sync_fetch_messages, payload, call_id),
            timeout=_MSG_TIMEOUT,
        )
    except (asyncio.TimeoutError, Exception) as exc:
        # Force-close the connection to unblock the thread immediately
        with _active_msg_lock:
            conn = _active_msg_connections.pop(call_id, None)
        if conn:
            try:
                conn.close()
            except Exception:
                pass
        elapsed = time.time() - t0
        if isinstance(exc, asyncio.TimeoutError):
            logger.warning(f"[teams] ListChatMessages wall-clock timeout for {chat_id[:30]}… ({elapsed:.1f}s)")
        else:
            logger.warning(f"[teams] ListChatMessages error for {chat_id[:30]}… ({elapsed:.1f}s): {exc}")
        empty = {"messages": [], "error": "Chat took too long to load — try again"}
        _messages_cache[chat_id] = {"data": empty, "time": time.time()}
        return empty
    elapsed = time.time() - t0
    logger.info(f"[teams] ListChatMessages OK for {chat_id[:30]}… in {elapsed:.1f}s, {len(body)} bytes")
    # Agency may return multiple SSE "data: " lines — take last non-empty one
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
        logger.warning(f"[teams] ListChatMessages empty body for {chat_id[:30]}…")
        return {"messages": []}
    result = json.loads(json_line)
    if "error" in result:
        raise HTTPException(status_code=502, detail=result["error"].get("message", str(result["error"])))
    content_parts = result.get("result", {}).get("content", [])
    is_error = result.get("result", {}).get("isError", False)
    text = content_parts[0].get("text", "") if content_parts else ""
    if not text:
        logger.warning(f"[teams] ListChatMessages no text content for {chat_id[:30]}…, keys={list(result.keys())}, content_parts={len(content_parts)}")
        return {"messages": []}
    if is_error or text.startswith("Error:"):
        # Agency-level error (e.g. Graph API timeout) — return graceful error
        short = text[:120].replace("Error: Error executing tool: ", "")
        logger.warning(f"[teams] ListChatMessages error: {short}")
        return {"messages": [], "error": "Messages temporarily unavailable — tap to retry"}
    return json.loads(text)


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

    # Pass 2 removed — ListChatMessages calls take 30-65s each and monopolize
    # agency, blocking user-initiated message loads. Contacts with unknown names
    # are simply omitted; they'll resolve when the user clicks that chat.

    contacts.sort(key=lambda c: c["name"].lower())
    _contacts_cache = contacts
    _contacts_cache_time = time.time()
    logger.info(f"[teams] Built contacts cache: {len(contacts)} contacts from chat previews")
    return contacts


def _get_current_user_hints() -> tuple[str, str]:
    """Get current user's alias and display name from environment."""
    username = os.environ.get("USERNAME", "").lower()
    # Try to get display name from Outlook COM (cached after first call)
    if not hasattr(_get_current_user_hints, "_display_name"):
        try:
            import pythoncom, win32com.client
            pythoncom.CoInitialize()
            ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
            _get_current_user_hints._display_name = getattr(ns.CurrentUser, "Name", "").lower()
        except Exception:
            _get_current_user_hints._display_name = ""
    return username, _get_current_user_hints._display_name


def _is_self(name: str) -> bool:
    """Check if a name is the current user."""
    n = name.lower()
    alias, display = _get_current_user_hints()
    if alias and alias in n:
        return True
    if display and n == display:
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

    # 3. Check if intent is too vague (e.g. "about Agent Hub") — ask user for more detail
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
