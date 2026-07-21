"""Microsoft Graph people search for the People tab.

Outlook COM's Recipient.Resolve() is only an exact-match name resolver, not a
directory search — partial names ("Aaron", "Hamilton") fail. This module adds a
real fuzzy search backed by Graph's /me/people?$search endpoint (delegated
People.Read scope, no admin consent required).

Daily Hub has no Azure app registration of its own (TEAMS_CLIENT_ID is unset and
the Teams tile runs entirely through agency.exe). So we authenticate with the
Microsoft-provided first-party public client "Microsoft Graph Command Line
Tools" (the same app `Connect-MgGraph -Scopes People.Read` uses) via the
device-code flow — no redirect URI or app registration required. The token is
persisted to graph_token_cache.bin (gitignored) so the one-time sign-in survives
server restarts. Override the client id with GRAPH_CLIENT_ID in .env if desired.
"""
from __future__ import annotations

import logging
import os
import threading
import webbrowser

import httpx
import msal

logger = logging.getLogger(__name__)

GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"
SCOPES = ["People.Read"]
AUTHORITY = "https://login.microsoftonline.com/organizations"
# Microsoft Graph Command Line Tools — a first-party public client present in
# every tenant; supports device-code flow with dynamic delegated consent.
DEFAULT_CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"

_CACHE_FILE = os.path.join(os.path.dirname(os.path.dirname(__file__)), "graph_token_cache.bin")
_lock = threading.Lock()

# Device-flow state shared between start + background poller.
_flow_lock = threading.Lock()
_pending_flow: dict | None = None
_flow_thread: threading.Thread | None = None
_flow_error: str | None = None


def _client_id() -> str:
    return os.getenv("GRAPH_CLIENT_ID") or DEFAULT_CLIENT_ID


def _load_cache() -> "msal.SerializableTokenCache":
    cache = msal.SerializableTokenCache()
    try:
        if os.path.exists(_CACHE_FILE):
            with open(_CACHE_FILE, "r", encoding="utf-8") as f:
                cache.deserialize(f.read())
    except Exception as e:  # noqa: BLE001
        logger.warning(f"[graph_people] failed to load token cache: {e}")
    return cache


def _save_cache(cache: "msal.SerializableTokenCache") -> None:
    try:
        if cache.has_state_changed:
            with open(_CACHE_FILE, "w", encoding="utf-8") as f:
                f.write(cache.serialize())
    except Exception as e:  # noqa: BLE001
        logger.warning(f"[graph_people] failed to save token cache: {e}")


def _app(cache: "msal.SerializableTokenCache") -> "msal.PublicClientApplication":
    return msal.PublicClientApplication(client_id=_client_id(), authority=AUTHORITY, token_cache=cache)


def _token_silent() -> str | None:
    """Return a cached/refreshed access token, or None if sign-in is required."""
    with _lock:
        cache = _load_cache()
        app = _app(cache)
        accounts = app.get_accounts()
        if not accounts:
            return None
        result = app.acquire_token_silent(SCOPES, account=accounts[0])
        _save_cache(cache)
    if result and "access_token" in result:
        return result["access_token"]
    return None


def is_signed_in() -> bool:
    return _token_silent() is not None


def _poll_device_flow(app: "msal.PublicClientApplication", cache: "msal.SerializableTokenCache", flow: dict) -> None:
    """Background thread: block until the user completes the device-code sign-in."""
    global _pending_flow, _flow_error
    try:
        result = app.acquire_token_by_device_flow(flow)  # blocks until done/expired
        _save_cache(cache)
        if "access_token" not in result:
            _flow_error = result.get("error_description", "device sign-in failed")
            logger.warning(f"[graph_people] device flow failed: {_flow_error}")
        else:
            logger.info("[graph_people] device sign-in complete")
    except Exception as e:  # noqa: BLE001
        _flow_error = str(e)
        logger.warning(f"[graph_people] device flow error: {e}")
    finally:
        with _flow_lock:
            _pending_flow = None


def start_device_signin() -> dict:
    """Begin device-code sign-in. Returns the code + URL for the user to enter.

    A background thread polls for completion; the frontend should poll
    is_signed_in() (via /search/status) until it reports True.
    """
    global _pending_flow, _flow_thread, _flow_error
    with _flow_lock:
        if _pending_flow is not None:
            return {
                "user_code": _pending_flow.get("user_code", ""),
                "verification_uri": _pending_flow.get("verification_uri", ""),
                "message": _pending_flow.get("message", ""),
                "already_pending": True,
            }
        _flow_error = None
        cache = _load_cache()
        app = _app(cache)
        flow = app.initiate_device_flow(scopes=SCOPES)
        if "user_code" not in flow:
            raise RuntimeError(f"Failed to start device sign-in: {flow.get('error_description', flow)}")
        _pending_flow = flow
        _flow_thread = threading.Thread(target=_poll_device_flow, args=(app, cache, flow), daemon=True)
        _flow_thread.start()

    verification_uri = flow.get("verification_uri") or flow.get("verification_url") or ""
    try:
        if verification_uri:
            webbrowser.open(verification_uri)
    except Exception:  # noqa: BLE001
        pass
    return {
        "user_code": flow.get("user_code", ""),
        "verification_uri": verification_uri,
        "message": flow.get("message", ""),
        "already_pending": False,
    }


def signin_error() -> str | None:
    return _flow_error


def _pick_email(person: dict) -> str:
    """Best email for a /me/people result."""
    scored = person.get("scoredEmailAddresses") or []
    if scored:
        best = max(scored, key=lambda s: s.get("relevanceScore", 0) or 0)
        addr = best.get("address")
        if addr:
            return addr
    return person.get("userPrincipalName") or ""


def search_people(query: str, top: int = 15) -> dict:
    """Fuzzy directory search via Graph /me/people.

    Returns {"signin_required": bool, "people": [{name,email,jobTitle,department}]}.
    """
    query = (query or "").strip()
    if not query:
        return {"signin_required": False, "people": []}

    token = _token_silent()
    if not token:
        return {"signin_required": True, "people": []}

    params = {
        "$search": f'"{query}"',
        "$top": str(top),
        "$select": "displayName,scoredEmailAddresses,userPrincipalName,jobTitle,department,personType",
    }
    headers = {"Authorization": f"Bearer {token}"}
    try:
        resp = httpx.get(
            f"{GRAPH_BASE_URL}/me/people",
            params=params,
            headers=headers,
            timeout=15.0,
        )
    except Exception as e:  # noqa: BLE001
        logger.warning(f"[graph_people] search request failed: {e}")
        return {"signin_required": False, "people": [], "error": str(e)}

    if resp.status_code == 401:
        return {"signin_required": True, "people": []}
    if resp.status_code >= 400:
        logger.warning(f"[graph_people] Graph {resp.status_code}: {resp.text[:200]}")
        return {"signin_required": False, "people": [], "error": f"Graph {resp.status_code}"}

    people = []
    for p in resp.json().get("value", []):
        person_type = (p.get("personType") or {}).get("subclass", "")
        if person_type == "Room":
            continue
        email = _pick_email(p)
        if not email:
            continue
        people.append(
            {
                "name": p.get("displayName") or email,
                "email": email,
                "jobTitle": p.get("jobTitle") or "",
                "department": p.get("department") or "",
            }
        )
    return {"signin_required": False, "people": people}
