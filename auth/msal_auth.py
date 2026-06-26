"""Authentication — no app registration needed.

Outlook uses COM automation (no token).
Teams uses device code flow with the pre-registered Graph PowerShell SDK app.
"""

import json
import logging
import os
import time

import msal

logger = logging.getLogger("daily-hub")

# Pre-registered Microsoft app IDs — no app registration needed.
# Ordered by likelihood of passing Conditional Access policies.
_TEAMS_APP_CANDIDATES = [
    ("Microsoft Teams", "1fec8e78-bce4-4aaf-ab1b-5451cc387264"),
    ("Microsoft Office", "d3590ed6-52b3-4102-aeff-aad2292ab01c"),
    ("Visual Studio", "872cd9fa-d31f-45e0-9eab-6e460a02d1f1"),
    ("Azure PowerShell", "1950a258-227b-4e31-a9cf-717495945fc2"),
    ("Graph PowerShell SDK", "14d82eec-204b-4c2f-b7e8-296a70dab67e"),
]
_AUTHORITY = "https://login.microsoftonline.com/72f988bf-86f1-41af-91ab-2d7cd011db47"
_TEAMS_SCOPES = ["Chat.Read", "Chat.ReadWrite", "User.Read"]
_TEAMS_CACHE_FILE = os.path.join(os.path.dirname(__file__), "..", ".teams_token_cache.json")
_TEAMS_APP_FILE = os.path.join(os.path.dirname(__file__), "..", ".teams_app_id.json")

# Pending device code flow (in-memory, one at a time)
_pending_device_flow: dict | None = None

# Short-lived cache for the silent Teams token result (token or None) so the
# frequently-polled /auth/status endpoint doesn't refresh over the network each call.
_TEAMS_TOKEN_TTL = 300  # seconds
_teams_token_cache: str | None = None
_teams_token_cache_ts: float = 0.0
_pending_app_name: str | None = None
_candidate_index: int = 0


def _get_teams_client_id() -> tuple[str, str]:
    """Get the last successfully used app ID, or the first candidate."""
    if os.path.exists(_TEAMS_APP_FILE):
        try:
            data = json.loads(open(_TEAMS_APP_FILE).read())
            return data["name"], data["client_id"]
        except Exception:
            pass
    return _TEAMS_APP_CANDIDATES[0]


def _save_teams_client_id(name: str, client_id: str):
    with open(_TEAMS_APP_FILE, "w") as f:
        json.dump({"name": name, "client_id": client_id}, f)


def _load_teams_cache() -> msal.SerializableTokenCache:
    cache = msal.SerializableTokenCache()
    if os.path.exists(_TEAMS_CACHE_FILE):
        with open(_TEAMS_CACHE_FILE, "r") as f:
            cache.deserialize(f.read())
    return cache


def _save_teams_cache(cache: msal.SerializableTokenCache) -> None:
    if cache.has_state_changed:
        with open(_TEAMS_CACHE_FILE, "w") as f:
            f.write(cache.serialize())


def _teams_app(cache: msal.SerializableTokenCache | None = None, client_id: str | None = None) -> msal.PublicClientApplication:
    if not client_id:
        _, client_id = _get_teams_client_id()
    return msal.PublicClientApplication(
        client_id=client_id,
        authority=_AUTHORITY,
        token_cache=cache,
    )


def get_teams_token_silent() -> str | None:
    """Try to get a Teams/Graph token from the MSAL cache (refresh if needed).

    Result is cached in-memory for a short TTL so /auth/status (polled on every
    page load) doesn't pay an MSAL silent-refresh network round-trip each call,
    which could take ~10s+ and stall the sign-in indicator.
    """
    global _teams_token_cache, _teams_token_cache_ts
    now = time.monotonic()
    if _teams_token_cache_ts and (now - _teams_token_cache_ts) < _TEAMS_TOKEN_TTL:
        return _teams_token_cache
    try:
        cache = _load_teams_cache()
        app = _teams_app(cache)
        accounts = app.get_accounts()
        if not accounts:
            _teams_token_cache, _teams_token_cache_ts = None, now
            return None
        result = app.acquire_token_silent(_TEAMS_SCOPES, account=accounts[0])
        _save_teams_cache(cache)
        if result and "access_token" in result:
            _teams_token_cache, _teams_token_cache_ts = result["access_token"], now
            return _teams_token_cache
    except Exception as e:
        logger.debug(f"Teams silent token failed: {e}")
    _teams_token_cache, _teams_token_cache_ts = None, now
    return None


def start_teams_device_flow() -> dict | None:
    """Start a device code flow for Teams, trying candidate app IDs.
    
    Returns {user_code, verification_uri, message, app_name} or None.
    """
    global _pending_device_flow, _pending_app_name, _candidate_index
    _candidate_index = 0
    return _start_next_candidate()


def _start_next_candidate() -> dict | None:
    """Try the next candidate app ID for device code flow."""
    global _pending_device_flow, _pending_app_name, _candidate_index
    
    if _candidate_index >= len(_TEAMS_APP_CANDIDATES):
        logger.error("All Teams app ID candidates exhausted")
        return None
    
    name, client_id = _TEAMS_APP_CANDIDATES[_candidate_index]
    logger.info(f"Trying Teams auth with {name} ({client_id})")
    
    cache = _load_teams_cache()
    app = _teams_app(cache, client_id=client_id)
    flow = app.initiate_device_flow(scopes=_TEAMS_SCOPES)
    if "user_code" not in flow:
        logger.error(f"Device flow failed for {name}: {flow.get('error_description', 'unknown')}")
        _candidate_index += 1
        return _start_next_candidate()
    
    _pending_device_flow = flow
    _pending_app_name = name
    return {
        "user_code": flow["user_code"],
        "verification_uri": flow["verification_uri"],
        "message": flow.get("message", ""),
        "app_name": name,
        "app_index": _candidate_index,
        "total_candidates": len(_TEAMS_APP_CANDIDATES),
    }


def complete_teams_device_flow() -> str | None:
    """Block until the user completes the device code flow. Returns access token or None."""
    global _pending_device_flow, _pending_app_name, _candidate_index
    if not _pending_device_flow:
        return None
    
    name = _pending_app_name or "unknown"
    _, client_id = _TEAMS_APP_CANDIDATES[_candidate_index]
    cache = _load_teams_cache()
    app = _teams_app(cache, client_id=client_id)
    result = app.acquire_token_by_device_flow(_pending_device_flow)
    _pending_device_flow = None
    
    if "access_token" in result:
        _save_teams_cache(cache)
        _save_teams_client_id(name, client_id)
        # Refresh the silent-token cache so /auth/status reflects sign-in at once.
        global _teams_token_cache, _teams_token_cache_ts
        _teams_token_cache, _teams_token_cache_ts = result["access_token"], time.monotonic()
        logger.info(f"Teams authentication successful via {name}")
        return result["access_token"]
    
    error = result.get("error_description", result.get("error", "Unknown"))
    logger.warning(f"Teams auth failed with {name}: {error}")
    
    # If Conditional Access blocked it, signal to try the next candidate
    error_code = result.get("error_codes", [])
    if 53003 in error_code or "AADSTS53003" in str(error):
        logger.info(f"Conditional Access blocked {name}, caller should try next candidate...")
        return "CA_BLOCKED"  # Signal to try next (caller increments index)
    
    return None


def try_next_teams_candidate() -> dict | None:
    """Try the next candidate app ID after a CA block."""
    global _candidate_index
    _candidate_index += 1
    return _start_next_candidate()


def teams_logout() -> None:
    """Clear Teams token cache."""
    if os.path.exists(_TEAMS_CACHE_FILE):
        os.remove(_TEAMS_CACHE_FILE)
