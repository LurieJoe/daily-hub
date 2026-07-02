"""Auth router — status only (COM for Outlook, device code for Teams)."""

import asyncio

from fastapi import APIRouter
from auth.msal_auth import get_teams_token_silent
from agents.outlook_agent import get_user_identity

router = APIRouter(prefix="/auth", tags=["auth"])


@router.get("/status")
async def auth_status():
    """Check authentication status.

    Outlook: always available via COM (no auth needed).
    Teams: authenticated via device code flow.

    Both lookups are blocking (MSAL silent refresh can take ~10s+ on a cold
    cache; the Outlook identity uses COM), so they run in worker threads and
    concurrently. Running them inline on the event loop stalled every other
    request, which delayed both the sign-in indicator and all tile data.
    """
    teams_token, identity = await asyncio.gather(
        asyncio.to_thread(get_teams_token_silent),
        asyncio.to_thread(get_user_identity),
    )
    return {
        "authenticated": True,  # Outlook always works via COM
        "teams_authenticated": teams_token is not None,
        "user_name": identity.get("name"),
        "identity_source": identity.get("source"),
        "profile_mismatch": identity.get("mismatch"),
        "windows_name": identity.get("windows_name"),
    }
