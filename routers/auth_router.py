"""Auth router — status only (COM for Outlook, device code for Teams)."""

from fastapi import APIRouter
from auth.msal_auth import get_teams_token_silent

router = APIRouter(prefix="/auth", tags=["auth"])


@router.get("/status")
async def auth_status():
    """Check authentication status.

    Outlook: always available via COM (no auth needed).
    Teams: authenticated via device code flow.
    """
    teams_token = get_teams_token_silent()
    return {
        "authenticated": True,  # Outlook always works via COM
        "teams_authenticated": teams_token is not None,
    }
