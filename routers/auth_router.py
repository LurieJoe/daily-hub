"""Auth router — status only (Azure CLI for CRM, COM for Outlook, device code for Teams)."""

from fastapi import APIRouter
from auth.msal_auth import get_crm_token_silent, get_teams_token_silent, is_az_logged_in, get_az_user

router = APIRouter(prefix="/auth", tags=["auth"])


@router.get("/status")
async def auth_status():
    """Check authentication status.
    
    Outlook: always available via COM (no auth needed).
    CRM: authenticated via Azure CLI.
    Teams: authenticated via device code flow.
    """
    az_logged_in = is_az_logged_in()
    crm_token = get_crm_token_silent() if az_logged_in else None
    teams_token = get_teams_token_silent()
    return {
        "authenticated": True,  # Outlook always works via COM
        "crm_authenticated": crm_token is not None,
        "teams_authenticated": teams_token is not None,
        "az_user": get_az_user() if az_logged_in else None,
    }
