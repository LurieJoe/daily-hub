"""CRM API router — Intune request queue."""

from fastapi import APIRouter, HTTPException
from auth.msal_auth import get_crm_token_silent
from agents.crm_agent import get_intune_requests

router = APIRouter(prefix="/api/crm", tags=["crm"])


def _require_crm_token() -> str | None:
    token = get_crm_token_silent()
    return token


@router.get("/requests")
async def requests(top: int = 50):
    """Get Intune CxE customer requests."""
    token = _require_crm_token()
    if not token:
        return {"requests": [], "error": "Could not get CRM token. Make sure Azure CLI is logged in (run: az login).", "needs_consent": False}
    items = await get_intune_requests(token, top=top)
    return {"requests": items}
