"""CRM Agent — polls Dynamics 365 for new Intune CxE requests."""

import httpx
import logging
from config import settings
from agents.base import BaseAgent

logger = logging.getLogger("agent-hub")


class CRMAgent(BaseAgent):
    name = "crm"
    poll_interval = settings.CRM_POLL_INTERVAL

    async def poll(self, token: str) -> list[dict]:
        """Fetch recent Intune CxE requests from CRM.
        
        Note: token param is the Graph token — we acquire a CRM token separately.
        """
        from auth.msal_auth import get_crm_token_silent
        crm_token = get_crm_token_silent()
        if not crm_token:
            logger.warning("[crm] No CRM token available — user may need to re-sign-in")
            return []
        return await get_intune_requests(crm_token)


async def get_intune_requests(token: str, top: int = 50) -> list[dict]:
    """Query Dynamics 365 CRM for submitted Intune CxE requests.
    
    Matches the saved view: [Intune] Submitted Customer Requests - C+AI Security
    Filters: active, status=Submitted, product=Microsoft Intune
    """
    INTUNE_PRODUCT_ID = "83dcad25-478e-e511-80e5-3863bb2e2550"
    url = f"{settings.CRM_BASE_URL}/api/data/v9.2/{settings.CRM_ENTITY}"
    odata_filter = (
        f"statecode ne 1"
        f" and m365_statusforworkflow eq 500350001"
        f" and _m365_product_value eq {INTUNE_PRODUCT_ID}"
    )
    async with httpx.AsyncClient(timeout=30.0) as client:
        try:
            resp = await client.get(
                url,
                headers={
                    "Authorization": f"Bearer {token}",
                    "Accept": "application/json",
                    "OData-MaxVersion": "4.0",
                    "OData-Version": "4.0",
                    "Prefer": "odata.include-annotations=*",
                },
                params={
                    "$top": str(top),
                    "$orderby": "modifiedon desc,createdon desc",
                    "$filter": odata_filter,
                },
            )
            resp.raise_for_status()
            records = resp.json().get("value", [])
            if records:
                logger.info(f"[crm] Fetched {len(records)} records. Sample keys: {list(records[0].keys())[:15]}")
            return [_normalize_record(r) for r in records]
        except httpx.HTTPStatusError as e:
            logger.error(f"[crm] HTTP {e.response.status_code}: {e.response.text[:300]}")
            return []
        except Exception as e:
            logger.error(f"[crm] Error: {e}")
            return []


def _normalize_record(r: dict) -> dict:
    """Normalize a CRM record using actual m365_cpcxesecurity field names."""
    record_id = r.get("m365_cpcxesecurityid", "")
    title = r.get("m365_name") or "(no title)"
    customer = r.get("m365_customername") or ""
    product = (
        r.get("_m365_product_value@OData.Community.Display.V1.FormattedValue")
        or ""
    )
    status = (
        r.get("m365_statusforworkflow@OData.Community.Display.V1.FormattedValue")
        or r.get("statuscode@OData.Community.Display.V1.FormattedValue")
        or ""
    )
    region = (
        r.get("_m365_region_value@OData.Community.Display.V1.FormattedValue")
        or ""
    )
    requestor = (
        r.get("_m365_requstor_value@OData.Community.Display.V1.FormattedValue")
        or ""
    )
    request_type = (
        r.get("m365_requesttype@OData.Community.Display.V1.FormattedValue")
        or ""
    )
    created = r.get("createdon", "")
    objective = (
        r.get("m365_objectiveoftherequest")
        or r.get("m365_objectiveoftherequestpresales")
        or r.get("m365_goals_objectives_of_the_escalation")
        or ""
    )
    record_url = r.get("m365_recordurl") or ""

    return {
        "id": record_id,
        "title": title[:150],
        "customer": customer,
        "product": product,
        "created": created,
        "status": status,
        "region": region,
        "requestor": requestor,
        "request_type": request_type,
        "description": str(objective),
        "url": record_url,
    }
