"""People router — CRUD + GAL resolution for the People tab's contact list.

Contacts back a "speed dial" of people you reach often. The frontend renders
Teams call / Teams chat / Outlook email actions from each contact's SMTP address
(via deep links), so this router only needs to store contacts and offer a
best-effort GAL lookup for adding internal people by name/alias.
"""

import asyncio
import logging

from fastapi import APIRouter, HTTPException
from pydantic import BaseModel

from agents import people_agent

router = APIRouter(prefix="/api/people", tags=["people"])
logger = logging.getLogger("daily-hub")


class AddContactRequest(BaseModel):
    name: str = ""
    email: str = ""
    external: bool = False
    phone: str = ""
    im: str = ""


class ResolveRequest(BaseModel):
    query: str


class ReorderRequest(BaseModel):
    ids: list[str]


class GroupRequest(BaseModel):
    name: str = ""
    member_ids: list[str] | None = None


class GroupMemberRequest(BaseModel):
    contact_id: str


@router.get("")
async def get_people():
    return {"contacts": people_agent.list_contacts()}


@router.post("")
async def add_person(req: AddContactRequest):
    try:
        contact = await asyncio.to_thread(
            people_agent.add_contact, req.name, req.email, req.external, req.phone, req.im
        )
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        logger.exception("[people] add failed")
        raise HTTPException(status_code=500, detail=str(e))
    return {"status": "ok", "contact": contact}


@router.put("/{contact_id}")
async def update_person(contact_id: str, req: AddContactRequest):
    try:
        contact = await asyncio.to_thread(
            people_agent.update_contact, contact_id, req.name, req.email,
            req.external, req.phone, req.im,
        )
    except KeyError:
        raise HTTPException(status_code=404, detail="Contact not found")
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        logger.exception("[people] update failed")
        raise HTTPException(status_code=500, detail=str(e))
    return {"status": "ok", "contact": contact}


@router.post("/reorder")
async def reorder_people(req: ReorderRequest):
    contacts = await asyncio.to_thread(people_agent.reorder, req.ids)
    return {"status": "ok", "contacts": contacts}


@router.delete("/{contact_id}")
async def delete_person(contact_id: str):
    ok = await asyncio.to_thread(people_agent.delete_contact, contact_id)
    if not ok:
        raise HTTPException(status_code=404, detail="Contact not found")
    return {"status": "ok"}


@router.post("/resolve")
async def resolve_person(req: ResolveRequest):
    """Best-effort GAL lookup so internal people can be added by name/alias."""
    try:
        result = await asyncio.to_thread(people_agent.resolve_gal, req.query)
    except Exception as e:
        logger.info("[people] resolve failed: %s", e)
        return {"found": False, "name": req.query, "email": "", "ambiguous": False}
    return result


@router.get("/search")
async def search_people(q: str = ""):
    """No-consent local people search.

    Fuzzy-discovers candidates from the user's recent Teams chat partners and
    Outlook Contacts folder, then resolves each to an SMTP via Outlook. Real
    directory (GAL) search would require Graph + IT-admin consent in this tenant.
    Returns {signin_required:false, people:[{name,email,jobTitle,department}]}.
    """
    q = (q or "").strip()
    if len(q) < 2:
        return {"signin_required": False, "people": []}

    teams_names: list[str] = []
    try:
        from routers import teams_router
        contacts = await teams_router._build_contacts()
        teams_names = [c.get("name", "") for c in contacts if c.get("name")]
    except Exception as e:
        logger.info("[people] teams contacts unavailable for search: %s", e)

    try:
        people = await asyncio.to_thread(people_agent.search_local, q, teams_names)
    except Exception as e:
        logger.info("[people] local search failed: %s", e)
        return {"signin_required": False, "people": [], "error": str(e)}
    return {"signin_required": False, "people": people}


@router.get("/search/status")
async def search_status():
    """Local search needs no sign-in; always reports ready."""
    return {"signed_in": True}


# ── Groups: manual collections for group chat / call / email ──────────────

@router.get("/groups")
async def get_groups():
    return {"groups": people_agent.list_groups()}


@router.post("/groups")
async def create_group(req: GroupRequest):
    group = await asyncio.to_thread(people_agent.add_group, req.name, req.member_ids)
    return {"status": "ok", "group": group}


@router.put("/groups/{group_id}")
async def edit_group(group_id: str, req: GroupRequest):
    try:
        group = await asyncio.to_thread(
            people_agent.update_group, group_id, req.name, req.member_ids
        )
    except KeyError:
        raise HTTPException(status_code=404, detail="Group not found")
    return {"status": "ok", "group": group}


@router.delete("/groups/{group_id}")
async def remove_group(group_id: str):
    ok = await asyncio.to_thread(people_agent.delete_group, group_id)
    if not ok:
        raise HTTPException(status_code=404, detail="Group not found")
    return {"status": "ok"}


@router.post("/groups/{group_id}/members")
async def add_group_member(group_id: str, req: GroupMemberRequest):
    try:
        group = await asyncio.to_thread(
            people_agent.add_group_member, group_id, req.contact_id
        )
    except KeyError:
        raise HTTPException(status_code=404, detail="Group not found")
    return {"status": "ok", "group": group}


@router.delete("/groups/{group_id}/members/{contact_id}")
async def remove_group_member(group_id: str, contact_id: str):
    try:
        group = await asyncio.to_thread(
            people_agent.remove_group_member, group_id, contact_id
        )
    except KeyError:
        raise HTTPException(status_code=404, detail="Group not found")
    return {"status": "ok", "group": group}
