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
from agents import graph_people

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
    """Fuzzy directory search via Microsoft Graph /me/people.

    Returns {signin_required, people:[{name,email,jobTitle,department}]}.
    Unlike /resolve (Outlook exact-match), this does real partial-name search.
    """
    try:
        return await asyncio.to_thread(graph_people.search_people, q)
    except Exception as e:
        logger.info("[people] graph search failed: %s", e)
        return {"signin_required": False, "people": [], "error": str(e)}


@router.get("/search/status")
async def search_status():
    """Whether the Graph people-search token is present (signed in)."""
    try:
        signed_in = await asyncio.to_thread(graph_people.is_signed_in)
    except Exception:
        signed_in = False
    return {"signed_in": signed_in}


@router.post("/search/signin")
async def search_signin():
    """Start device-code sign-in for People.Read.

    Returns {user_code, verification_uri, message}. A background thread completes
    the sign-in; the frontend polls /search/status until signed_in is true.
    """
    try:
        return await asyncio.to_thread(graph_people.start_device_signin)
    except Exception as e:
        logger.info("[people] graph sign-in failed: %s", e)
        raise HTTPException(status_code=400, detail=str(e))
