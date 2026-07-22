"""Outlook API router — inbox, send, reply, triage via local Outlook COM."""

import logging
from fastapi import APIRouter, HTTPException
from pydantic import BaseModel

logger = logging.getLogger("daily-hub")
from agents.outlook_agent import get_inbox, get_message, send_email, reply_to_email, mark_read, delete_email, move_email, get_folders, respond_to_meeting, process_cancellation, search_inbox
from agents.triage_engine import log_action, get_suggestions, clear_suggestion, get_triage_stats, draft_reply

router = APIRouter(prefix="/api/outlook", tags=["outlook"])


class SendEmailRequest(BaseModel):
    to: str
    subject: str
    body: str


class ReplyRequest(BaseModel):
    body: str


class DraftReplyRequest(BaseModel):
    instruction: str = ""


class MoveRequest(BaseModel):
    folder_path: str


class CreateTaskRequest(BaseModel):
    subject: str
    due_date: str | None = None


@router.get("/inbox")
async def inbox(top: int = 20, skip: int = 0):
    """Get inbox messages from local Outlook."""
    try:
        messages = await get_inbox(top=top, skip=skip)
        return {"messages": messages}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Outlook COM error: {e}")


@router.get("/messages/{message_id:path}")
async def message_detail(message_id: str):
    """Get a single message with full body."""
    try:
        msg = await get_message(message_id=message_id)
        return msg
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@router.post("/send")
async def send(req: SendEmailRequest):
    """Send a new email."""
    try:
        success = await send_email(to=req.to, subject=req.subject, body=req.body)
        if not success:
            raise HTTPException(status_code=500, detail="Failed to send email")
        return {"status": "sent"}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@router.post("/messages/{message_id:path}/reply")
async def reply(message_id: str, req: ReplyRequest):
    """Reply to an email."""
    try:
        # Log action for triage learning
        try:
            msg = await get_message(message_id=message_id)
            log_action("reply", msg)
        except Exception:
            pass
        success = await reply_to_email(message_id=message_id, body=req.body)
        if not success:
            raise HTTPException(status_code=500, detail="Failed to reply")
        clear_suggestion(message_id, accepted=True)
        return {"status": "replied"}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@router.post("/messages/{message_id:path}/draft-reply")
async def draft_reply_endpoint(message_id: str, req: DraftReplyRequest | None = None):
    """Generate an AI-suggested reply draft for a message (does not send)."""
    try:
        msg = await get_message(message_id=message_id)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Could not load message: {e}")
    sender = (msg.get("from", {}) or {}).get("emailAddress", {}) or {}
    sender_str = sender.get("name") or sender.get("address") or ""
    body = (msg.get("body", {}) or {}).get("content", "")
    instruction = (req.instruction if req else "") or ""
    draft = await draft_reply(
        subject=msg.get("subject", ""), sender=sender_str, body=body,
        instruction=instruction,
    )
    if not draft:
        return {"ok": True, "draft": "", "declined": True}
    return {"ok": True, "draft": draft}


@router.post("/messages/{message_id:path}/read")
async def mark_as_read(message_id: str):
    """Mark an email as read."""
    try:
        success = await mark_read(message_id=message_id)
        if not success:
            raise HTTPException(status_code=500, detail="Failed to mark as read")
        return {"status": "marked_read"}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


class MeetingResponseRequest(BaseModel):
    response: str  # "accept", "decline", or "tentative"
    send_response: bool = True  # Whether to send response to organizer


@router.post("/messages/{message_id:path}/meeting-respond")
async def meeting_respond(message_id: str, req: MeetingResponseRequest):
    """Respond to a meeting request (accept/decline/tentative)."""
    if req.response not in ("accept", "decline", "tentative"):
        raise HTTPException(status_code=400, detail="Response must be accept, decline, or tentative")
    try:
        success = await respond_to_meeting(message_id=message_id, response=req.response, send_response=req.send_response)
        if not success:
            raise HTTPException(status_code=500, detail="Failed to respond to meeting")
        return {"status": f"meeting_{req.response}ed"}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@router.post("/messages/{message_id:path}/process-cancellation")
async def cancel_meeting(message_id: str):
    """Process a meeting cancellation — remove from calendar and delete message."""
    try:
        success = await process_cancellation(message_id=message_id)
        if not success:
            raise HTTPException(status_code=500, detail="Failed to process cancellation")
        return {"status": "cancellation_processed"}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@router.delete("/messages/{message_id:path}")
async def delete(message_id: str):
    """Delete an email (moves to Deleted Items)."""
    try:
        # Log action for triage learning
        try:
            msg = await get_message(message_id=message_id)
            log_action("delete", msg)
        except Exception:
            pass
        success = await delete_email(message_id=message_id)
        if not success:
            raise HTTPException(status_code=500, detail="Failed to delete")
        clear_suggestion(message_id, accepted=True)
        return {"status": "deleted"}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@router.post("/messages/{message_id:path}/move")
async def move(message_id: str, req: MoveRequest):
    """Move an email to a folder."""
    try:
        # Log action for triage learning
        try:
            msg = await get_message(message_id=message_id)
            log_action("move", msg, {"folder_path": req.folder_path})
        except Exception:
            pass
        success = await move_email(message_id=message_id, folder_path=req.folder_path)
        if not success:
            raise HTTPException(status_code=500, detail="Failed to move")
        clear_suggestion(message_id, accepted=True)
        return {"status": "moved"}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@router.get("/folders")
async def folders():
    """List available mail folders."""
    try:
        folder_list = await get_folders()
        return {"folders": folder_list}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@router.get("/search")
async def search(q: str = "", top: int = 20):
    """Search inbox by subject, sender, or body text."""
    if not q or len(q.strip()) < 2:
        raise HTTPException(status_code=400, detail="Query must be at least 2 characters")
    try:
        messages = await search_inbox(query=q.strip(), top=top)
        return {"messages": messages, "query": q.strip()}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Search error: {e}")


@router.get("/triage/suggestions")
async def triage_suggestions():
    """Get current AI triage suggestions."""
    return {"suggestions": get_suggestions()}


class DismissRequest(BaseModel):
    reason: str = ""


@router.post("/triage/dismiss/{message_id:path}")
async def dismiss_suggestion(message_id: str, req: DismissRequest | None = None):
    """Dismiss a triage suggestion with optional feedback reason for learning."""
    reason = (req.reason if req else "") or ""
    # Log feedback as a correction so the AI can learn
    if reason:
        sug = get_suggestions().get(message_id, {})
        log_action("dismiss_correction", {
            "id": message_id,
            "subject": sug.get("subject", ""),
            "from": sug.get("from", ""),
        }, {
            "wrong_action": sug.get("action", ""),
            "reason": reason,
        })
    clear_suggestion(message_id)
    return {"status": "dismissed"}


@router.get("/today")
async def get_today_summary(force_prep: bool = False):
    """Get comprehensive 'Today' summary — calendar, action items, follow-ups, prep.

    If the next workday is an Out-of-Office day, prep generation is skipped by
    default (nothing to prep on a day off). The Today tile then offers a
    "Prep anyway" action, which re-requests this endpoint with force_prep=True
    (useful when the OOF is for a customer meeting or conference).
    """
    from datetime import datetime
    from agents.calendar_agent import get_today_calendar, get_next_workday_calendar, detect_conflicts, detect_oof_day, prep_candidates
    from agents.outlook_agent import get_recent_emails_for_action, get_sent_awaiting_reply, get_flagged_emails
    from agents.triage_engine import detect_action_needed, generate_meeting_prep, generate_top_priorities
    from agents.tasks_agent import get_tasks
    
    # Check if weekend
    today = datetime.now()
    if today.weekday() in [5, 6]:  # Saturday or Sunday
        try:
            weekend_tasks = await get_tasks()
        except Exception:
            weekend_tasks = []
        return {
            "is_weekend": True,
            "message": "Weekend — enjoy your time off!",
            "calendar_conflicts": [],
            "todays_meetings": [],
            "tasks": weekend_tasks,
            "emails_needing_action": [],
            "yesterday_followups": {"sent_awaiting_reply": [], "flagged": []},
            "next_workday_prep": [],
            "next_workday_name": "Monday",
            "next_workday_oof": None,
            "top_priorities": []
        }
    
    try:
        import asyncio
        import time as _time

        # --- Phase 1: Fetch all data in parallel (COM calls) ---
        _t0 = _time.perf_counter()
        (
            todays_meetings,
            (next_workday_name, next_workday_date, next_workday_meetings, next_workday_oof_scan),
            recent_emails,
            sent_awaiting_reply,
            flagged_emails,
            tasks
        ) = await asyncio.gather(
            get_today_calendar(),
            get_next_workday_calendar(),
            get_recent_emails_for_action(),
            get_sent_awaiting_reply(),
            get_flagged_emails(),
            get_tasks()
        )
        _t1 = _time.perf_counter()
        logger.info(f"[today] Phase 1 (data fetch): {_t1-_t0:.1f}s — meetings={len(todays_meetings)}, next_workday={len(next_workday_meetings)}, emails={len(recent_emails)}")
        
        # Detect calendar conflicts
        calendar_conflicts = detect_conflicts(todays_meetings)

        # Detect an Out-of-Office block on the next workday. When OOF, skip prep
        # by default — there's nothing to prep on a day off — but still surface
        # the OOF so the tile can offer a "Prep anyway" action (force_prep=True)
        # for cases where the OOF is a customer meeting or conference.
        oof = detect_oof_day(next_workday_oof_scan, next_workday_date)
        real_next_workday_meetings = prep_candidates(next_workday_meetings)
        skip_prep = bool(oof) and not force_prep

        # --- Phase 2: ALL AI calls in parallel ---
        # (priorities only needs raw meeting/email data, not AI-processed results)
        async def _noop():
            return []

        prep_meetings = [] if skip_prep else real_next_workday_meetings[:5]
        prep_related = []
        for meeting in prep_meetings:
            related = [e for e in recent_emails if meeting.get('organizer', '').lower() in str(e.get('from', '')).lower()][:3]
            prep_related.append(related)
        
        # Build priorities input from raw data (no dependency on other AI results)
        priorities_input = {
            "calendar_conflicts": calendar_conflicts,
            "todays_meetings": todays_meetings,
            "emails_needing_action": recent_emails[:10],  # raw emails as proxy
            "yesterday_followups": {
                "sent_awaiting_reply": sent_awaiting_reply,
                "flagged": flagged_emails
            },
            "next_workday_prep": prep_meetings,
            "next_workday_name": next_workday_name
        }
        
        ai_tasks = [detect_action_needed(recent_emails) if recent_emails else _noop()]
        for meeting, related in zip(prep_meetings, prep_related):
            ai_tasks.append(generate_meeting_prep(meeting, related))
        ai_tasks.append(generate_top_priorities(priorities_input))
        
        n_preps = len(prep_meetings)
        logger.info(f"[today] Phase 2 starting: {len(ai_tasks)} AI tasks (1 action-detect + {n_preps} meeting preps + 1 priorities) — ALL parallel")
        ai_results = await asyncio.gather(*ai_tasks)
        _t2 = _time.perf_counter()
        logger.info(f"[today] Phase 2 (ALL AI parallel): {_t2-_t1:.1f}s")
        logger.info(f"[today] TOTAL: {_t2-_t0:.1f}s")
        
        emails_needing_action = ai_results[0]
        prep_notes_list = ai_results[1:-1]
        top_priorities = ai_results[-1]
        
        next_workday_prep = []
        for meeting, prep_notes in zip(prep_meetings, prep_notes_list):
            next_workday_prep.append({**meeting, "prepNotes": prep_notes})
        
        return {
            "is_weekend": False,
            "calendar_conflicts": calendar_conflicts,
            "todays_meetings": todays_meetings,
            "tasks": tasks,
            "emails_needing_action": emails_needing_action,
            "yesterday_followups": {
                "sent_awaiting_reply": sent_awaiting_reply,
                "flagged": flagged_emails
            },
            "next_workday_prep": next_workday_prep,
            "next_workday_name": next_workday_name,
            "next_workday_oof": {
                "is_oof": bool(oof),
                "reason": oof["subject"] if oof else None,
                "has_meetings": len(real_next_workday_meetings) > 0,
                "prep_skipped": skip_prep,
            } if oof else None,
            "top_priorities": top_priorities
        }
        
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error generating today summary: {e}")


@router.get("/appointment/{entry_id:path}")
async def appointment_detail(entry_id: str):
    """Get a single appointment's full detail (description + Teams join link)."""
    from agents.calendar_agent import get_appointment_detail
    try:
        return await get_appointment_detail(entry_id)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error fetching appointment: {e}")


@router.get("/tasks")
async def list_tasks():
    """List open (incomplete) Outlook tasks / Microsoft To Do items."""
    from agents.tasks_agent import get_tasks
    try:
        return {"tasks": await get_tasks()}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error fetching tasks: {e}")


@router.post("/tasks")
async def add_task(req: CreateTaskRequest):
    """Create a new task."""
    from agents.tasks_agent import create_task
    subject = (req.subject or "").strip()
    if not subject:
        raise HTTPException(status_code=400, detail="Task subject is required")
    try:
        task = await create_task(subject=subject, due_date=req.due_date)
        return {"status": "created", "task": task}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error creating task: {e}")


@router.post("/tasks/{entry_id:path}/complete")
async def finish_task(entry_id: str):
    """Mark a task as complete."""
    from agents.tasks_agent import complete_task
    try:
        await complete_task(entry_id)
        return {"status": "completed"}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error completing task: {e}")
