"""Tasks Agent — reads/writes Outlook Tasks (which sync with Microsoft To Do) via COM.

On-demand only (no polling) — called from API endpoints. Reuses the shared
Outlook COM lock so it never collides with the Outlook/calendar agents.
"""

import asyncio
import logging

from agents.outlook_agent import _outlook_com_lock, _get_outlook, _com_date_to_iso

logger = logging.getLogger("daily-hub")

_OL_FOLDER_TASKS = 13  # olFolderTasks
_OL_TASK_ITEM = 3      # olTaskItem


def _due_date_iso(com_date) -> str:
    """Convert a task due/start date to ISO, treating Outlook's 'none' sentinel as empty.

    Outlook represents an unset DueDate/StartDate as 1/1/4501.
    """
    try:
        if com_date is None or com_date.year >= 4501:
            return ""
    except Exception:
        return ""
    return _com_date_to_iso(com_date)


def _get_tasks_sync() -> list[dict]:
    """Fetch incomplete tasks, sorted by due date (undated last)."""
    with _outlook_com_lock:
        try:
            ns = _get_outlook()
            folder = ns.GetDefaultFolder(_OL_FOLDER_TASKS)
            items = folder.Items
            items.IncludeRecurrences = False
            try:
                # Only incomplete tasks.
                items = items.Restrict("[Complete] = False")
            except Exception:
                pass

            results = []
            for task in items:
                try:
                    if getattr(task, "Complete", False):
                        continue
                    due_iso = _due_date_iso(getattr(task, "DueDate", None))
                    results.append({
                        "id": task.EntryID,
                        "subject": task.Subject or "(No subject)",
                        "dueDate": due_iso,
                        "importance": getattr(task, "Importance", 1),  # 0=Low,1=Normal,2=High
                        "status": getattr(task, "Status", 0),
                    })
                except Exception as e:
                    logger.warning(f"[tasks] Error reading task: {e}")
                    continue

            # Sort: dated tasks first by date, then undated, then by subject.
            results.sort(key=lambda t: (t["dueDate"] == "", t["dueDate"], t["subject"].lower()))
            return results
        except Exception as e:
            logger.error(f"[tasks] Error fetching tasks: {e}")
            return []


async def get_tasks() -> list[dict]:
    """Get the signed-in user's open (incomplete) tasks."""
    return await asyncio.to_thread(_get_tasks_sync)


def _complete_task_sync(entry_id: str) -> bool:
    with _outlook_com_lock:
        ns = _get_outlook()
        task = ns.GetItemFromID(entry_id)
        try:
            task.MarkComplete()
        except Exception:
            task.Complete = True
        task.Save()
        return True


async def complete_task(entry_id: str) -> bool:
    """Mark a task as complete."""
    return await asyncio.to_thread(_complete_task_sync, entry_id)


def _create_task_sync(subject: str, due_date: str | None) -> dict:
    import pythoncom
    import win32com.client
    from datetime import datetime

    with _outlook_com_lock:
        pythoncom.CoInitialize()
        app = win32com.client.Dispatch("Outlook.Application")
        task = app.CreateItem(_OL_TASK_ITEM)
        task.Subject = subject
        if due_date:
            try:
                task.DueDate = datetime.fromisoformat(due_date)
            except Exception:
                logger.warning(f"[tasks] Could not parse due date: {due_date}")
        task.Save()
        return {
            "id": task.EntryID,
            "subject": task.Subject,
            "dueDate": _due_date_iso(getattr(task, "DueDate", None)),
            "importance": getattr(task, "Importance", 1),
            "status": getattr(task, "Status", 0),
        }


async def create_task(subject: str, due_date: str | None = None) -> dict:
    """Create a new task. due_date is an optional ISO date string."""
    return await asyncio.to_thread(_create_task_sync, subject, due_date)
