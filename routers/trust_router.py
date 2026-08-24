"""Trust & data-visibility endpoints.

Surfaces what data Daily Hub stores locally and sends to AI-backed operations,
lists the on-disk state/cache files with sizes and item counts, and exposes
controls to clear local caches. Mirrors the Trust page in the UI.

All state files live at the repo root (they are gitignored). Nothing here
reads or transmits file *contents* to any third party — only names, sizes, and
item counts are reported.
"""
from __future__ import annotations

import json
from pathlib import Path

from fastapi import APIRouter
from pydantic import BaseModel

router = APIRouter(prefix="/api/trust", tags=["trust"])

_ROOT = Path(__file__).resolve().parent.parent


# ── Catalog of local state files ─────────────────────────────────────────────
# clearable: "cache"  -> safe to clear, rebuilt automatically
#            "data"   -> user data/config, clearing loses user-authored content
#            "none"   -> not offered for clearing
_FILES = [
    {"name": "people.json",                    "label": "Contacts",              "clearable": "data",
     "sensitivity": "EUPII", "description": "People you added (names, emails, phone, Teams IM)."},
    {"name": "groups.json",                    "label": "People groups",         "clearable": "data",
     "sensitivity": "EUPII", "description": "Contact groups for group chat / call / email."},
    {"name": "people_resolve_cache.json",      "label": "GAL resolve cache",     "clearable": "cache",
     "sensitivity": "EUPII", "description": "Cached directory lookups (name/alias → email) to avoid repeat prompts."},
    {"name": "meeting_links.json",             "label": "Meeting link cache",    "clearable": "cache",
     "sensitivity": "Low", "description": "Cached Teams join links for calendar meetings."},
    {"name": "triage_log.json",                "label": "Email action log",      "clearable": "cache",
     "sensitivity": "EUPII", "description": "Local log of your delete / move / reply actions (used to learn triage)."},
    {"name": "triage_stats.json",              "label": "Triage stats",          "clearable": "cache",
     "sensitivity": "Low", "description": "Aggregate counters for email triage learning."},
    {"name": "triage_suggestions.json",        "label": "Triage suggestions",    "clearable": "cache",
     "sensitivity": "EUPII", "description": "AI-generated inbox triage suggestions (regenerated on refresh)."},
    {"name": "move_history.json",              "label": "Moved-message history", "clearable": "cache",
     "sensitivity": "EUPII", "description": "History of messages moved between folders."},
    {"name": "channel_follows.json",           "label": "Followed channels",     "clearable": "data",
     "sensitivity": "Low", "description": "Teams channels you chose to follow."},
    {"name": "channel_autoreply.json",         "label": "Autoreply config",      "clearable": "data",
     "sensitivity": "Low", "description": "Per-channel AI autoreply modes and settings."},
    {"name": "channel_autoreply_drafts.json",  "label": "Autoreply drafts",      "clearable": "cache",
     "sensitivity": "Business", "description": "Pending AI-drafted channel replies awaiting your approval."},
]

# ── Data inventory: what each feature area shows / stores / sends to AI ───────
_INVENTORY = [
    {"area": "Outlook", "displays": "Inbox subjects, senders, bodies",
     "stores": "Action log, triage stats/suggestions, moved-message history",
     "sends_to_ai": "Subjects/snippets for triage suggestions & reply drafting",
     "sensitivity": "EUPII"},
    {"area": "Teams", "displays": "1:1 chats and followed channel posts",
     "stores": "Followed channels, autoreply config, pending drafts",
     "sends_to_ai": "Channel message text for reply drafting (when autoreply enabled)",
     "sensitivity": "Business"},
    {"area": "People", "displays": "Contacts & groups you add",
     "stores": "people.json, groups.json, GAL resolve cache",
     "sends_to_ai": "None (directory lookups are local COM/Graph calls)",
     "sensitivity": "EUPII"},
    {"area": "Calendar / Today", "displays": "Next meetings, OOF, join links",
     "stores": "Meeting link cache",
     "sends_to_ai": "None",
     "sensitivity": "Business"},
    {"area": "Recent Files", "displays": "Recently opened local files",
     "stores": "Pins & hidden entries (browser localStorage only)",
     "sends_to_ai": "None",
     "sensitivity": "Business"},
    {"area": "Skills", "displays": "Available Copilot skills",
     "stores": "Added tiles (browser localStorage only)",
     "sends_to_ai": "Prompts you launch, on demand",
     "sensitivity": "Varies"},
]


def _human_size(n: int) -> str:
    if n < 1024:
        return f"{n} B"
    if n < 1024 * 1024:
        return f"{n / 1024:.1f} KB"
    return f"{n / (1024 * 1024):.1f} MB"


def _item_count(path: Path):
    """Best-effort count of records in a JSON state file."""
    try:
        text = path.read_text(encoding="utf-8").strip()
        if not text:
            return 0
        data = json.loads(text)
    except Exception:
        # Non-JSON (e.g. JSONL log) — count non-empty lines instead.
        try:
            return sum(1 for ln in path.read_text(encoding="utf-8").splitlines() if ln.strip())
        except Exception:
            return None
    if isinstance(data, list):
        return len(data)
    if isinstance(data, dict):
        # Prefer the length of the primary list value if there is exactly one.
        list_vals = [v for v in data.values() if isinstance(v, list)]
        if len(list_vals) == 1:
            return len(list_vals[0])
        return len(data)
    return None


def _file_entry(meta: dict) -> dict:
    path = _ROOT / meta["name"]
    exists = path.exists()
    size = path.stat().st_size if exists else 0
    return {
        **meta,
        "exists": exists,
        "size_bytes": size,
        "size_human": _human_size(size) if exists else "—",
        "item_count": _item_count(path) if exists else 0,
    }


@router.get("/inventory")
async def get_inventory():
    """Data inventory + on-disk local file summary for the Trust page."""
    files = [_file_entry(m) for m in _FILES]
    return {
        "inventory": _INVENTORY,
        "files": files,
        "root": str(_ROOT),
    }


class ClearRequest(BaseModel):
    name: str  # a specific file name, or "all_caches"


@router.post("/clear")
async def clear_data(req: ClearRequest):
    """Clear a specific local file, or all cache-type files.

    Only whitelisted files may be cleared. 'all_caches' removes every
    file flagged clearable == "cache" (safe, auto-rebuilt) and leaves
    user data/config intact.
    """
    by_name = {m["name"]: m for m in _FILES}
    cleared, skipped = [], []

    if req.name == "all_caches":
        targets = [m["name"] for m in _FILES if m["clearable"] == "cache"]
    elif req.name in by_name and by_name[req.name]["clearable"] in ("cache", "data"):
        targets = [req.name]
    else:
        return {"ok": False, "error": f"'{req.name}' is not clearable", "cleared": [], "skipped": [req.name]}

    for name in targets:
        path = _ROOT / name
        try:
            if path.exists():
                path.unlink()
            cleared.append(name)
        except Exception as e:  # noqa: BLE001
            skipped.append({"name": name, "error": str(e)})

    files = [_file_entry(m) for m in _FILES]
    return {"ok": True, "cleared": cleared, "skipped": skipped, "files": files}
