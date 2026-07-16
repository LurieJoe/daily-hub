"""Channel Autoreply Engine — drafts (and optionally sends) replies to posts in
followed Teams channels, using Copilot CLI to write the reply text.

Trust ladder (per channel, with a global default):
  off       — do nothing
  dry-run   — draft a reply and LOG it; never send, no approval needed
  approval  — draft a reply and queue it for the user to review/send
  auto      — draft a reply and send it immediately (rate-limited)

Design notes:
- Copilot CLI drafting reuses the exact headless invocation the triage engine
  uses (COPILOT_EXE + disable-all-local-MCP flags), so it never flashes a
  browser or hits a package registry.
- The model is instructed to return `NO_REPLY` when it can't answer accurately;
  those posts are skipped (no draft), which keeps quality high.
- Channels are *seeded* on first scan (existing posts marked processed but not
  drafted) so enabling autoreply never fires on a backlog of old messages.
- All state is JSON on disk (gitignored) so it survives restarts.
"""

import asyncio
import json
import logging
import uuid
from datetime import datetime, timezone, timedelta
from pathlib import Path

from agents.triage_engine import (
    COPILOT_EXE,
    _NO_BROWSER_MCP,
    _ai_executor,
    _cleanup_ephemeral_sessions,
    SESSION_STATE_DIR,
)

logger = logging.getLogger("daily-hub")

_ROOT = Path(__file__).parent.parent
_CONFIG_FILE = _ROOT / "channel_autoreply.json"
_STORE_FILE = _ROOT / "channel_autoreply_drafts.json"

_VALID_MODES = ("off", "dry-run", "approval", "auto")
_VALID_PERSONAS = ("as_me", "assistant")
_SCAN_INTERVAL = 120          # seconds between channel scans
_RECENCY_HOURS = 12           # only draft for posts newer than this
_MAX_DRAFTS_PER_PASS = 5      # cap new drafts created per scan pass
_MAX_STORE_DRAFTS = 200       # rolling window of kept drafts
_MAX_PROCESSED = 800          # rolling window of processed post ids

_loop_task: asyncio.Task | None = None


# ── Config ─────────────────────────────────────────────────
def _default_config() -> dict:
    return {
        "mode": "off",                    # global default mode
        "triggers": {
            "mentioned_only": False,      # only when the post appears to @mention me
            "questions_only": False,      # only when the post looks like a question
            "keywords": [],               # only when body contains one of these (empty = any)
        },
        "rate_limit_per_hour": 6,
        "persona": "as_me",               # as_me | assistant (adds a signature line)
        "per_channel": {},                # channel_id -> mode override
        "per_channel_voice": {},          # channel_id -> persona override (as_me | assistant)
    }


def load_config() -> dict:
    cfg = _default_config()
    try:
        data = json.loads(_CONFIG_FILE.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            cfg.update({k: data.get(k, cfg[k]) for k in cfg})
            # normalise nested triggers
            t = data.get("triggers") or {}
            if isinstance(t, dict):
                cfg["triggers"] = {**_default_config()["triggers"], **t}
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        pass
    if cfg.get("mode") not in _VALID_MODES:
        cfg["mode"] = "off"
    pc = cfg.get("per_channel") or {}
    cfg["per_channel"] = {k: v for k, v in pc.items() if v in _VALID_MODES}
    pcv = cfg.get("per_channel_voice") or {}
    cfg["per_channel_voice"] = {k: v for k, v in pcv.items() if v in _VALID_PERSONAS}
    return cfg


def save_config(new: dict) -> dict:
    cfg = load_config()
    if "mode" in new and new["mode"] in _VALID_MODES:
        cfg["mode"] = new["mode"]
    if "rate_limit_per_hour" in new:
        try:
            cfg["rate_limit_per_hour"] = max(0, int(new["rate_limit_per_hour"]))
        except (TypeError, ValueError):
            pass
    if new.get("persona") in ("as_me", "assistant"):
        cfg["persona"] = new["persona"]
    if isinstance(new.get("triggers"), dict):
        t = new["triggers"]
        cfg["triggers"]["mentioned_only"] = bool(t.get("mentioned_only", cfg["triggers"]["mentioned_only"]))
        cfg["triggers"]["questions_only"] = bool(t.get("questions_only", cfg["triggers"]["questions_only"]))
        if isinstance(t.get("keywords"), list):
            cfg["triggers"]["keywords"] = [str(k).strip() for k in t["keywords"] if str(k).strip()]
    if isinstance(new.get("per_channel"), dict):
        cfg["per_channel"] = {k: v for k, v in new["per_channel"].items() if v in _VALID_MODES and v != "default"}
    if isinstance(new.get("per_channel_voice"), dict):
        cfg["per_channel_voice"] = {k: v for k, v in new["per_channel_voice"].items() if v in _VALID_PERSONAS}
    _CONFIG_FILE.write_text(json.dumps(cfg, indent=2), encoding="utf-8")
    return cfg


def effective_mode(cfg: dict, channel_id: str) -> str:
    return cfg.get("per_channel", {}).get(channel_id) or cfg.get("mode", "off")


def effective_persona(cfg: dict, channel_id: str) -> str:
    return cfg.get("per_channel_voice", {}).get(channel_id) or cfg.get("persona", "as_me")


# ── Draft store ────────────────────────────────────────────
def _load_store() -> dict:
    try:
        data = json.loads(_STORE_FILE.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            data.setdefault("drafts", [])
            data.setdefault("processed_ids", [])
            data.setdefault("seeded_channels", [])
            return data
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        pass
    return {"drafts": [], "processed_ids": [], "seeded_channels": []}


def _save_store(store: dict) -> None:
    store["drafts"] = store.get("drafts", [])[-_MAX_STORE_DRAFTS:]
    store["processed_ids"] = store.get("processed_ids", [])[-_MAX_PROCESSED:]
    _STORE_FILE.write_text(json.dumps(store, indent=2), encoding="utf-8")


def get_drafts(include_history: bool = False) -> dict:
    store = _load_store()
    drafts = list(reversed(store.get("drafts", [])))  # newest first
    pending = [d for d in drafts if d.get("status") == "pending"]
    if include_history:
        history = [d for d in drafts if d.get("status") != "pending"][:60]
        return {"pending": pending, "history": history, "pending_count": len(pending)}
    return {"pending": pending, "pending_count": len(pending)}


def _find_draft(store: dict, draft_id: str) -> dict | None:
    for d in store.get("drafts", []):
        if d.get("id") == draft_id:
            return d
    return None


async def send_draft(draft_id: str, edited_text: str | None = None) -> dict:
    """Approve+send a queued/logged draft (used by the review UI)."""
    from routers import teams_router  # lazy to avoid import cycle
    store = _load_store()
    d = _find_draft(store, draft_id)
    if not d:
        return {"ok": False, "error": "Draft not found"}
    content = (edited_text if edited_text is not None else d.get("draft", "")).strip()
    if not content:
        return {"ok": False, "error": "Empty reply"}
    try:
        await teams_router._mcp_call("ReplyToChannelMessage", {
            "teamId": d["team_id"], "channelId": d["channel_id"],
            "messageId": d["post_id"], "content": content,
        }, timeout=45)
    except Exception as e:
        d["status"] = "failed"
        d["error"] = str(e)
        _save_store(store)
        return {"ok": False, "error": str(e)}
    d["draft"] = content
    d["status"] = "sent"
    d["sent_at"] = datetime.now(timezone.utc).isoformat()
    d["error"] = None
    _save_store(store)
    return {"ok": True}


def dismiss_draft(draft_id: str) -> dict:
    store = _load_store()
    d = _find_draft(store, draft_id)
    if not d:
        return {"ok": False, "error": "Draft not found"}
    d["status"] = "dismissed"
    _save_store(store)
    return {"ok": True}


# ── Trigger matching ───────────────────────────────────────
def _looks_like_question(text: str) -> bool:
    t = (text or "").lower()
    if "?" in t:
        return True
    return any(t.strip().startswith(w) for w in (
        "how ", "what ", "why ", "when ", "where ", "who ", "which ",
        "can ", "could ", "is there", "does ", "do you", "anyone ",
    ))


def _mentions_me(text: str) -> bool:
    from routers import teams_router
    _, display = teams_router._get_current_user_hints()
    if not display:
        return False
    t = (text or "").lower()
    if display in t:
        return True
    first = display.split()[0] if display.split() else ""
    # require a reasonably distinctive first name to avoid false hits
    return bool(first) and len(first) >= 4 and first in t


def _passes_triggers(cfg: dict, body: str) -> bool:
    trig = cfg.get("triggers", {})
    if trig.get("mentioned_only") and not _mentions_me(body):
        return False
    if trig.get("questions_only") and not _looks_like_question(body):
        return False
    kws = trig.get("keywords") or []
    if kws:
        low = (body or "").lower()
        if not any(k.lower() in low for k in kws):
            return False
    return True


# ── Draft generation (Copilot CLI) ─────────────────────────
def _build_prompt(ctx: dict) -> str:
    persona = ctx.get("persona", "as_me")
    voice = ("Write in the first person as me." if persona == "as_me"
             else "Write a helpful reply. A disclosure line noting it was sent by an "
                  "AI assistant is appended automatically, so do not add one yourself.")
    replies_block = ""
    if ctx.get("replies"):
        replies_block = "\n\nEXISTING REPLIES (most recent last):\n" + "\n".join(
            f"- {r.get('from','?')}: {r.get('body','')}" for r in ctx["replies"][-6:]
        )
    return f"""You are helping me reply to a post in the Microsoft Teams channel \
"{ctx.get('channel_name','')}" (team "{ctx.get('team_name','')}").

ORIGINAL POST
- Author: {ctx.get('post_from','Someone')}
- Message: {ctx.get('post_body','')}{replies_block}

Write a brief, professional, genuinely helpful reply. {voice}
Rules:
- Keep it to 1-3 short sentences.
- Do NOT invent facts, links, names, dates, or commitments.
- This is an internal Microsoft Teams org and these channels are internal. \
Never suggest contacting or checking with Microsoft Support, opening a support \
ticket, or reaching out to support — the audience IS Microsoft.
- Pointing the poster to a different, better-suited internal Teams channel or \
team is a valid, helpful reply — especially for questions that may lack public \
documentation (e.g. "is there a private preview coming?"). Only do this if you \
are confident such a channel exists; do NOT invent a channel name.
- If you do not have enough context to answer accurately and helpfully, or the \
post needs no reply (announcement, chit-chat, already answered), respond with \
exactly: NO_REPLY
- Return ONLY the reply text (or NO_REPLY). No preamble, quotes, or signature."""


def _generate_draft_sync(ctx: dict) -> str:
    import subprocess
    prompt = _build_prompt(ctx)
    try:
        sessions_before = set(SESSION_STATE_DIR.iterdir()) if SESSION_STATE_DIR.is_dir() else set()
        result = subprocess.run(
            [COPILOT_EXE, "-p", prompt, "-s", *_NO_BROWSER_MCP],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=90, cwd=str(_ROOT),
        )
        _cleanup_ephemeral_sessions(sessions_before)
        if result.returncode != 0:
            logger.warning(f"[autoreply] draft gen returncode {result.returncode}: {result.stderr[:200]}")
            return ""
        text = (result.stdout or "").strip()
        # Copilot -s emits plain text; strip any stray markdown fences
        text = text.strip("`").strip()
        if not text or text.upper().startswith("NO_REPLY") or "NO_REPLY" in text.upper().split():
            return ""
        return text
    except subprocess.TimeoutExpired:
        logger.warning("[autoreply] draft generation timed out")
        return ""
    except Exception as e:
        logger.error(f"[autoreply] draft generation error: {e}")
        return ""


async def generate_draft(ctx: dict) -> str:
    """Async wrapper — generate a single reply draft for a post.

    For the "assistant" voice, append a disclosure signature so the posted reply
    clearly states it was sent on the user's behalf by an AI assistant.
    """
    loop = asyncio.get_running_loop()
    text = await loop.run_in_executor(_ai_executor, _generate_draft_sync, ctx)
    if text and ctx.get("persona") == "assistant":
        text = text.rstrip() + "\n\n" + _assistant_signature()
    return text


def _assistant_signature() -> str:
    from routers import teams_router
    _, display = teams_router._get_current_user_hints()
    first = display.split()[0].title() if display and display.split() else ""
    whose_poss = f"{first}'s" if first else "my"  # possessive owner ("Joe's" / "my")
    pron = "his" if first else "my"               # "his AI assistant" / "my AI assistant"
    return f"— Sent on {whose_poss} behalf by {pron} AI assistant"


# ── Background scan loop ────────────────────────────────────
def _within_recency(created: str) -> bool:
    if not created:
        return False
    try:
        dt = datetime.fromisoformat(created.replace("Z", "+00:00"))
        return (datetime.now(timezone.utc) - dt) <= timedelta(hours=_RECENCY_HOURS)
    except ValueError:
        return False


def _sent_in_last_hour(store: dict) -> int:
    cutoff = datetime.now(timezone.utc) - timedelta(hours=1)
    n = 0
    for d in store.get("drafts", []):
        if d.get("status") != "sent" or not d.get("sent_at"):
            continue
        try:
            if datetime.fromisoformat(d["sent_at"].replace("Z", "+00:00")) >= cutoff:
                n += 1
        except ValueError:
            pass
    return n


async def _scan_once() -> None:
    from routers import teams_router  # lazy import

    cfg = load_config()
    follows = teams_router._load_follows()
    targets = [f for f in follows if effective_mode(cfg, f["channel_id"]) != "off"]
    if not targets:
        return

    store = _load_store()
    processed = set(store.get("processed_ids", []))
    seeded = set(store.get("seeded_channels", []))
    new_drafts = 0

    for f in targets:
        if new_drafts >= _MAX_DRAFTS_PER_PASS:
            break
        cid = f["channel_id"]
        mode = effective_mode(cfg, cid)
        try:
            data = await teams_router._mcp_call(
                "ListChannelMessages",
                {"teamId": f["team_id"], "channelId": cid, "top": 8},
                timeout=45,
            )
        except Exception as e:
            logger.warning(f"[autoreply] scan failed for {f.get('channel_name')}: {e}")
            continue
        msgs = data.get("messages", []) if isinstance(data, dict) else (data if isinstance(data, list) else [])

        # Seed a newly-watched channel: mark current posts processed, draft nothing.
        if cid not in seeded:
            for m in msgs:
                if m.get("id"):
                    processed.add(m["id"])
            seeded.add(cid)
            continue

        for m in msgs:
            if new_drafts >= _MAX_DRAFTS_PER_PASS:
                break
            fm = teams_router._format_message(m)
            pid = fm["id"]
            if not pid or pid in processed:
                continue
            if not _within_recency(fm["created"]):
                processed.add(pid)
                continue
            if not fm["body"] or teams_router._is_self(fm["from"]):
                processed.add(pid)
                continue
            if not _passes_triggers(cfg, fm["body"]):
                processed.add(pid)
                continue

            # Pull a little thread context (best-effort)
            replies = []
            try:
                rdata = await teams_router._mcp_call(
                    "ListChannelMessageReplies",
                    {"teamId": f["team_id"], "channelId": cid, "messageId": pid, "maxReplies": 10},
                    timeout=30,
                )
                raw = rdata.get("replies", []) if isinstance(rdata, dict) else []
                replies = [teams_router._format_message(r) for r in raw]
            except Exception:
                pass

            draft_text = await generate_draft({
                "channel_name": f.get("channel_name", ""),
                "team_name": f.get("team_name", ""),
                "post_from": fm["from"], "post_body": fm["body"],
                "replies": replies, "persona": effective_persona(cfg, cid),
            })
            processed.add(pid)
            if not draft_text:
                continue  # model declined (NO_REPLY) or failed

            entry = {
                "id": uuid.uuid4().hex[:12],
                "team_id": f["team_id"], "team_name": f.get("team_name", ""),
                "channel_id": cid, "channel_name": f.get("channel_name", ""),
                "post_id": pid, "post_from": fm["from"],
                "post_excerpt": fm["body"][:280],
                "draft": draft_text, "mode": mode,
                "created_at": datetime.now(timezone.utc).isoformat(),
                "sent_at": None, "error": None,
            }

            if mode == "dry-run":
                entry["status"] = "logged"
            elif mode == "approval":
                entry["status"] = "pending"
            elif mode == "auto":
                if cfg.get("rate_limit_per_hour", 0) and _sent_in_last_hour(store) >= cfg["rate_limit_per_hour"]:
                    entry["status"] = "pending"  # over rate limit — hold for approval instead of dropping
                    logger.info(f"[autoreply] rate limit hit; holding draft for {f.get('channel_name')}")
                else:
                    try:
                        await teams_router._mcp_call("ReplyToChannelMessage", {
                            "teamId": f["team_id"], "channelId": cid,
                            "messageId": pid, "content": draft_text,
                        }, timeout=45)
                        entry["status"] = "sent"
                        entry["sent_at"] = datetime.now(timezone.utc).isoformat()
                    except Exception as e:
                        entry["status"] = "failed"
                        entry["error"] = str(e)
                        logger.warning(f"[autoreply] auto-send failed: {e}")

            store["drafts"].append(entry)
            new_drafts += 1
            # invalidate the activity cache so a sent reply surfaces
            teams_router._channel_activity_cache_time = 0

    store["processed_ids"] = list(processed)
    store["seeded_channels"] = list(seeded)
    _save_store(store)
    if new_drafts:
        logger.info(f"[autoreply] created {new_drafts} draft(s) this pass")


async def _loop() -> None:
    logger.info("[autoreply] background loop started")
    # small initial delay so agency/auth is warm
    await asyncio.sleep(20)
    while True:
        try:
            await _scan_once()
        except asyncio.CancelledError:
            raise
        except Exception as e:
            logger.warning(f"[autoreply] scan pass error: {e}")
        await asyncio.sleep(_SCAN_INTERVAL)


def start_autoreply_loop() -> None:
    global _loop_task
    if _loop_task and not _loop_task.done():
        return
    _loop_task = asyncio.create_task(_loop())


def stop_autoreply_loop() -> None:
    global _loop_task
    if _loop_task and not _loop_task.done():
        _loop_task.cancel()
    _loop_task = None
