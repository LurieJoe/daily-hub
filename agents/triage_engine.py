"""Email Triage Engine — learns from user actions and suggests triage via Copilot CLI.

Maintains a local action log (triage_log.json) of user delete/move/reply actions.
On each poll, sends new emails + action history to Claude via copilot CLI subprocess
to get suggested actions for each email.
"""

import asyncio
import json
import logging
import os
import shutil
import subprocess
import re
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timezone
from pathlib import Path
from agents.ai_cache import get_cached, set_cached

logger = logging.getLogger("daily-hub")

# Dedicated thread pool for AI/Copilot CLI calls so they don't starve
# the default executor used by COM-based data fetches.
_ai_executor = ThreadPoolExecutor(max_workers=5, thread_name_prefix="ai-copilot")

def _find_copilot_exe() -> str:
    """Auto-discover copilot.exe from WinGet packages."""
    winget_dir = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "WinGet", "Packages")
    if os.path.isdir(winget_dir):
        for d in os.listdir(winget_dir):
            if d.startswith("GitHub.Copilot_"):
                candidate = os.path.join(winget_dir, d, "copilot.exe")
                if os.path.isfile(candidate):
                    return candidate
    # Fallback: hope it's on PATH
    return "copilot.exe"


COPILOT_EXE = _find_copilot_exe()

# These headless triage calls only classify email text — they need no tools at all.
# We disable every *local* MCP server (the ones Copilot CLI launches as a subprocess)
# so that on each Outlook poll we don't:
#   - flash a Chrome window open/closed (e.g. chrome-devtools, playwright), and
#   - fetch packages from a public registry — an npx `@latest` server hits
#     registry.npmjs.org (which some orgs block via a network-protection policy,
#     e.g. "[TE] NPM URL Block", producing a Windows Security popup); a uvx server
#     hits PyPI. Both are pure overhead for text-only triage.
# The list is derived dynamically from each user's ~/.copilot/mcp-config.json so it
# works regardless of which local servers a given user has configured. Remote (http)
# MCP servers are left alone — they spawn nothing locally.
_MCP_CONFIG_FILE = Path.home() / ".copilot" / "mcp-config.json"


def _build_disable_local_mcp_flags() -> list[str]:
    """Return `--disable-mcp-server <name>` flags for every local MCP server.

    A server is "local" (spawns a subprocess) if its type is local/stdio or it
    declares a `command` (e.g. npx/uvx). Remote http servers are left enabled.
    Fails safe: on any read/parse error, returns an empty list.
    """
    flags: list[str] = []
    try:
        cfg = json.loads(_MCP_CONFIG_FILE.read_text(encoding="utf-8"))
    except Exception as e:
        logger.warning("Could not read MCP config for triage disable list: %s", e)
        return flags
    for name, spec in (cfg.get("mcpServers") or {}).items():
        if not isinstance(spec, dict):
            continue
        stype = (spec.get("type") or "").lower()
        is_local = stype in ("local", "stdio") or "command" in spec
        if is_local:
            flags += ["--disable-mcp-server", name]
    return flags


# Computed once at import; the config rarely changes within a server run.
_NO_BROWSER_MCP = _build_disable_local_mcp_flags()
logger.info("Triage will disable %d local MCP server(s): %s",
            len(_NO_BROWSER_MCP) // 2, _NO_BROWSER_MCP[1::2])

SESSION_STATE_DIR = Path.home() / ".copilot" / "session-state"
LOG_FILE = Path(__file__).parent.parent / "triage_log.json"
SUGGESTIONS_FILE = Path(__file__).parent.parent / "triage_suggestions.json"
STATS_FILE = Path(__file__).parent.parent / "triage_stats.json"
MAX_LOG_ENTRIES = 200  # rolling window of recent actions


def _cleanup_ephemeral_sessions(sessions_before: set):
    """Remove session dirs created by a headless copilot -p call.

    Each `copilot -p` invocation creates a new session in ~/.copilot/session-state/.
    These ephemeral sessions pile up and cause the resume picker to offer stale
    remote sessions that always fail to reconnect.
    """
    try:
        if not SESSION_STATE_DIR.is_dir():
            return
        sessions_after = set(SESSION_STATE_DIR.iterdir())
        new_sessions = sessions_after - sessions_before
        for sess_dir in new_sessions:
            if sess_dir.is_dir():
                shutil.rmtree(sess_dir, ignore_errors=True)
                logger.debug(f"[triage] Cleaned up ephemeral session: {sess_dir.name}")
    except Exception as e:
        logger.debug(f"[triage] Session cleanup error (non-fatal): {e}")


def _html_to_text(s: str) -> str:
    """Best-effort strip of HTML tags/entities to plain text for the AI prompt."""
    if not s:
        return ""
    s = re.sub(r"(?is)<(script|style).*?</\1>", " ", s)
    s = re.sub(r"(?i)<br\s*/?>", "\n", s)
    s = re.sub(r"(?i)</p>", "\n", s)
    s = re.sub(r"<[^>]+>", " ", s)
    s = (s.replace("&nbsp;", " ").replace("&amp;", "&").replace("&lt;", "<")
           .replace("&gt;", ">").replace("&quot;", '"').replace("&#39;", "'"))
    s = re.sub(r"[ \t]+", " ", s)
    s = re.sub(r"\n\s*\n\s*\n+", "\n\n", s)
    return s.strip()


def _draft_reply_sync(subject: str, sender: str, body: str, instruction: str = "") -> str:
    """Generate a suggested email reply draft via Copilot CLI (plain text out)."""
    body_text = _html_to_text(body)[:6000]
    steer = (f"\nEXTRA GUIDANCE FROM ME (follow this): {instruction.strip()}\n"
             if instruction and instruction.strip() else "")
    prompt = f"""You are helping me reply to an email. Write the reply in the first \
person as me (the recipient).

ORIGINAL EMAIL
- From: {sender or 'Someone'}
- Subject: {subject or '(no subject)'}
- Body:
{body_text or '(no body)'}
{steer}
Write a brief, professional, genuinely helpful reply.
Rules:
- Keep it concise (usually 2-5 sentences) and match a normal business email tone.
- Do NOT invent facts, links, names, dates, numbers, or commitments I have not made.
- Address the sender's actual questions or requests; if something needs my input \
you don't have, leave a short clearly-marked placeholder like [confirm date].
- Return ONLY the reply body text. No subject line, no "To:"/"From:", no quoted \
original, no signature block, no preamble or surrounding quotes."""
    try:
        sessions_before = set(SESSION_STATE_DIR.iterdir()) if SESSION_STATE_DIR.is_dir() else set()
        result = subprocess.run(
            [COPILOT_EXE, "-p", prompt, "-s", *_NO_BROWSER_MCP],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=90, cwd=str(Path(__file__).parent.parent),
        )
        _cleanup_ephemeral_sessions(sessions_before)
        if result.returncode != 0:
            logger.warning(f"[triage] reply draft returncode {result.returncode}: {result.stderr[:200]}")
            return ""
        text = (result.stdout or "").strip().strip("`").strip()
        return text
    except subprocess.TimeoutExpired:
        logger.warning("[triage] reply draft generation timed out")
        return ""
    except Exception as e:
        logger.error(f"[triage] reply draft generation error: {e}")
        return ""


async def draft_reply(subject: str, sender: str, body: str, instruction: str = "") -> str:
    """Async wrapper — generate a single email reply draft on demand."""
    loop = asyncio.get_running_loop()
    return await loop.run_in_executor(
        _ai_executor, _draft_reply_sync, subject, sender, body, instruction
    )

def _load_stats() -> dict:
    if STATS_FILE.exists():
        try:
            return json.loads(STATS_FILE.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {"total_calls": 0, "total_suggestions": 0, "last_call": None, "accepted": 0, "dismissed": 0}


def _save_stats(stats: dict):
    STATS_FILE.write_text(json.dumps(stats, indent=2), encoding="utf-8")


def get_triage_stats() -> dict:
    return _load_stats()


def _load_log() -> list[dict]:
    if LOG_FILE.exists():
        try:
            return json.loads(LOG_FILE.read_text(encoding="utf-8"))
        except Exception:
            return []
    return []


def _save_log(entries: list[dict]):
    # Keep only the most recent entries
    entries = entries[-MAX_LOG_ENTRIES:]
    LOG_FILE.write_text(json.dumps(entries, indent=2, default=str), encoding="utf-8")


def log_action(action: str, email: dict, extra: dict | None = None):
    """Record a user action for learning. Called when user deletes/moves/replies."""
    entries = _load_log()
    from_raw = email.get("from", "")
    if isinstance(from_raw, dict):
        sender = from_raw.get("emailAddress", {}).get("address", "")
        sender_name = from_raw.get("emailAddress", {}).get("name", "")
    else:
        sender = str(from_raw)
        sender_name = email.get("from_name", "")
    entry = {
        "timestamp": datetime.now(timezone.utc).isoformat(),
        "action": action,
        "sender": sender,
        "sender_name": sender_name,
        "subject": email.get("subject", ""),
        "preview": (email.get("bodyPreview") or email.get("preview") or "")[:150],
    }
    if extra:
        entry.update(extra)
    entries.append(entry)
    _save_log(entries)
    logger.info(f"[triage] Logged action: {action} for '{entry['subject'][:50]}'")


def get_suggestions() -> dict:
    """Get current triage suggestions. Returns {message_id: suggestion}."""
    if SUGGESTIONS_FILE.exists():
        try:
            return json.loads(SUGGESTIONS_FILE.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def clear_suggestion(message_id: str, accepted: bool = False):
    """Remove a suggestion after user accepts or dismisses it."""
    suggestions = get_suggestions()
    suggestions.pop(message_id, None)
    SUGGESTIONS_FILE.write_text(json.dumps(suggestions, indent=2), encoding="utf-8")
    # Track accept/dismiss stats
    stats = _load_stats()
    if accepted:
        stats["accepted"] = stats.get("accepted", 0) + 1
    else:
        stats["dismissed"] = stats.get("dismissed", 0) + 1
    _save_stats(stats)


async def triage_emails(emails: list[dict]) -> dict:
    """Send emails to Claude for triage suggestions. Returns {message_id: suggestion}.

    Each suggestion is: {"action": "delete"|"move"|"reply"|"none", "reason": str,
                          "folder": str (if move), "draft": str (if reply)}
    """
    if not emails:
        return {}

    action_log = _load_log()
    return await asyncio.to_thread(_call_copilot_triage, emails, action_log)


def _parse_jsonl(text: str) -> list[dict]:
    """Parse JSONL output that may have multiple JSON objects concatenated on one line."""
    results = []
    decoder = json.JSONDecodeError  # alias for readability
    for line in text.strip().splitlines():
        line = line.strip()
        if not line:
            continue
        # Try parsing the whole line first (fast path)
        try:
            results.append(json.loads(line))
            continue
        except json.JSONDecodeError:
            pass
        # Multiple JSON objects concatenated — parse incrementally
        pos = 0
        while pos < len(line):
            # Skip whitespace
            while pos < len(line) and line[pos] in ' \t':
                pos += 1
            if pos >= len(line):
                break
            try:
                obj, end_pos = json.JSONDecoder().raw_decode(line, pos)
                results.append(obj)
                pos = end_pos
            except json.JSONDecodeError:
                break
    return results


# Recurring access-governance notices (Azure AD / MyAccess entitlement reminders).
# These are low-value nags that most users clear routinely, but with no learned
# history the AI returns "none" for them. This deterministic matcher surfaces a
# low-confidence "delete" suggestion even before any history exists.
_ACCESS_NOTICE_RE = re.compile(
    r"membership\s+expir|access\s+renewal|renew\s+your\s+access|access\s+review"
    r"|access\s+(is\s+)?expir|access\s+package|entitlement\s+expir"
    r"|access\s+renewals?\s+required",
    re.IGNORECASE,
)


def _is_access_notice(email: dict) -> bool:
    """True if the email looks like a routine access/membership expiry reminder."""
    text = f"{email.get('subject', '')} {(email.get('bodyPreview') or email.get('preview') or '')[:300]}"
    return bool(_ACCESS_NOTICE_RE.search(text))


def _heuristic_suggestions(emails: list[dict], action_log: list[dict]) -> dict:
    """Deterministic suggestions that don't depend on learned history.

    Returns {message_id: suggestion} for recurring access/membership notices.
    Backs off entirely if the user has previously dismissed such a suggestion
    (logged as a delete correction on a matching subject).
    """
    for a in action_log:
        if a.get("action") == "dismiss_correction" and a.get("wrong_action") == "delete" \
                and _ACCESS_NOTICE_RE.search(a.get("subject", "") or ""):
            return {}

    out = {}
    for e in emails:
        if not _is_access_notice(e):
            continue
        msg_id = e.get("id", "")
        if not msg_id:
            continue
        from_raw = e.get("from", "")
        if isinstance(from_raw, str):
            from_addr = from_raw
        elif isinstance(from_raw, dict):
            from_addr = from_raw.get("emailAddress", {}).get("address", "")
        else:
            from_addr = ""
        out[msg_id] = {
            "action": "delete",
            "reason": "Routine access/membership notice",
            "folder": "",
            "draft": "",
            "confidence": "low",
            "subject": e.get("subject", ""),
            "from": from_addr,
            "from_name": e.get("from_name", ""),
            "heuristic": True,
        }
    return out


def _call_copilot_triage(emails: list[dict], action_log: list[dict]) -> dict:
    """Call Copilot CLI subprocess to classify emails."""

    # Build concise email summaries
    email_summaries = []
    for i, e in enumerate(emails):
        # Handle both poll format (from=string) and inbox format (from=dict)
        from_raw = e.get("from", "")
        if isinstance(from_raw, dict):
            from_addr = from_raw.get("emailAddress", {}).get("address", "unknown")
            from_name = from_raw.get("emailAddress", {}).get("name", "")
        else:
            from_addr = str(from_raw)
            from_name = e.get("from_name", "")
        summary = {
            "idx": i,
            "id": e.get("id", ""),
            "from": f"{from_name} <{from_addr}>" if from_name else from_addr,
            "subject": e.get("subject", "(no subject)"),
            "preview": (e.get("bodyPreview") or e.get("preview") or "")[:500],
            "isRead": e.get("isRead", e.get("is_read", False)),
        }
        if e.get("isMeetingResponse"):
            summary["type"] = f"meeting_response ({e.get('meetingResponseType', 'unknown')})"
        elif e.get("isMeetingRequest"):
            summary["type"] = "meeting_request"
        elif e.get("isCancellation"):
            summary["type"] = "meeting_cancellation"
        email_summaries.append(summary)

    # Build concise action history (last 50 actions)
    recent_actions = action_log[-50:]
    action_summary = []
    correction_summary = []
    for a in recent_actions:
        if a.get("action") == "dismiss_correction":
            line = f"CORRECTION: AI suggested '{a.get('wrong_action','')}' for subj={a.get('subject','')} — user said: {a.get('reason','')}"
            correction_summary.append(line)
        else:
            line = f"{a['action']}: from={a.get('sender_name') or a.get('sender','')} subj={a.get('subject','')}"
            if a.get("folder_path"):
                line += f" folder={a['folder_path']}"
            action_summary.append(line)

    prompt = f"""You are an email triage assistant. Based on the user's past email actions (their behavior patterns), suggest what to do with each new email.

PAST USER ACTIONS (most recent behavior — learn from these patterns):
{chr(10).join(action_summary) if action_summary else "(No action history yet — suggest 'none' for all emails until you learn patterns.)"}

{f"""PAST CORRECTIONS (the user rejected these suggestions — DO NOT repeat these mistakes):
{chr(10).join(correction_summary)}
""" if correction_summary else ""}NEW EMAILS TO TRIAGE:
{json.dumps(email_summaries, indent=2)}

For each email, respond with a JSON array. Each element must have:
- "idx": the email index
- "action": one of "delete", "move", "reply", "none"
- "reason": brief explanation (10 words max)
- "folder": target folder path (only if action is "move")
- "draft": suggested reply text (only if action is "reply", keep brief)
- "confidence": "high" or "low" (high = strong pattern match from history)

Rules:
- READ the preview/body text carefully — your suggestion should reflect the actual message content, not just the subject line or sender pattern
- Out-of-office / OOF replies: read who the sender redirects to. Suggest "reply" or "none" with a reason that names the alternate contact (e.g., "OOF indefinitely — resend to Jane Smith <jane@example.com>")
- Auto-replies, delivery failures, and bounce-backs: suggest "delete" with "high" confidence unless the content indicates a problem the user should know about
- If no action history exists, return "none" for everything
- If the sender or subject pattern closely matches a past delete/move action, suggest the same action with "high" confidence
- Even partial pattern matches (same sender domain, similar subject keywords) warrant a "low" confidence suggestion
- Meeting responses (type "meeting_response") are informational (someone accepted/declined your invite) — always suggest "delete" with "high" confidence
- Meeting requests (type "meeting_request") need user action — suggest "none" unless the user has a clear pattern of declining from that sender
- Meeting cancellations (type "meeting_cancellation") — suggest "delete" with "high" confidence
- "Intune Blog Monitor" emails (subject contains "Intune Blog Monitor"): if the preview/body indicates there are NO new blog posts, suggest "delete" with "high" confidence. If there ARE new blog posts (even one), suggest "none" with reason "Action required — review blog posts for LinkedIn" — the user reviews these and copies content to LinkedIn before deleting
- Use "none" only when you truly cannot find any related pattern
- Return ONLY the JSON array, no other text"""

    # Deterministic suggestions that apply regardless of learned history.
    heur = _heuristic_suggestions(emails, action_log)

    def _finalize(ai_sugs: dict) -> dict:
        # AI suggestions win on conflict; heuristic fills the gaps the AI left as "none".
        merged = {**heur, **ai_sugs}
        stats = _load_stats()
        stats["total_calls"] = stats.get("total_calls", 0) + 1
        stats["total_suggestions"] = stats.get("total_suggestions", 0) + len(merged)
        stats["last_call"] = datetime.now(timezone.utc).isoformat()
        _save_stats(stats)
        if merged:
            SUGGESTIONS_FILE.write_text(json.dumps(merged, indent=2), encoding="utf-8")
            logger.info(f"[triage] Wrote {len(merged)} suggestions ({len(heur)} heuristic, {len(ai_sugs)} AI)")
        return merged

    try:
        # Snapshot existing sessions so we can clean up the ephemeral one created by this call
        sessions_before = set(SESSION_STATE_DIR.iterdir()) if SESSION_STATE_DIR.is_dir() else set()

        result = subprocess.run(
            [COPILOT_EXE, "-p", prompt, "-s", "--output-format", "json", *_NO_BROWSER_MCP],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=120,
            cwd=str(Path(__file__).parent.parent),
        )

        # Clean up ephemeral session(s) created by this headless call
        _cleanup_ephemeral_sessions(sessions_before)

        if result.returncode != 0:
            logger.error(f"[triage] Copilot CLI error: {result.stderr[:300]}")
            return _finalize({})

        # Parse the JSONL output — find the assistant's response
        # Copilot CLI may concatenate multiple JSON objects on one line
        response_text = ""
        parsed_objects = _parse_jsonl(result.stdout)
        for obj in parsed_objects:
            if obj.get("type") == "assistant.message":
                # Content is nested under data.content
                data = obj.get("data", {})
                response_text = data.get("content", "") if isinstance(data, dict) else obj.get("content", "")
                break

        if not response_text:
            # Fallback: try the raw output
            response_text = result.stdout.strip()
            logger.warning(f"[triage] No assistant.message found in CLI output")

        logger.info(f"[triage] Got response ({len(response_text)} chars), parsing suggestions...")
        # Log a snippet for debugging
        logger.info(f"[triage] Response snippet: {response_text[:500]}")

        # Extract JSON array from response
        suggestions = _parse_suggestions(response_text, emails)
        logger.info(f"[triage] Parsed {len(suggestions)} actionable suggestions from {len(emails)} emails")
        return _finalize(suggestions)

    except subprocess.TimeoutExpired:
        logger.warning("[triage] Copilot CLI timed out")
        return _finalize({})
    except Exception as e:
        logger.error(f"[triage] Error calling Copilot CLI: {e}")
        return _finalize({})


def _parse_suggestions(text: str, emails: list[dict]) -> dict:
    """Parse Claude's response into a {message_id: suggestion} dict."""
    # Find the start of a JSON array and use raw_decode to parse just the array
    bracket_pos = text.find('[')
    if bracket_pos == -1:
        logger.warning(f"[triage] Could not find JSON array in response")
        return {}

    try:
        items, _ = json.JSONDecoder().raw_decode(text, bracket_pos)
    except json.JSONDecodeError as e:
        logger.warning(f"[triage] JSON parse error in suggestions: {e}")
        return {}

    if not isinstance(items, list):
        logger.warning(f"[triage] Expected JSON array, got {type(items).__name__}")
        return {}

    suggestions = {}
    none_count = 0
    for item in items:
        idx = item.get("idx")
        action = item.get("action", "none")
        if action == "none":
            none_count += 1
        if idx is not None and 0 <= idx < len(emails) and action != "none":
            msg_id = emails[idx].get("id", "")
            if msg_id:
                email = emails[idx]
                from_raw = email.get("from", "")
                suggestions[msg_id] = {
                    "action": action,
                    "reason": item.get("reason", ""),
                    "folder": item.get("folder", ""),
                    "draft": item.get("draft", ""),
                    "confidence": item.get("confidence", "low"),
                    "subject": email.get("subject", ""),
                    "from": from_raw if isinstance(from_raw, str) else (from_raw.get("emailAddress", {}).get("address", "") if isinstance(from_raw, dict) else ""),
                    "from_name": email.get("from_name", ""),
                }
    logger.info(f"[triage] Parse result: {len(items)} items, {len(suggestions)} actionable, {none_count} none")
    return suggestions


# ===== Today Tile AI Functions =====

async def detect_action_needed(emails: list[dict]) -> list[dict]:
    """Use AI to determine which emails require action/response."""
    if not emails:
        return []
    loop = asyncio.get_running_loop()
    return await loop.run_in_executor(_ai_executor, _detect_action_needed_sync, emails)


def _detect_action_needed_sync(emails: list[dict]) -> list[dict]:
    """Call Copilot CLI to identify emails needing action."""
    if not emails:
        return []
    
    email_summaries = []
    for i, e in enumerate(emails):
        from_raw = e.get("from", {})
        from_addr = from_raw.get("emailAddress", {}).get("address", "unknown")
        from_name = from_raw.get("emailAddress", {}).get("name", "")
        
        email_summaries.append({
            "idx": i,
            "id": e.get("id", ""),
            "from": f"{from_name} <{from_addr}>" if from_name else from_addr,
            "subject": e.get("subject", "(no subject)"),
            "preview": e.get("bodyPreview", "")[:300],
        })
    
    prompt = f"""Analyze these emails and identify which ones require a response or action from the recipient.

EMAILS:
{json.dumps(email_summaries, indent=2)}

Return a JSON array of email indices that need action. For each, include:
- "idx": email index
- "reason": brief explanation why it needs action (10 words max)

EXCLUDE these types (do NOT mark as needing action):
- Newsletters, marketing emails, promotional content
- Automated notifications (build results, CI/CD, monitoring alerts)
- FYI-only emails with no questions or requests
- Auto-replies and out-of-office messages
- Subscription updates, digest emails

INCLUDE these types (DO mark as needing action):
- Direct questions that require answers
- Meeting requests that need scheduling discussion
- Requests for information, files, or help
- Important decisions or approvals needed
- Follow-up on previous conversations
- Emails with explicit calls to action

Return ONLY the JSON array, no other text."""

    try:
        result = subprocess.run(
            [COPILOT_EXE, "-p", prompt, "-s", "--output-format", "json", *_NO_BROWSER_MCP],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=60,
            cwd=str(Path(__file__).parent.parent),
        )
        
        if result.returncode != 0:
            logger.error(f"[today] AI action detection error: {result.stderr[:300]}")
            return []
        
        # Parse response
        response_text = ""
        parsed_objects = _parse_jsonl(result.stdout)
        for obj in parsed_objects:
            if obj.get("type") == "assistant.message":
                data = obj.get("data", {})
                response_text = data.get("content", "") if isinstance(data, dict) else obj.get("content", "")
                break
        
        if not response_text:
            response_text = result.stdout.strip()
        
        # Extract JSON array
        bracket_pos = response_text.find('[')
        if bracket_pos == -1:
            return []
        
        items, _ = json.JSONDecoder().raw_decode(response_text, bracket_pos)
        
        # Build result list
        results = []
        for item in items:
            idx = item.get("idx")
            if idx is not None and 0 <= idx < len(emails):
                email = emails[idx].copy()
                email["actionReason"] = item.get("reason", "")
                results.append(email)
        
        logger.info(f"[today] Identified {len(results)} emails needing action from {len(emails)}")
        return results
        
    except Exception as e:
        logger.error(f"[today] Error detecting action needed: {e}")
        return []


async def generate_meeting_prep(meeting: dict, related_emails: list[dict]) -> str:
    """Generate prep notes for a meeting based on context."""
    loop = asyncio.get_running_loop()
    return await loop.run_in_executor(_ai_executor, _generate_meeting_prep_sync, meeting, related_emails)


_SKIP_PREP_PATTERNS = [
    "focus time", "lunch", "block", "no meeting", "personal",
    "ooo", "out of office", "vacation", "pto",
]

def _generate_meeting_prep_sync(meeting: dict, related_emails: list[dict]) -> str:
    """Call Copilot CLI to generate meeting prep notes."""
    subject_lower = meeting.get("subject", "").lower().strip()
    if any(pat in subject_lower for pat in _SKIP_PREP_PATTERNS):
        return "No specific preparation required."

    email_context = ""
    if related_emails:
        email_context = "\n".join([
            f"- From {e.get('from', {}).get('emailAddress', {}).get('name', 'Unknown')}: {e.get('subject', '(no subject)')}"
            for e in related_emails[:5]
        ])
    
    prompt = f"""Generate 2-3 concise bullet points of preparation needed for this meeting.

MEETING:
- Subject: {meeting.get('subject', '(No subject)')}
- Time: {meeting.get('start', 'Unknown')}
- Organizer: {meeting.get('organizer', 'Unknown')}
- Attendees: {meeting.get('requiredAttendees', 'Unknown')}
- Location: {meeting.get('location', 'N/A')}

RELATED EMAILS (if any):
{email_context or "(No related emails found)"}

IMPORTANT: If this is a **customer meeting** (external company, customer name, sales call, or client engagement), provide specific, actionable prep focused on:
- Customer's current situation, goals, or pain points
- Previous discussions or commitments
- Data, demos, or materials to prepare
- Questions to answer or decisions to drive

For internal meetings (Office Hours, team syncs, community calls), provide lighter prep or say "No specific preparation required" if it's just a recurring sync.

Return 2-3 bullet points (each 10-15 words max) of what to prepare or review before this meeting.
Format as a simple bullet list with - prefix. Do not add a title or header.
"""

    try:
        result = subprocess.run(
            [COPILOT_EXE, "-p", prompt, "-s", *_NO_BROWSER_MCP],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=90,
            cwd=str(Path(__file__).parent.parent),
        )
        
        if result.returncode != 0:
            logger.warning(f"[today] Prep generation returned code {result.returncode}: {result.stderr[:200]}")
            return "No specific preparation required."
        
        # Extract text response (not JSON for this one)
        lines = result.stdout.strip().split('\n')
        prep_notes = []
        for line in lines:
            line = line.strip()
            if line.startswith('-') or line.startswith('•'):
                prep_notes.append(line)
        
        result_text = '\n'.join(prep_notes) if prep_notes else "No specific preparation required."
        return result_text
        
    except subprocess.TimeoutExpired:
        logger.warning(f"[today] Prep generation timed out for: {meeting.get('subject', 'Unknown')}")
        return "No specific preparation required."
    except Exception as e:
        logger.error(f"[today] Error generating prep: {e}")
        return "No specific preparation required."



async def generate_top_priorities(all_data: dict) -> list[str]:
    """Generate top 3 priorities for tomorrow based on all context."""
    loop = asyncio.get_running_loop()
    return await loop.run_in_executor(_ai_executor, _generate_top_priorities_sync, all_data)


def _generate_top_priorities_sync(all_data: dict) -> list[str]:
    """Call Copilot CLI to determine top priorities."""
    next_workday_meetings = all_data.get("next_workday_prep", [])
    next_workday_name = all_data.get("next_workday_name", "tomorrow")
    action_emails = all_data.get("emails_needing_action", [])
    flagged = all_data.get("yesterday_followups", {}).get("flagged", [])
    
    # Build detailed meeting list with attendees to help identify customer meetings
    meeting_details = []
    for m in next_workday_meetings[:5]:
        subject = m.get('subject', 'Unknown')
        start = m.get('start', 'Unknown')
        attendees = m.get('requiredAttendees', '')
        organizer = m.get('organizer', '')
        meeting_details.append(f"- {subject} at {start}")
        if attendees:
            meeting_details.append(f"  Attendees: {attendees}")
        if organizer:
            meeting_details.append(f"  Organizer: {organizer}")
    
    context_summary = f"""
{next_workday_name.upper()}'S MEETINGS ({len(next_workday_meetings)}):
{chr(10).join(meeting_details) if meeting_details else '(None)'}

EMAILS REQUIRING ACTION ({len(action_emails)}):
{chr(10).join([f"- From {e.get('from', {}).get('emailAddress', {}).get('name', 'Unknown')}: {e.get('subject', 'Unknown')}" for e in action_emails[:5]])}

FLAGGED ITEMS ({len(flagged)}):
{chr(10).join([f"- {f.get('subject', 'Unknown')}" for f in flagged[:3]])}
"""

    prompt = f"""Based on this context, suggest the top 3 things this person should do FIRST THING tomorrow morning to have the most productive day.

CONTEXT:
{context_summary}

CRITICAL PRIORITY RULES:
1. **ALWAYS prioritize customer meetings above everything else** — prep for customer calls, review customer accounts, prepare materials
2. Customer meetings include: external companies, customer names (e.g., Centene, Contoso, Fabrikam), sales calls, customer support
3. **If there are MULTIPLE customer meetings, mention preparation for ALL of them** (e.g., "Review account status for both Centene calls")
4. Internal meetings (Office Hours, team syncs, community calls, staff meetings) are LOWER priority than customer prep
5. If there's a customer meeting tomorrow, the #1 priority MUST be preparing for it

Return exactly 3 bullet points, ordered by priority (most important first).
Each bullet should be specific and actionable (15-20 words max).
Format as:
- [First priority]
- [Second priority]  
- [Third priority]

Do not add a title or numbering. Just the 3 bullet points with - prefix."""

    try:
        result = subprocess.run(
            [COPILOT_EXE, "-p", prompt, "-s", *_NO_BROWSER_MCP],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=90,
            cwd=str(Path(__file__).parent.parent),
        )
        
        if result.returncode != 0:
            logger.warning(f"[today] Priorities generation returned code {result.returncode}: {result.stderr[:200]}")
            priorities = ["Check email", "Review calendar", "Prepare for meetings"]
        else:
            lines = result.stdout.strip().split('\n')
            priorities = []
            for line in lines:
                line = line.strip()
                if line.startswith('-') or line.startswith('•'):
                    priorities.append(line.lstrip('-•').strip())
                    if len(priorities) >= 3:
                        break
            
            if not priorities:
                priorities = ["Check email", "Review calendar", "Prepare for meetings"]
        
        return priorities
        
    except subprocess.TimeoutExpired:
        logger.warning("[today] Priorities generation timed out")
        return ["Check email", "Review calendar", "Prepare for meetings"]
    except Exception as e:
        logger.error(f"[today] Error generating priorities: {e}")
        return ["Check email", "Review calendar", "Prepare for meetings"]
