"""Skills launcher — opens Copilot CLI in a terminal with a skill invocation."""

import json
import os
import subprocess
import logging
import re
from typing import Optional
from fastapi import APIRouter, HTTPException
from pydantic import BaseModel

router = APIRouter(prefix="/api/skills", tags=["skills"])
logger = logging.getLogger("daily-hub")

def _find_copilot_exe() -> str:
    """Auto-discover copilot.exe from WinGet packages."""
    winget_dir = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "WinGet", "Packages")
    if os.path.isdir(winget_dir):
        for d in os.listdir(winget_dir):
            if d.startswith("GitHub.Copilot_"):
                candidate = os.path.join(winget_dir, d, "copilot.exe")
                if os.path.isfile(candidate):
                    return candidate
    return "copilot.exe"


COPILOT_EXE = _find_copilot_exe()
SKILLS_DIR = os.path.expanduser(r"~\.copilot\skills")
SESSION_STATE_DIR = os.path.expanduser(r"~\.copilot\session-state")

SKILL_PROMPTS = {
    "blog-reviewer": "Invoke the blog-reviewer skill.",
    "insight-report-reviewer": "Invoke the insight-report-reviewer skill.",
    "intune-cxe-request-analyzer": "Invoke the intune-cxe-request-analyzer skill. Triage the Intune CxE customer request queue.",
    "mbr-generator": "Invoke the mbr-generator skill. Generate my Monthly Business Review.",
}

# Skills that are internal sub-skills or workspaces (hide from Add Tile)
HIDDEN_SKILLS = {
    "2x2-consolidate", "2x2-create-input", "2x2-export-docx",
    "2x2-pull-insight-reports", "2x2-pull-mbr", "2x2-pull-meeting-notes",
    "2x2-pull-qcu", "2x2-sync-past",
    "community-qa-analyzer",
    "community-qa-responder-workspace", "deck-reviewer-workspace",
    "insight-report-reviewer-workspace", "intune-blog-monitor-workspace",
    "intune-cxe-request-analyzer-workspace",
}


class CLILaunchRequest(BaseModel):
    session_id: Optional[str] = None

class LaunchRequest(BaseModel):
    skill: str
    file_path: str = ""
    context: str = ""


def _extract_description(content: str) -> str:
    """Extract the `description` from SKILL.md YAML frontmatter.

    Handles both an inline value (`description: some text`) and YAML block
    scalars (`description: >-`, `>`, `|`, `|-`) whose text spans the following
    indented lines. Returns a single-line, whitespace-collapsed string.
    """
    lines = content.splitlines()
    for i, line in enumerate(lines):
        m = re.match(r'^description:\s*(.*)$', line)
        if not m:
            continue
        rest = m.group(1).strip()
        # Inline value (may be quoted)
        if rest and rest[0] not in ('>', '|'):
            return rest.strip('"\'').strip()
        # Block scalar — gather subsequent more-indented lines
        block = []
        base_indent = len(line) - len(line.lstrip())
        for nxt in lines[i + 1:]:
            if not nxt.strip():
                block.append("")
                continue
            indent = len(nxt) - len(nxt.lstrip())
            if indent <= base_indent:
                break
            block.append(nxt.strip())
        return re.sub(r'\s+', ' ', ' '.join(block)).strip()
    return ""


@router.get("/list")
async def list_skills():
    """Dynamically discover available Copilot CLI skills."""
    skills = []
    if not os.path.isdir(SKILLS_DIR):
        return {"skills": skills}

    for name in sorted(os.listdir(SKILLS_DIR)):
        if name in HIDDEN_SKILLS:
            continue
        skill_dir = os.path.join(SKILLS_DIR, name)
        if not os.path.isdir(skill_dir):
            continue
        skill_md = os.path.join(skill_dir, "SKILL.md")
        description = ""
        if os.path.isfile(skill_md):
            try:
                with open(skill_md, "r", encoding="utf-8") as f:
                    content = f.read(2000)
                desc = _extract_description(content)
                if desc:
                    # Take first sentence only
                    description = desc.split(". ")[0].rstrip(".") + "."
            except Exception:
                pass
        skills.append({"name": name, "description": description})
    return {"skills": skills}


@router.post("/copilot-cli")
async def launch_copilot_cli(req: CLILaunchRequest = CLILaunchRequest()):
    """Launch Copilot CLI in a new terminal window, optionally resuming a session."""
    session_id = req.session_id
    try:
        if session_id:
            cmd = ["wt.exe", "new-tab", "--title", "Copilot CLI", COPILOT_EXE, f"--resume={session_id}"]
        else:
            cmd = ["wt.exe", "new-tab", "--title", "Copilot CLI", COPILOT_EXE]
        subprocess.Popen(cmd, shell=False)
        logger.info(f"[skills] Launched Copilot CLI" + (f" (resume {session_id[:8]})" if session_id else ""))
        return {"status": "launched"}
    except FileNotFoundError:
        try:
            if session_id:
                subprocess.Popen(f'start "Copilot CLI" "{COPILOT_EXE}" --resume={session_id}', shell=True)
            else:
                subprocess.Popen(f'start "Copilot CLI" "{COPILOT_EXE}"', shell=True)
            return {"status": "launched"}
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Failed to launch: {e}")


@router.get("/copilot-cli/sessions")
async def list_copilot_sessions(limit: int = 20):
    """List recent Copilot CLI sessions from local session-state."""
    sessions = []
    if not os.path.isdir(SESSION_STATE_DIR):
        return {"sessions": sessions}

    # Collect session dirs sorted by modification time (most recent first)
    entries = []
    for name in os.listdir(SESSION_STATE_DIR):
        d = os.path.join(SESSION_STATE_DIR, name)
        events_path = os.path.join(d, "events.jsonl")
        if os.path.isdir(d) and os.path.isfile(events_path):
            entries.append((name, os.path.getmtime(d), events_path))
    entries.sort(key=lambda x: x[1], reverse=True)

    for sid, mtime, events_path in entries[:limit]:
        info = {"id": sid, "summary": None, "cwd": None, "first_message": None, "model": None}
        try:
            with open(events_path, "r", encoding="utf-8") as f:
                for line in f:
                    ev = json.loads(line)
                    etype = ev.get("type", "")
                    data = ev.get("data", {})
                    if etype == "session.start":
                        ctx = data.get("context", {})
                        info["cwd"] = ctx.get("cwd", "")
                        info["model"] = data.get("selectedModel", "")
                    elif etype == "session.summary":
                        info["summary"] = data.get("summary", "")
                    elif etype == "user.message" and info["first_message"] is None:
                        msg = data.get("content", "")
                        if isinstance(msg, list):
                            msg = next((p.get("text", "") for p in msg if p.get("type") == "text"), "")
                        info["first_message"] = msg[:120]
        except Exception:
            pass
        label = info["summary"] or info["first_message"] or "(empty session)"
        sessions.append({
            "id": sid,
            "label": label,
            "cwd": info["cwd"],
            "model": info["model"],
            "updated": mtime,
        })
    return {"sessions": sessions}

@router.post("/launch")
async def launch_skill(req: LaunchRequest):
    """Launch Copilot CLI in a new terminal window with the skill invoked."""
    prompt = SKILL_PROMPTS.get(req.skill, f"Invoke the {req.skill} skill.")
    if req.context:
        prompt += f" Here are the details:\n{req.context}"
    if req.file_path:
        prompt += f" The file is at: {req.file_path}"

    # Build base command
    cmd = [COPILOT_EXE, "-i", prompt]
    if req.file_path:
        parent = os.path.dirname(req.file_path) or "."
        cmd.extend(["--add-dir", parent])

    try:
        # Launch directly with a new console window — avoids wt.exe parsing
        # issues with semicolons and special characters in the prompt text
        subprocess.Popen(cmd, creationflags=subprocess.CREATE_NEW_CONSOLE)
        logger.info(f"[skills] Launched {req.skill} in terminal" + (f" with file: {req.file_path}" if req.file_path else ""))
        return {"status": "launched", "skill": req.skill}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to launch terminal: {e}")
