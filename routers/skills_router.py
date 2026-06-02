"""Skills launcher — opens Copilot CLI in a terminal with a skill invocation."""

import os
import subprocess
import logging
import re
from fastapi import APIRouter, HTTPException
from pydantic import BaseModel

router = APIRouter(prefix="/api/skills", tags=["skills"])
logger = logging.getLogger("agent-hub")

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

SKILL_PROMPTS = {
    "blog-reviewer": "Review this blog post and provide detailed feedback for improvement before publishing.",
    "insight-report-reviewer": "Review this Insight Report and provide feedback before distribution.",
    "intune-cxe-request-analyzer": "Analyze this Intune CxE customer request and provide a PM resolution summary with recommended next steps.",
}

# Skills that are internal sub-skills or workspaces (hide from Add Agent)
HIDDEN_SKILLS = {
    "2x2-consolidate", "2x2-create-input", "2x2-export-docx",
    "2x2-pull-insight-reports", "2x2-pull-mbr", "2x2-pull-meeting-notes",
    "2x2-pull-qcu", "2x2-sync-past",
    "community-qa-analyzer",
    "community-qa-responder-workspace", "deck-reviewer-workspace",
    "insight-report-reviewer-workspace", "intune-blog-monitor-workspace",
    "intune-cxe-request-analyzer-workspace",
}


class LaunchRequest(BaseModel):
    skill: str
    file_path: str = ""
    context: str = ""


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
                # Extract description from YAML frontmatter
                m = re.search(r'description:\s*["\']?(.*?)["\']?\s*\n', content)
                if m:
                    desc = m.group(1).strip()
                    # Take first sentence only
                    desc = desc.split(". ")[0].rstrip(".") + "."
                    description = desc
            except Exception:
                pass
        skills.append({"name": name, "description": description})
    return {"skills": skills}


@router.post("/copilot-cli")
async def launch_copilot_cli():
    """Launch Copilot CLI in a new terminal window."""
    try:
        subprocess.Popen(["wt.exe", "new-tab", "--title", "Copilot CLI", COPILOT_EXE], shell=False)
        logger.info("[skills] Launched Copilot CLI")
        return {"status": "launched"}
    except FileNotFoundError:
        try:
            subprocess.Popen(f'start "Copilot CLI" "{COPILOT_EXE}"', shell=True)
            return {"status": "launched"}
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Failed to launch: {e}")
@router.post("/launch")
async def launch_skill(req: LaunchRequest):
    """Launch Copilot CLI in a new terminal window with the skill invoked."""
    prompt = SKILL_PROMPTS.get(req.skill, f"Run the {req.skill} skill.")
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
