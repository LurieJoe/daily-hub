"""Files API router — recent files (zero-auth, local) for the Recent Files tile."""

import logging

from fastapi import APIRouter, HTTPException
from pydantic import BaseModel

from agents.files_agent import get_recent_files, open_file, reveal_file

logger = logging.getLogger("daily-hub")
router = APIRouter(prefix="/api/files", tags=["files"])


class PathRequest(BaseModel):
    path: str


@router.get("/recent")
async def recent():
    """List recent files from Windows Recent + OneDrive (most recent first)."""
    try:
        return {"files": await get_recent_files()}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error listing recent files: {e}")


@router.post("/open")
async def open_(req: PathRequest):
    """Open a file with its default application."""
    try:
        await open_file(req.path)
        return {"status": "opened"}
    except FileNotFoundError:
        raise HTTPException(status_code=404, detail="File not found")
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error opening file: {e}")


@router.post("/reveal")
async def reveal(req: PathRequest):
    """Reveal a file in File Explorer."""
    try:
        await reveal_file(req.path)
        return {"status": "revealed"}
    except FileNotFoundError:
        raise HTTPException(status_code=404, detail="File not found")
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error revealing file: {e}")
