"""Files Agent — recent files from Windows Recent + OneDrive (zero-auth, local).

Tied to the signed-in Windows user running Daily Hub. No Microsoft Graph or
sign-in required: reads the Windows "Recent" shortcuts and recently-modified
files in the user's OneDrive sync folder via the local filesystem.
"""

import asyncio
import logging
import os
import subprocess
import time
from datetime import datetime

logger = logging.getLogger("daily-hub")

_RECENT_DIR = os.path.join(os.environ.get("APPDATA", ""), "Microsoft", "Windows", "Recent")
_ONEDRIVE = os.environ.get("OneDriveCommercial") or os.environ.get("OneDrive") or ""

# Corporate OneDrive ("OneDrive - <Tenant>"). Falls back to plain OneDrive.
_CORP_ONEDRIVE = os.environ.get("OneDriveCommercial") or os.environ.get("OneDrive") or ""

# Only surface Microsoft 365 documents (Word / Excel / PowerPoint).
_M365_EXTS = {".doc", ".docx", ".xls", ".xlsx", ".xlsm", ".ppt", ".pptx"}
_MAX_RESULTS = 30
_ONEDRIVE_DAYS = 14
_ONEDRIVE_BUDGET = 2.0  # seconds wall-clock cap for the OneDrive scan


def _is_noise(name: str) -> bool:
    """Skip hidden dotfiles and Office/temp lock files (e.g. ~$doc.docx)."""
    return name.startswith(".") or name.startswith("~")


def _is_wanted(path: str) -> bool:
    """Keep only M365 documents that live inside the corporate OneDrive folder."""
    name = os.path.basename(path)
    if _is_noise(name):
        return False
    if os.path.splitext(name)[1].lower() not in _M365_EXTS:
        return False
    if not _CORP_ONEDRIVE:
        return False
    return os.path.normcase(os.path.abspath(path)).startswith(os.path.normcase(_CORP_ONEDRIVE))


def _resolve_lnk_targets() -> list[tuple[str, float]]:
    """Resolve Windows Recent .lnk shortcuts to their file targets.

    Uses the .lnk modified time as the "last opened" timestamp.
    """
    import pythoncom
    import win32com.client

    if not os.path.isdir(_RECENT_DIR):
        return []

    pythoncom.CoInitialize()
    try:
        shell = win32com.client.Dispatch("WScript.Shell")
        out: list[tuple[str, float]] = []
        for name in os.listdir(_RECENT_DIR):
            if not name.lower().endswith(".lnk"):
                continue
            lnk_path = os.path.join(_RECENT_DIR, name)
            try:
                target = shell.CreateShortcut(lnk_path).TargetPath
                if not target or not os.path.isfile(target):
                    continue
                if not _is_wanted(target):
                    continue
                out.append((target, os.path.getmtime(lnk_path)))
            except Exception:
                continue
        return out
    finally:
        pythoncom.CoUninitialize()


def _scan_onedrive(deadline: float) -> list[tuple[str, float]]:
    """Collect recently-modified files in the OneDrive sync folder (budget-capped).

    Reads only metadata — does not hydrate online-only (placeholder) files.
    """
    if not _CORP_ONEDRIVE or not os.path.isdir(_CORP_ONEDRIVE):
        return []

    cutoff = time.time() - _ONEDRIVE_DAYS * 86400
    out: list[tuple[str, float]] = []
    for root, dirs, files in os.walk(_CORP_ONEDRIVE):
        if time.time() > deadline:
            break
        # Skip hidden/system folders to keep the scan focused and fast.
        dirs[:] = [d for d in dirs if not d.startswith(".")]
        for f in files:
            path = os.path.join(root, f)
            if not _is_wanted(path):
                continue
            try:
                ts = os.path.getmtime(path)
                if ts >= cutoff:
                    out.append((path, ts))
            except Exception:
                continue
    return out


def _build_recent() -> list[dict]:
    items = _resolve_lnk_targets()
    items += _scan_onedrive(time.time() + _ONEDRIVE_BUDGET)

    # Dedupe by normalized path, keeping the most recent timestamp.
    best: dict[str, tuple[str, float]] = {}
    for path, ts in items:
        key = os.path.normcase(os.path.abspath(path))
        if key not in best or ts > best[key][1]:
            best[key] = (path, ts)

    rows = sorted(best.values(), key=lambda x: x[1], reverse=True)[:_MAX_RESULTS]

    result = []
    for path, ts in rows:
        result.append({
            "name": os.path.basename(path),
            "path": path,
            "dir": os.path.dirname(path),
            "ext": os.path.splitext(path)[1].lower().lstrip("."),
            "modified": datetime.fromtimestamp(ts).isoformat(),
        })
    return result


async def get_recent_files() -> list[dict]:
    """Get a merged, de-duplicated list of recent files (most recent first)."""
    return await asyncio.to_thread(_build_recent)


def _open_file_sync(path: str) -> None:
    if not os.path.isfile(path):
        raise FileNotFoundError(path)
    os.startfile(path)  # noqa: S606 — opens with the user's default app


async def open_file(path: str) -> None:
    """Open a file with its default application."""
    await asyncio.to_thread(_open_file_sync, path)


def _reveal_file_sync(path: str) -> None:
    if not os.path.exists(path):
        raise FileNotFoundError(path)
    subprocess.run(["explorer", f"/select,{path}"])


async def reveal_file(path: str) -> None:
    """Reveal a file in File Explorer."""
    await asyncio.to_thread(_reveal_file_sync, path)
