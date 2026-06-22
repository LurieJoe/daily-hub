"""Files Agent — recent files from Office MRU + Windows Recent + OneDrive.

Zero-auth and tied to the signed-in Windows user running Daily Hub. No Microsoft
Graph or sign-in required: reads the Office "most recently used" list, the Windows
"Recent" shortcuts, and recently-modified files in the user's OneDrive sync folder
via the local filesystem / registry.
"""

import asyncio
import logging
import os
import re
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

# Office MRU registry entry: "[F....][T<16 hex FILETIME>][O....]*<path>"
_MRU_TS_RE = re.compile(r"\[T([0-9A-Fa-f]{16})\]")
_OFFICE_VERSIONS = ("16.0", "15.0")
_OFFICE_APPS = ("Word", "Excel", "PowerPoint")


def _is_noise(name: str) -> bool:
    """Skip hidden dotfiles and Office/temp lock files (e.g. ~$doc.docx)."""
    return name.startswith(".") or name.startswith("~")


def _is_wanted(path: str) -> bool:
    """Keep only Microsoft 365 documents (any location) that aren't noise."""
    name = os.path.basename(path)
    if _is_noise(name):
        return False
    return os.path.splitext(name)[1].lower() in _M365_EXTS


def _filetime_to_unix(hex16: str) -> float:
    """Convert a Windows FILETIME hex string (100ns since 1601) to a Unix timestamp."""
    try:
        return int(hex16, 16) / 10_000_000 - 11_644_473_600
    except ValueError:
        return 0.0


def _read_office_mru() -> list[tuple[str, float]]:
    """Read recently-opened files from the Office MRU (Most Recently Used) registry.

    Captures docs opened from anywhere (Downloads, Desktop, Documents, OneDrive) with
    an accurate "last opened" timestamp. Online-only (http) URLs are skipped — they
    have no local file to list, open, or reveal.
    """
    import winreg

    out: list[tuple[str, float]] = []
    for ver in _OFFICE_VERSIONS:
        for app in _OFFICE_APPS:
            key_path = rf"Software\Microsoft\Office\{ver}\{app}\User MRU"
            try:
                root = winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path)
            except OSError:
                continue
            try:
                profiles = []
                i = 0
                while True:
                    try:
                        profiles.append(winreg.EnumKey(root, i))
                        i += 1
                    except OSError:
                        break
                for profile in profiles:
                    try:
                        fmru = winreg.OpenKey(root, profile + r"\File MRU")
                    except OSError:
                        continue
                    try:
                        j = 0
                        while True:
                            try:
                                name, val, _ = winreg.EnumValue(fmru, j)
                                j += 1
                            except OSError:
                                break
                            if not name.startswith("Item") or "*" not in str(val):
                                continue
                            path = str(val).split("*", 1)[1]
                            if not path or path.lower().startswith("http"):
                                continue
                            if not _is_wanted(path) or not os.path.isfile(path):
                                continue
                            m = _MRU_TS_RE.search(val)
                            ts = _filetime_to_unix(m.group(1)) if m else os.path.getmtime(path)
                            out.append((path, ts))
                    finally:
                        winreg.CloseKey(fmru)
            finally:
                winreg.CloseKey(root)
    return out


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


def file_info(path: str) -> dict:
    """Build the tile's file dict for a single path."""
    try:
        ts = os.path.getmtime(path)
    except OSError:
        ts = time.time()
    return {
        "name": os.path.basename(path),
        "path": path,
        "dir": os.path.dirname(path),
        "ext": os.path.splitext(path)[1].lower().lstrip("."),
        "modified": datetime.fromtimestamp(ts).isoformat(),
    }


def _build_recent() -> list[dict]:
    items = _read_office_mru()
    items += _resolve_lnk_targets()
    items += _scan_onedrive(time.time() + _ONEDRIVE_BUDGET)

    # Dedupe by normalized path, keeping the most recent timestamp.
    best: dict[str, tuple[str, float]] = {}
    for path, ts in items:
        key = os.path.normcase(os.path.abspath(path))
        if key not in best or ts > best[key][1]:
            best[key] = (path, ts)

    rows = sorted(best.values(), key=lambda x: x[1], reverse=True)[:_MAX_RESULTS]
    return [file_info(path) for path, _ in rows]


async def get_recent_files() -> list[dict]:
    """Get a merged, de-duplicated list of recent files (most recent first)."""
    return await asyncio.to_thread(_build_recent)


# PowerShell script that shows a native "Open file" dialog and prints the chosen path.
_BROWSE_PS = r"""
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms | Out-Null
$dlg = New-Object System.Windows.Forms.OpenFileDialog
$dlg.Title = 'Daily Hub - Open a file'
$dlg.InitialDirectory = [Environment]::GetFolderPath('UserProfile')
$dlg.Filter = 'Office documents (*.doc;*.docx;*.xls;*.xlsx;*.xlsm;*.ppt;*.pptx)|*.doc;*.docx;*.xls;*.xlsx;*.xlsm;*.ppt;*.pptx|All files (*.*)|*.*'
$owner = New-Object System.Windows.Forms.Form
$owner.TopMost = $true
$owner.ShowInTaskbar = $false
if ($dlg.ShowDialog($owner) -eq [System.Windows.Forms.DialogResult]::OK) { [Console]::Out.Write($dlg.FileName) }
"""


def _browse_sync() -> str:
    proc = subprocess.run(
        ["powershell", "-STA", "-NoProfile", "-WindowStyle", "Hidden", "-Command", _BROWSE_PS],
        capture_output=True, text=True, timeout=300,
    )
    return (proc.stdout or "").strip()


async def browse_for_file() -> str:
    """Show a native file picker and return the selected path ("" if cancelled)."""
    return await asyncio.to_thread(_browse_sync)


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
