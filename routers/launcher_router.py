"""Launcher router — user-defined app/shortcut launching (browse + open).

Shortcuts are stored client-side (per-browser localStorage), so nothing
personal is ever committed to the repo. This backend only provides a native
file picker and a generic "open this path with its default handler" launch,
keeping the shared app empty of any individual's shortcuts.
"""

import asyncio
import os
import re
import subprocess
import logging

from fastapi import APIRouter, HTTPException
from pydantic import BaseModel

router = APIRouter(prefix="/api/launcher", tags=["launcher"])
logger = logging.getLogger("daily-hub")


class PathRequest(BaseModel):
    path: str


# PowerShell script that shows a native "Open" dialog filtered for apps/shortcuts.
_BROWSE_PS = r"""
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms | Out-Null
$dlg = New-Object System.Windows.Forms.OpenFileDialog
$dlg.Title = 'Daily Hub - Choose an app or shortcut'
$dlg.InitialDirectory = [Environment]::GetFolderPath('UserProfile')
$dlg.Filter = 'Apps & shortcuts (*.exe;*.lnk;*.url;*.bat;*.cmd)|*.exe;*.lnk;*.url;*.bat;*.cmd|All files (*.*)|*.*'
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


# Extracts the associated icon of an exe/lnk/file as a base64 PNG (32x32-ish).
# Resolves .lnk shortcuts to their target first so we get the real app icon.
# Path is passed via the DH_ICON_PATH env var to avoid arg-binding/quoting issues.
_ICON_PS = r"""
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing | Out-Null
$Path = $env:DH_ICON_PATH
if ($Path -like '*.lnk') {
    try {
        $sh = New-Object -ComObject WScript.Shell
        $tp = $sh.CreateShortcut($Path).TargetPath
        if ($tp -and (Test-Path -LiteralPath $tp)) { $Path = $tp }
    } catch {}
}
$ico = [System.Drawing.Icon]::ExtractAssociatedIcon($Path)
$bmp = $ico.ToBitmap()
$ms = New-Object System.IO.MemoryStream
$bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
[Console]::Out.Write([Convert]::ToBase64String($ms.ToArray()))
"""


def _icon_sync(path: str) -> str:
    """Return a data: URL for the file's icon, or '' if it can't be extracted."""
    try:
        env = {**os.environ, "DH_ICON_PATH": path}
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-Command", _ICON_PS],
            capture_output=True, text=True, timeout=30, env=env,
        )
        b64 = (proc.stdout or "").strip()
        return f"data:image/png;base64,{b64}" if b64 else ""
    except Exception:
        return ""


# Matches a URI scheme prefix like "https://", "http://", or a custom app
# scheme such as "ms-powerbi:" — used to distinguish web/app links (which have
# no on-disk path) from local files/apps. Requires a 2+ character scheme name so
# a Windows drive letter ("C:\...") is never mistaken for a URL.
_URL_SCHEME_RE = re.compile(r"^[a-zA-Z][a-zA-Z0-9+.\-]+://|^[a-zA-Z][a-zA-Z0-9+.\-]+:(?![\\/])")


def _launch_sync(path: str) -> None:
    # URLs / custom app schemes (websites, Power BI reports, etc.) don't exist on
    # disk — hand them straight to the default handler (browser / protocol app).
    if _URL_SCHEME_RE.match(path) and not os.path.exists(path):
        os.startfile(path)  # noqa: S606 — opens URL with the default browser
        return
    if not os.path.exists(path):
        raise FileNotFoundError(path)
    os.startfile(path)  # noqa: S606 — opens with the user's default handler


@router.post("/browse")
async def browse():
    """Show a native picker for an app/shortcut; return its path, name, and icon."""
    try:
        path = await asyncio.to_thread(_browse_sync)
        if not path:
            return {"status": "cancelled"}
        name = os.path.splitext(os.path.basename(path))[0]
        icon = await asyncio.to_thread(_icon_sync, path)
        return {"status": "selected", "path": path, "name": name, "icon": icon}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Browse failed: {e}")


@router.post("/open")
async def open_app(req: PathRequest):
    """Launch a user shortcut (exe/lnk/url/etc.) with its default handler."""
    try:
        await asyncio.to_thread(_launch_sync, req.path)
        logger.info(f"[launcher] launched {req.path}")
        return {"status": "launched"}
    except FileNotFoundError:
        raise HTTPException(status_code=404, detail="Path not found")
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Launch failed: {e}")
