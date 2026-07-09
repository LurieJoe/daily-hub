@echo off
setlocal enabledelayedexpansion
cd /d "%~dp0"

echo.
echo  ============================================
echo   Daily Hub Setup
echo  ============================================
echo.

set "ERRORS=0"

:: ── 1. Check Python ──────────────────────────────────────
echo [1/5] Checking Python...
python --version >nul 2>&1
if errorlevel 1 (
    echo  ERROR: Python not found. Install Python 3.12+ from https://www.python.org
    echo         Make sure "Add Python to PATH" is checked during install.
    set "ERRORS=1"
) else (
    for /f "tokens=2" %%v in ('python --version 2^>^&1') do echo  OK: Python %%v
    rem Detect ARM64 Python. The 'cryptography' dependency (pulled in by msal for
    rem Teams auth) has no prebuilt Windows ARM64 wheel on PyPI, so pip tries to
    rem compile it from source and fails without a Rust + C++ toolchain. Warn up
    rem front with the fix so the user isn't left staring at a 55-line build crash.
    set "PYPLAT="
    for /f "delims=" %%p in ('python -c "import sysconfig;print(sysconfig.get_platform())" 2^>nul') do set "PYPLAT=%%p"
    echo !PYPLAT! | findstr /i "arm64" >nul
    if not errorlevel 1 (
        echo.
        echo  WARNING: You're running ARM64 Python ^(!PYPLAT!^).
        echo           The 'cryptography' package ^(required for the Teams tile^) has no
        echo           prebuilt Windows ARM64 wheel, so pip will try to build it from
        echo           source and fail unless Rust and C++ build tools are installed.
        echo.
        echo    RECOMMENDED FIX: install the 64-bit ^(x64 / AMD64^) build of Python from
        echo    python.org instead of the ARM64 build. It runs under Windows emulation
        echo    and installs prebuilt wheels for everything - so ALL default tiles,
        echo    including Teams, work with no compiler needed. Then re-run setup.cmd.
        echo.
        echo    Alternative: keep ARM64 Python but install Rust ^(https://rustup.rs^)
        echo    and the Visual Studio C++ Build Tools, then re-run setup.cmd.
        echo.
        pause
    )
)

:: ── 2. Check Outlook ─────────────────────────────────────
echo [2/5] Checking Outlook...
tasklist /fi "imagename eq OUTLOOK.EXE" 2>nul | findstr /i "OUTLOOK.EXE" >nul
if errorlevel 1 (
    echo  WARNING: Outlook is not running. The Outlook tile requires desktop Outlook.
    echo           Start Outlook and re-run setup, or start it before launching Daily Hub.
) else (
    echo  OK: Outlook is running
)

:: ── 3. Check agency.exe (Teams) ──────────────────────────
echo [3/5] Checking agency.exe ^(Teams^)...
if exist "%APPDATA%\agency\CurrentVersion\agency.exe" (
    echo  OK: agency.exe found
) else (
    echo  WARNING: agency.exe not found at %%APPDATA%%\agency\CurrentVersion\
    echo           The Teams tile won't work without it.
    echo           Install WorkIQ / Copilot CLI to get agency.exe.
)

:: ── 4. Install Python dependencies ───────────────────────
echo [4/5] Installing Python dependencies...
if "%ERRORS%"=="1" (
    echo  SKIPPED: Python not available
) else (
    python -m pip install --quiet --upgrade pip 2>nul
    python -m pip install --quiet -r requirements.txt
    if errorlevel 1 (
        echo  ERROR: pip install failed. Check the output above.
        set "ERRORS=1"
    ) else (
        echo  OK: All dependencies installed
    )
)

:: ── 5. Configure .env ────────────────────────────────────
echo [5/5] Configuring environment...
if not exist ".env" (
    copy ".env.example" ".env" >nul
    echo  Created .env from template. Edit it to adjust polling intervals or port if needed.
) else (
    echo  OK: .env already exists
)

echo.
echo  ============================================
echo   Setup complete!
echo  ============================================
echo.
if "%ERRORS%"=="1" (
    echo  Some checks failed — fix the errors above and re-run setup.cmd
    echo.
    pause
    exit /b 1
)

echo  To start Daily Hub:
echo    - Double-click start-daily-hub.vbs  (runs hidden with auto-restart)
echo    - Or run: python main.py            (runs in this terminal)
echo.
echo  Then open http://localhost:5050 in your browser.
echo.

:: ── Optional: Add to Windows Startup ─────────────────────
set /p STARTUP="Add Daily Hub to Windows Startup so it runs on login? (Y/N): "
if /i "%STARTUP%"=="Y" (
    set "STARTUP_DIR=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup"
    set "VBS_PATH=%~dp0start-daily-hub.vbs"

    :: Create a shortcut in the Startup folder via temp VBS
    > "%TEMP%\create-shortcut.vbs" (
        echo Set oWS = WScript.CreateObject^("WScript.Shell"^)
        echo sLinkFile = "!STARTUP_DIR!\Daily Hub.lnk"
        echo Set oLink = oWS.CreateShortcut^(sLinkFile^)
        echo oLink.TargetPath = "wscript.exe"
        echo oLink.Arguments = """!VBS_PATH!"""
        echo oLink.WorkingDirectory = "%~dp0"
        echo oLink.Description = "Daily Hub - Personal Dashboard"
        echo oLink.Save
    )
    cscript //nologo "%TEMP%\create-shortcut.vbs"
    del "%TEMP%\create-shortcut.vbs"
    echo  Added to Startup! Daily Hub will start automatically on login.
) else (
    echo  Skipped. You can always run setup.cmd again to add it later.
)

echo.
pause
