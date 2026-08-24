@echo off
cd /d "%~dp0"

REM --- Resolve a REAL Python interpreter ---
REM The bare `python` on PATH is the WindowsApps app-execution alias, which
REM fails silently when launched from a hidden/non-interactive watchdog
REM (VBS / Start-Process). Prefer the real interpreter, then the py launcher,
REM then fall back to the alias only as a last resort.
set "PY="
if exist "%LOCALAPPDATA%\Python\pythoncore-3.14-64\python.exe" set "PY=%LOCALAPPDATA%\Python\pythoncore-3.14-64\python.exe"
if not defined PY (
    where py >nul 2>&1 && set "PY=py -3.14"
)
if not defined PY set "PY=python"

echo [%date% %time%] Watchdog starting with interpreter: %PY% >> daily-hub.log

:loop
echo [%date% %time%] Starting Daily Hub... >> daily-hub.log
%PY% main.py >> daily-hub.log 2>&1
echo [%date% %time%] Server exited (code %errorlevel%), restarting in 10 seconds... >> daily-hub.log
ping -n 11 127.0.0.1 >nul 2>&1
goto loop
