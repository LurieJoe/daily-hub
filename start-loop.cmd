@echo off
cd /d "%~dp0"

:loop
echo [%date% %time%] Starting Agent Hub... >> agent-hub.log
"C:\Users\jolurie\AppData\Local\Python\pythoncore-3.14-64\python.exe" main.py >> agent-hub.log 2>&1
echo [%date% %time%] Server exited, restarting in 10 seconds... >> agent-hub.log
ping -n 11 127.0.0.1 >nul 2>&1
goto loop
