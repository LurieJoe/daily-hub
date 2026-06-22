@echo off
cd /d "%~dp0"

:loop
echo [%date% %time%] Starting Daily Hub... >> daily-hub.log
python main.py >> daily-hub.log 2>&1
echo [%date% %time%] Server exited, restarting in 10 seconds... >> daily-hub.log
ping -n 11 127.0.0.1 >nul 2>&1
goto loop
