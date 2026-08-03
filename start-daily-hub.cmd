@echo off
setlocal
cd /d "%~dp0"
set "DAILY_HUB_DATA_DIR=%USERPROFILE%\DailyHub\data"
node server.js
