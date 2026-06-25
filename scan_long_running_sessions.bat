@echo off
setlocal
cd /d "%~dp0"
py -m pip install -r requirements.txt
py scan_long_running_sessions.py %*
if errorlevel 1 exit /b %errorlevel%
