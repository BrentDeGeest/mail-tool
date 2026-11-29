@echo off
rem Double-click to review your "Review - Uncertain" mails. Close this window to stop.
cd /d "%~dp0"
start "" http://localhost:8765
python swipe_server.py
pause
