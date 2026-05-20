@echo off
cd /d "%~dp0"
python -m weekly_report_app.app.cli %*
pause
