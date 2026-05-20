@echo off
cd /d "%~dp0"
python -m uvicorn weekly_report_app.app.api:app --host 0.0.0.0 --port 8000
pause
