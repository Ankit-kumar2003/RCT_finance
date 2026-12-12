@echo off
title RCT Payment Order Automation
cd /d "%~dp0"
echo Starting RCT Payment Order Automation Server...
echo Opening http://127.0.0.1:8000 in your browser...
start "" http://127.0.0.1:8000
python -m uvicorn app.main:app --host 127.0.0.1 --port 8000
pause
