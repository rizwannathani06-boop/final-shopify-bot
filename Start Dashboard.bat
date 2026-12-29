@echo off
cd /d "%~dp0"
title AU Shopify Automation Dashboard
set PYTHONUTF8=1
call "%~dp0find_python.bat"
if errorlevel 1 (
  echo Python was not found. Run Setup.bat first.
  pause
  exit /b 1
)
%PY% -c "import fastapi, uvicorn, multipart, certifi" 2>nul || %PY% -m pip install -r requirements.txt
echo The dashboard is running at http://localhost:8000
echo Closing this window stops the dashboard and any bots that are running.
%PY% dashboard\app.py
pause
