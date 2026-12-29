@echo off
cd /d "%~dp0"
title Final Bot setup
set PYTHONUTF8=1

call "%~dp0find_python.bat"
if not errorlevel 1 goto have_python

echo Python is needed first. Setup will install Python 3.12 from python.org using winget.
echo Press any key to install it, or close this window to stop.
pause >nul
winget install -e --id Python.Python.3.12 --source winget --scope user --accept-package-agreements --accept-source-agreements
call "%~dp0find_python.bat"
if not errorlevel 1 goto have_python
echo.
echo Python could not be installed automatically. The download page will open now.
echo Install Python, tick "Add python.exe to PATH", then run Setup again.
start "" https://www.python.org/downloads/windows/
pause
exit /b 1

:have_python
%PY% setup_paths.py %*
if errorlevel 1 (
  pause
  exit /b 1
)
if not "%~1"=="" exit /b 0

rem Claude Code may have been installed a moment ago, and this window still has the old PATH.
set "PATH=%PATH%;%LOCALAPPDATA%\Microsoft\WinGet\Links"
for /d %%D in ("%LOCALAPPDATA%\Microsoft\WinGet\Packages\Anthropic.ClaudeCode*") do set "CLAUDE_DIR=%%~D"
if defined CLAUDE_DIR set "PATH=%PATH%;%CLAUDE_DIR%"

echo.
echo Starting the dashboard at http://localhost:8000
echo Closing this window stops the dashboard. Next time use "Start Dashboard.bat".
%PY% dashboard\app.py
pause
