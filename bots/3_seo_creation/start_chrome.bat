@echo off
rem Opens a Chrome profile stored inside this project. Sign in to claude.ai once in this window.
cd /d "%~dp0"
set "PROFILE=%~dp0..\..\browser_profiles\claude"
if not exist "%PROFILE%" mkdir "%PROFILE%"
set "CHROME=%ProgramFiles%\Google\Chrome\Application\chrome.exe"
if not exist "%CHROME%" set "CHROME=%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe"
if not exist "%CHROME%" set "CHROME=%LocalAppData%\Google\Chrome\Application\chrome.exe"
if not exist "%CHROME%" (
  echo Google Chrome was not found. Install Chrome, then run this file again.
  pause
  exit /b 1
)
start "" "%CHROME%" --remote-debugging-port=9222 --user-data-dir="%PROFILE%" https://claude.ai
