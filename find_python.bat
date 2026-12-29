@echo off
rem Sets PY to a working Python 3.10 or newer. Used by Setup.bat and Start Dashboard.bat.
rem Running it is the real test: Windows has a fake python.exe that only opens the Microsoft Store.
set PY=
python -c "import sys; sys.exit(sys.version_info[1] not in range(10, 99))" >nul 2>&1
if not errorlevel 1 (
  set PY=python
  exit /b 0
)
for %%V in (314 313 312 311 310) do (
  if exist "%LOCALAPPDATA%\Programs\Python\Python%%V\python.exe" (
    set PY="%LOCALAPPDATA%\Programs\Python\Python%%V\python.exe"
    exit /b 0
  )
  if exist "%ProgramFiles%\Python%%V\python.exe" (
    set PY="%ProgramFiles%\Python%%V\python.exe"
    exit /b 0
  )
)
exit /b 1
