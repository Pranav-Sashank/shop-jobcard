@echo off
setlocal
title Lakshmi Sahasra Tyre Zone - Update App

set "APP_DIR=%~dp0"
if "%APP_DIR:~-1%"=="\" set "APP_DIR=%APP_DIR:~0,-1%"
cd /d "%APP_DIR%" || exit /b 1

echo [1/4] Stopping running app server...
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$procs = Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -like '*run_shop.py*' }; " ^
  "foreach ($p in $procs) { Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue }"

if exist ".git" (
  echo [2/4] Pulling latest updates from GitHub...
  git pull --ff-only
  if errorlevel 1 (
    echo [WARN] git pull failed. Check internet connection or git status.
  )
)

set "PY_CMD="
set "PYW_CMD="
for %%V in (313 312 311) do (
  if not defined PY_CMD if exist "%LocalAppData%\Programs\Python\Python%%V\python.exe" (
    set "PY_CMD=%LocalAppData%\Programs\Python\Python%%V\python.exe"
    set "PYW_CMD=%LocalAppData%\Programs\Python\Python%%V\pythonw.exe"
  )
)
if not defined PY_CMD (
  for /f "delims=" %%P in ('where python 2^>nul') do if not defined PY_CMD set "PY_CMD=%%P"
)
if not defined PYW_CMD (
  for /f "delims=" %%W in ('where pythonw 2^>nul') do if not defined PYW_CMD set "PYW_CMD=%%W"
)
if not defined PYW_CMD set "PYW_CMD=%PY_CMD%"

echo [3/4] Checking Python dependencies...
"%PY_CMD%" -m pip install -r requirements.txt >nul 2>&1

echo [4/4] Restarting silent background server...
schtasks /Run /TN "LakshmiSahasraJobCard" >nul 2>&1
if errorlevel 1 (
  start "" "%PYW_CMD%" "%APP_DIR%\run_shop.py" --bg
)

echo Update complete!
pause
