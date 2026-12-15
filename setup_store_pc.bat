@echo off
setlocal
title Lakshmi Sahasra Tyre Zone - Store PC Setup

set "APP_DIR=%~dp0"
if "%APP_DIR:~-1%"=="\" set "APP_DIR=%APP_DIR:~0,-1%"
cd /d "%APP_DIR%" || exit /b 1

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
if not defined PY_CMD (
  echo [ERROR] Python 3 was not found. Install Python 3.11+ with "Add python.exe to PATH" checked.
  pause
  exit /b 1
)
if not defined PYW_CMD set "PYW_CMD=%PY_CMD%"

echo [1/4] Checking Python packages...
"%PY_CMD%" -c "import fastapi, uvicorn, openpyxl, reportlab, pydantic, httpx" >nul 2>&1
if errorlevel 1 (
  echo Installing required packages from requirements.txt...
  "%PY_CMD%" -m pip install -r requirements.txt
  if errorlevel 1 (
    echo [ERROR] Package install failed.
    pause
    exit /b 1
  )
)

echo [2/4] Registering silent background server at Windows logon...
schtasks /End /TN "LakshmiSahasraJobCard" >nul 2>&1
schtasks /Create /F /SC ONLOGON /TN "LakshmiSahasraJobCard" /TR "\"%PYW_CMD%\" \"%APP_DIR%\run_shop.py\" --bg" >nul 2>&1
if errorlevel 1 (
  echo [WARN] Could not register Scheduled Task; Desktop icon will start the silent server on first click.
) else (
  echo [3/4] Starting background server now...
  schtasks /Run /TN "LakshmiSahasraJobCard" >nul 2>&1
)

echo [4/4] Checking Desktop shortcut...
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$ws = New-Object -ComObject WScript.Shell; " ^
  "$desktop = [Environment]::GetFolderPath('Desktop'); " ^
  "$lnkPath = Join-Path $desktop 'Lakshmi Sahasra Job Card.lnk'; " ^
  "if (Test-Path $lnkPath) { Write-Host 'Keeping existing Desktop shortcut:' $lnkPath } else { " ^
  "$sc = $ws.CreateShortcut($lnkPath); " ^
  "$sc.TargetPath = Join-Path $env:SystemRoot 'System32\wscript.exe'; " ^
  "$sc.Arguments = '\"' + (Join-Path '%APP_DIR%' 'open_app.vbs') + '\"'; " ^
  "$sc.WorkingDirectory = '%APP_DIR%'; " ^
  "$sc.WindowStyle = 1; " ^
  "$sc.Description = 'Lakshmi Sahasra Tyre Zone - Job Card'; " ^
  "$sc.IconLocation = '%SystemRoot%\System32\shell32.dll,21'; " ^
  "$sc.Save(); " ^
  "Write-Host 'Created Desktop shortcut:' $lnkPath }"

echo.
echo Setup complete! Double-click "Lakshmi Sahasra Job Card" on the Desktop.
pause
