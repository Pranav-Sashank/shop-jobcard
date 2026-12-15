@echo off
setlocal
title Lakshmi Sahasra Tyre Zone - Shop Server

set "APP_DIR=%~dp0"
if not exist "%APP_DIR%run_shop.py" (
  if exist "D:\shop\run_shop.py" (
    set "APP_DIR=D:\shop\"
  ) else (
    echo [ERROR] Could not find run_shop.py in "%~dp0" or "D:\shop".
    echo Please place start_app.bat inside the shop folder alongside run_shop.py.
    pause
    exit /b 1
  )
)

cd /d "%APP_DIR%" || exit /b 1

:: Optional fast-forward update from GitHub when online (ignored if offline or no git)
if exist ".git" (
  where git >nul 2>&1
  if not errorlevel 1 (
    echo Checking for app updates...
    git pull --ff-only >nul 2>&1
  )
)

set "PY_CMD="
set "PY_ARG="
if exist "%LocalAppData%\Programs\Python\Python313\python.exe" set "PY_CMD=%LocalAppData%\Programs\Python\Python313\python.exe"
if not defined PY_CMD if exist "%LocalAppData%\Programs\Python\Python312\python.exe" set "PY_CMD=%LocalAppData%\Programs\Python\Python312\python.exe"
if not defined PY_CMD if exist "%LocalAppData%\Programs\Python\Python311\python.exe" set "PY_CMD=%LocalAppData%\Programs\Python\Python311\python.exe"
if not defined PY_CMD (
  where python >nul 2>&1
  if not errorlevel 1 set "PY_CMD=python"
)
if not defined PY_CMD (
  where py >nul 2>&1
  if not errorlevel 1 (
    set "PY_CMD=py"
    set "PY_ARG=-3"
  )
)
if not defined PY_CMD (
  echo [ERROR] Python 3 was not found on this computer.
  echo Please install Python 3.11+ from https://www.python.org/downloads/
  pause
  exit /b 1
)

"%PY_CMD%" %PY_ARG% -c "import fastapi, uvicorn, openpyxl, reportlab, pydantic, httpx" >nul 2>&1
if errorlevel 1 (
  echo Installing required Python packages...
  "%PY_CMD%" %PY_ARG% -m pip install -r requirements.txt
  if errorlevel 1 (
    echo [ERROR] Failed to install dependencies from requirements.txt.
    pause
    exit /b 1
  )
)

echo Starting Lakshmi Sahasra Tyre Zone server on http://127.0.0.1:8000/ ...
echo Keep this window open while using the app.
echo %DATE% %TIME% Starting shop > "%APP_DIR%shop-startup.log"
"%PY_CMD%" %PY_ARG% -u run_shop.py
set "EXIT_CODE=%ERRORLEVEL%"
echo Exit code %EXIT_CODE% >> "%APP_DIR%shop-startup.log"
if not "%EXIT_CODE%"=="0" pause
