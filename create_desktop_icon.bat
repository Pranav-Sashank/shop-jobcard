@echo off
setlocal
set "APP_DIR=%~dp0"
if "%APP_DIR:~-1%"=="\" set "APP_DIR=%APP_DIR:~0,-1%"

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$ws = New-Object -ComObject WScript.Shell; " ^
  "$desktop = [Environment]::GetFolderPath('Desktop'); " ^
  "$lnkPath = Join-Path $desktop 'Lakshmi Sahasra Job Card.lnk'; " ^
  "$sc = $ws.CreateShortcut($lnkPath); " ^
  "$sc.TargetPath = Join-Path $env:SystemRoot 'System32\wscript.exe'; " ^
  "$sc.Arguments = '\"' + (Join-Path '%APP_DIR%' 'open_app.vbs') + '\"'; " ^
  "$sc.WorkingDirectory = '%APP_DIR%'; " ^
  "$sc.WindowStyle = 1; " ^
  "$sc.Description = 'Lakshmi Sahasra Tyre Zone - Job Card'; " ^
  "$sc.IconLocation = '%SystemRoot%\System32\shell32.dll,21'; " ^
  "$sc.Save(); " ^
  "Write-Host ('Created Desktop shortcut: ' + $lnkPath)"
pause
