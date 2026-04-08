@echo off
setlocal

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0INSTALL_AND_LAUNCH.ps1"

if errorlevel 1 (
  echo.
  echo Installation failed.
  pause
  exit /b 1
)

echo.
echo WordFormatter install and launch completed.
pause
