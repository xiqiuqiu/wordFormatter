@echo off
setlocal

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0UNINSTALL.ps1"

if errorlevel 1 (
  echo.
  echo Uninstall failed.
  pause
  exit /b 1
)

echo.
echo WordFormatter uninstall completed.
pause
