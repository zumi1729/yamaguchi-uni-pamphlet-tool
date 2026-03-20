@echo off
setlocal
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0run_webapp.ps1"
if errorlevel 1 (
  echo.
  echo Launch failed.
  pause
)
