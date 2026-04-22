@echo off
setlocal
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Refresh-Dashboard-Data.ps1"
if errorlevel 1 (
  pause
  exit /b 1
)
start "" "%~dp0executive-time-allocation-dashboard.html"
