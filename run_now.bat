@echo off
rem Run once now without sending mail; opens the report when finished
setlocal
cd /d "%~dp0"
chcp 65001 >nul
set PYTHONUTF8=1
if not exist ".venv\Scripts\python.exe" (
  echo [ERROR] Run setup_windows.bat first.
  pause
  exit /b 1
)
".venv\Scripts\python.exe" fsi_bid_collector.py %*
if exist fsi_report.html start "" fsi_report.html
pause
