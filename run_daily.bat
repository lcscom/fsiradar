@echo off
rem Weekday job (skips weekends and Korean public holidays): collect bid notices and send the Gmail report (registered by setup_windows.bat)
setlocal
cd /d "%~dp0"
chcp 65001 >nul
set PYTHONUTF8=1
if not exist logs mkdir logs
for /f %%i in ('powershell -NoProfile -Command "Get-Date -Format yyyyMMdd"') do set "TODAY=%%i"
if not exist ".venv\Scripts\python.exe" (
  echo [ERROR] Run setup_windows.bat first.>> "logs\%TODAY%.log"
  exit /b 1
)
".venv\Scripts\python.exe" fsi_bid_collector.py --send-email --weekdays-only >> "logs\%TODAY%.log" 2>&1
set "RC=%ERRORLEVEL%"
rem keep 30 days of logs
forfiles /p logs /m *.log /d -30 /c "cmd /c del @path" >nul 2>&1
exit /b %RC%
