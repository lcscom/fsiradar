@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul
set PYTHONUTF8=1
title FSIRadar setup

set "PY="
where py >nul 2>&1
if not errorlevel 1 set "PY=py -3"
if not defined PY (
  where python >nul 2>&1
  if not errorlevel 1 set "PY=python"
)
if not defined PY (
  echo [ERROR] Python 3.10+ is not installed.
  echo         Install it from https://www.python.org/downloads/windows/
  echo         ^(check "Add python.exe to PATH"^), then run this file again.
  pause
  exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
  echo [1/3] Creating virtual environment...
  %PY% -m venv .venv
  if errorlevel 1 goto :fail
)

echo [2/3] Installing packages...
".venv\Scripts\python.exe" -m pip install --upgrade pip --quiet
".venv\Scripts\python.exe" -m pip install -r requirements.txt --quiet
if errorlevel 1 goto :fail

echo [3/3] Mail and schedule setup...
".venv\Scripts\python.exe" setup_windows.py
if errorlevel 1 goto :fail

echo.
echo Done. To change settings later, run setup_windows.bat again.
pause
exit /b 0

:fail
echo.
echo [ERROR] Setup failed. Check the messages above.
pause
exit /b 1
