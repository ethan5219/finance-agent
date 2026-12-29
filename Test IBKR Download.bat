@echo off
title IBKR download test
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo   Run "Start Finance Site.bat" once first.
  pause
  exit /b 1
)
set PYTHONUTF8=1
".venv\Scripts\python.exe" webapp\ibkr.py
echo.
pause
