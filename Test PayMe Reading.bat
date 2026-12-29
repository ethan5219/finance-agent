@echo off
title PayMe reading test
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo   Run "Start Finance Site.bat" once first.
  pause
  exit /b 1
)
set PYTHONUTF8=1
".venv\Scripts\python.exe" webapp\test_payme.py
echo.
pause
