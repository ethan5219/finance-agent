@echo off
setlocal
title Money HQ
cd /d "%~dp0"

set "PY="
py -3 --version >nul 2>&1 && set "PY=py -3"
if not defined PY (
  python --version >nul 2>&1 && set "PY=python"
)
if not defined PY (
  echo.
  echo   Python is not installed. Get it from https://www.python.org/downloads/
  echo   Tick "Add python.exe to PATH" during setup, then run this file again.
  echo.
  pause
  exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
  echo   First start: setting up. This happens once and takes a few minutes.
  %PY% -m venv .venv
  if errorlevel 1 goto failed
)

fc /b requirements.txt ".venv\installed.txt" >nul 2>&1
if errorlevel 1 (
  ".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -q -r requirements.txt
  if errorlevel 1 goto failed
  copy /y requirements.txt ".venv\installed.txt" >nul
)

".venv\Scripts\python.exe" webapp\app.py
echo.
echo   The site has stopped.
pause
exit /b 0

:failed
echo.
echo   Setup failed. Check your internet connection and run this file again.
pause
exit /b 1
