@echo off
rem Smart Library - launcher for Windows (double-click to start)
cd /d "%~dp0"
title Smart Library

where py >nul 2>nul
if %errorlevel%==0 (set PY=py -3) else (set PY=python)

if not exist ".venv\Scripts\python.exe" (
    echo [Smart Library] Creating virtual environment ...
    %PY% -m venv .venv
    if errorlevel 1 (
        echo Python not found. Install Python 3.10+ from https://www.python.org
        pause
        exit /b 1
    )
)

echo [Smart Library] Checking libraries ...
".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -q -r requirements.txt
if errorlevel 1 (
    echo Could not install libraries. Check the internet connection.
    pause
    exit /b 1
)

".venv\Scripts\python.exe" app.py
pause
