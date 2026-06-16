@echo off
title Qenani Fiscal Newsroom V5
cd /d "%~dp0"

echo ============================================================
echo   Qenani Fiscal Newsroom V5
echo   Multi-user + subscriptions + token vault + reports
echo ============================================================
echo.

where python >nul 2>nul
if errorlevel 1 (
    echo [GABIM] Python nuk u gjet ne kompjuter.
    echo Instalo Python 3.11+ dhe bej check "Add Python to PATH".
    pause
    exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
    echo [1/4] Po krijoj virtual environment...
    python -m venv .venv
)

echo [2/4] Po instaloj paketat...
".venv\Scripts\python.exe" -m pip install --upgrade pip
".venv\Scripts\pip.exe" install -r requirements.txt

echo [3/4] Po hap browser-in...
start "" http://127.0.0.1:5050

echo [4/4] Po nis serverin lokal...
echo MOS E MBYLL KETE DRITARE.
".venv\Scripts\python.exe" server.py

pause
