@echo off
chcp 65001 >nul
title Cong Phat hanh Phieu luong - Tran Le
cd /d "%~dp0"

if exist ".venv\Scripts\pythonw.exe" (
    start "" ".venv\Scripts\pythonw.exe" launcher.py
    exit /b 0
)
if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" launcher.py
    goto :check_err
)
if exist "venv\Scripts\pythonw.exe" (
    start "" "venv\Scripts\pythonw.exe" launcher.py
    exit /b 0
)
if exist "venv\Scripts\python.exe" (
    "venv\Scripts\python.exe" launcher.py
    goto :check_err
)
where pythonw >nul 2>nul
if not errorlevel 1 (
    start "" pythonw launcher.py
    exit /b 0
)
python launcher.py

:check_err
if errorlevel 1 (
    echo.
    echo [LOI] Khong khoi dong duoc ung dung. Kiem tra Python va chay: pip install -r requirements.txt
    pause
)
