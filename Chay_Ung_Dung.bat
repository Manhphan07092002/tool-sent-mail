@echo off
chcp 65001 >nul
title Cong Phat hanh Phieu luong - Tran Le
cd /d "%~dp0"

set "PY_CMD=python"
if exist ".venv\Scripts\python.exe" (
    set "PY_CMD=.venv\Scripts\python.exe"
) else if exist "venv\Scripts\python.exe" (
    set "PY_CMD=venv\Scripts\python.exe"
)

"%PY_CMD%" launcher.py
if errorlevel 1 (
    echo.
    echo [LOI] Khong khoi dong duoc ung dung. Kiem tra Python va chay: pip install -r requirements.txt
    pause
)
