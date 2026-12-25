@echo off
chcp 65001 >nul
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo [ERROR] Virtual environment .venv not found in %~dp0
    echo Please create it first: python -m venv .venv ^&^& .venv\Scripts\pip install -r requirements.txt
    pause
    exit /b 1
)

echo Starting OMS Scheduler Web Dashboard...
".venv\Scripts\python.exe" web_ui.py
if errorlevel 1 (
    echo.
    echo Program exited with an error.
    pause
)
