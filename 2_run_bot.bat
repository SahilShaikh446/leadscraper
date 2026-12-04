@echo off
title SmartEdge Google Maps Lead Bot
cd /d "%~dp0"

python --version >nul 2>&1
if %errorlevel% neq 0 (
    set PY_CMD=py
) else (
    set PY_CMD=python
)

%PY_CMD% main.py
echo.
pause
