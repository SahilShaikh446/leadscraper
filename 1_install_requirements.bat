@echo off
title SmartEdge Google Maps Lead Bot - Setup (Windows 7 / 10 / 11)
echo =====================================================================
echo   SMARTEDGE GOOGLE MAPS LEAD BOT - REQUIREMENTS INSTALLER (WIN 7)
echo =====================================================================
echo.

python --version >nul 2>&1
if %errorlevel% neq 0 (
    py --version >nul 2>&1
    if %errorlevel% neq 0 (
        echo [ERROR] Python was not found in PATH!
        echo Install Python 3.8.10 (for Windows 7) and check "Add Python to PATH".
        pause
        exit /b 1
    ) else (
        set PY_CMD=py
    )
) else (
    set PY_CMD=python
)

echo [OK] Using Python command: %PY_CMD%
%PY_CMD% --version
echo.
%PY_CMD% -m pip install --upgrade pip
%PY_CMD% -m pip install -r "%~dp0requirements.txt"

if %errorlevel% neq 0 (
    echo.
    echo [ERROR] Failed to install dependencies.
    pause
    exit /b 1
)

echo.
echo [INFO] Creating initial smartedge_leads.xlsx (dry-run check)...
%PY_CMD% "%~dp0main.py" --dry-run

echo.
echo =====================================================================
echo [SUCCESS] Setup complete!
echo  1. Open smartedge_leads.xlsx and edit the "Search_Queue" tab.
echo  2. Press F5 in VS Code (gmaps_lead_bot folder) OR run 2_run_bot.bat.
echo =====================================================================
pause
