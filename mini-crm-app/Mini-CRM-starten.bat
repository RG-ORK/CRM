@echo off
chcp 65001 >nul
cd /d "%~dp0"
title Mini-CRM

REM --- Python finden (PATH oder Standard-Installationspfad) ---
set "PYTHON="
where python >nul 2>nul && set "PYTHON=python"
if not defined PYTHON if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" set "PYTHON=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"

REM --- Beim ersten Start: Python automatisch installieren ---
if not defined PYTHON (
    echo.
    echo Python wird automatisch installiert (einmalig, ca. 1-2 Minuten)...
    echo.
    powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install-python.ps1"
    if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" (
        set "PYTHON=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
    ) else (
        echo FEHLER: Python konnte nicht installiert werden.
        pause
        exit /b 1
    )
)

REM --- openpyxl installieren, falls fehlt ---
"%PYTHON%" -c "import openpyxl" >nul 2>nul
if errorlevel 1 (
    echo Installiere benoetigte Bibliothek (openpyxl)...
    "%PYTHON%" -m pip install --user openpyxl
)

REM --- App starten ---
"%PYTHON%" "%~dp0crm_app.py"
pause
