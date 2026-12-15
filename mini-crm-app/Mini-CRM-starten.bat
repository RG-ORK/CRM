@echo off
chcp 65001 >nul
cd /d "%~dp0"
title Mini-CRM
set "LOG=%~dp0start-log.txt"
echo === Mini-CRM Start %date% %time% === > "%LOG%"

call :find_python
echo find_python Ergebnis: PYEXE=%PYEXE% >> "%LOG%"
if not defined PYEXE (
    echo Python nicht gefunden - automatische Installation (einmalig)...
    echo [auto-install] >> "%LOG%"
    powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install-python.ps1" >> "%LOG%" 2>&1
    call :find_python
)
if not defined PYEXE (
    echo FEHLER: Python konnte nicht gefunden/installiert werden. Details: start-log.txt
    echo FEHLER: kein Python gefunden >> "%LOG%"
    pause
    exit /b 1
)
echo Python: %PYEXE% >> "%LOG%"

%PYEXE% -c "import openpyxl" >nul 2>>"%LOG%"
if errorlevel 1 (
    echo Bibliothek openpyxl wird installiert...
    %PYEXE% -m pip install --user openpyxl >> "%LOG%" 2>&1
)

echo Starte App... >> "%LOG%"
%PYEXE% "%~dp0crm_app.py"
echo App beendet, Fehlercode %errorlevel% >> "%LOG%"
echo.
echo Fertig. Falls etwas schiefging: im selben Ordner liegt die Datei start-log.txt.
pause
exit /b 0

:find_python
set "PYEXE="
where py >nul 2>nul && py -3 -c "import sys" >nul 2>nul && set "PYEXE=py -3"
if not defined PYEXE if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" set "PYEXE=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
if not defined PYEXE for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*") do if exist "%%D\python.exe" set "PYEXE=%%D\python.exe"
if not defined PYEXE where python >nul 2>nul && python -c "import sys; assert 'WindowsApps' not in sys.executable" >nul 2>nul && set "PYEXE=python"
goto :eof
