@echo off
setlocal EnableDelayedExpansion
chcp 65001 >nul
cd /d "%~dp0"
title Mini-CRM
set "LOG=%~dp0start-log.txt"
echo === Mini-CRM Start %date% %time% === > "%LOG%"

call :find_python
echo find_python Ergebnis: PYEXE=%PYEXE% >> "%LOG%"
if defined PYEXE goto have_python

echo [auto-install] kein Python gefunden, Installation startet >> "%LOG%"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install-python.ps1" >> "%LOG%" 2>&1
call :find_python
echo nach Installation: PYEXE=%PYEXE% >> "%LOG%"
if not defined PYEXE goto no_python
goto have_python

:no_python
echo FEHLER: Python konnte nicht installiert werden. Details in start-log.txt >> "%LOG%"
echo FEHLER: Python wurde nicht gefunden/installiert - siehe start-log.txt
echo Tipp: PC einmal neu starten und erneut versuchen.
pause
exit /b 1

:have_python
echo Python: %PYEXE% >> "%LOG%"
%PYEXE% -c "import win32com" >nul 2>>"%LOG%"
if errorlevel 1 (
    echo [auto-install] pywin32 wird installiert (einmalig)... >> "%LOG%"
    %PYEXE% -m pip install --user pywin32 >> "%LOG%" 2>&1
) else (
    %PYEXE% -m pip install --user -U pywin32 --quiet >> "%LOG%" 2>&1
)
if not exist "%USERPROFILE%\Desktop\Mini-CRM.lnk" (
    powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0make-shortcut.ps1" >> "%LOG%" 2>&1
)
%PYEXE% -c "import openpyxl" >nul 2>>"%LOG%"
if errorlevel 1 goto install_openpyxl
goto run_app

:install_openpyxl
echo openpyxl fehlt - wird installiert >> "%LOG%"
%PYEXE% -m pip install --user openpyxl >> "%LOG%" 2>&1

:run_app
echo Starte App... >> "%LOG%"
set "PYEXE_W="
if "%PYEXE%"=="py -3" (
    for /f "delims=" %%P in ('py -3 -c "import sys; print(sys.executable)" 2^>nul') do set "REALPY=%%P"
    if defined REALPY set "PYEXE_W=!REALPY:python.exe=pythonw.exe!"
) else (
    set "PYEXE_W=%PYEXE:python.exe=pythonw.exe%"
)
if not defined PYEXE_W set "PYEXE_W=%PYEXE%"
echo pythonw: %PYEXE_W% >> "%LOG%"
if exist "%PYEXE_W%" (
    "%PYEXE_W%" "%~dp0crm_app.py"
) else (
    %PYEXE% "%~dp0crm_app.py"
)
echo App beendet, Fehlercode %errorlevel% >> "%LOG%"
echo Fertig. Bei Problemen siehe start-log.txt im selben Ordner.
pause
exit /b 0

:find_python
set "PYEXE="
where py >nul 2>nul && py -3 -c "import sys" >nul 2>nul && set "PYEXE=py -3"
if defined PYEXE goto :eof
if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" set "PYEXE=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
if defined PYEXE goto :eof
for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*") do if exist "%%D\python.exe" set "PYEXE=%%D\python.exe"
if defined PYEXE goto :eof
where python >nul 2>nul && python -c "import sys; assert 'WindowsApps' not in sys.executable" >nul 2>nul && set "PYEXE=python"
goto :eof
