@echo off
rem Mini-CRM aktualisieren OHNE die Datendatei zu ueberschreiben.
rem Voraussetzung: Neuer ZIP-Inhalt wurde in einen Ordner entpackt (z. B. Downloads\CRM-neu\mini-crm-app).
rem Aufruf:  Mini-CRM-update.bat "Pfad\zum\neuen\mini-crm-app"
set "SRC=%~1"
if "%SRC%"=="" (
    echo Aufruf: Mini-CRM-update.bat "Pfad zum neuen mini-crm-app-Ordner"
    pause
    exit /b 1
)
set "DST=%~dp0"
echo Kopiere Programmdateien von %SRC% nach %DST% (xlsx bleibt erhalten) ...
for %%F in (crm_app.py crm_core.py feldconfig.json legende.txt tagregeln.txt outlook-konten.txt Mini-CRM-starten.bat Mini-CRM-update.bat icon.ico install-python.ps1 make-shortcut.ps1 README.md) do (
    if exist "%SRC%\%%F" copy /Y "%SRC%\%%F" "%DST%%%F" >nul
)
rem Datendatei nur uebernehmen, wenn lokal noch keine existiert (sonst: alte Datei behalten, neue Spalten legt die App automatisch an)
if not exist "%DST%pr-kontakte-off-road-kids-mini-crm-aus-dem-posteingang.xlsx" (
    if exist "%SRC%\pr-kontakte-off-road-kids-mini-crm-aus-dem-posteingang.xlsx" (
        copy /Y "%SRC%\pr-kontakte-off-road-kids-mini-crm-aus-dem-posteingang.xlsx" "%DST%pr-kontakte-off-road-kids-mini-crm-aus-dem-posteingang.xlsx" >nul
        echo Hinweis: keine lokale Datendatei gefunden – mitgelieferte Datei uebernommen.
    )
)
echo Fertig. Daten-Datei %DST%pr-kontakte-off-road-kids-mini-crm-aus-dem-posteingang.xlsx wurde NICHT angefasst.
pause
