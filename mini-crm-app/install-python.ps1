# Einmalige, automatische Python-Installation (laeuft nur beim ersten Start).
# Laedt den offiziellen Installer von python.org und installiert Python
# nur fuer den aktuellen Benutzer (keine Administratorrechte noetig).
$ErrorActionPreference = 'Stop'

$version = '3.12.7'
$installer = Join-Path $env:TEMP "python-$version-installer.exe"
$url = "https://www.python.org/ftp/python/$version/python-$version-amd64.exe"

Write-Host "Lade Python $version herunter ..."
Invoke-WebRequest -Uri $url -OutFile $installer -UseBasicParsing

Write-Host "Installiere Python (nur fuer dich, ohne Admin-Rechte) ..."
Start-Process -FilePath $installer -ArgumentList '/quiet InstallAllUsers=0 PrependPath=1 Include_test=0' -Wait

Remove-Item $installer -ErrorAction SilentlyContinue
Write-Host "Python wurde installiert."
