# Erstellt eine Desktop-Verknuepfung "Mini-CRM.lnk" mit dem App-Icon.
$appDir = $PSScriptRoot
$pythonw = $null
foreach ($p in @("$env:LOCALAPPDATA\Programs\Python\Python312\pythonw.exe")) {
    if (Test-Path $p) { $pythonw = $p }
}
if (-not $pythonw) {
    $cmd = Get-Command python -ErrorAction SilentlyContinue
    if ($cmd -and $cmd.Source -notlike "*WindowsApps*") {
        $pythonw = $cmd.Source -replace 'python\.exe$', 'pythonw.exe'
    }
}
if (-not $pythonw) {
    $real = (& py -3 -c "import sys; print(sys.executable)" 2>$null)
    if ($real -and (Test-Path ($real -replace 'python\.exe$', 'pythonw.exe'))) {
        $pythonw = $real -replace 'python\.exe$', 'pythonw.exe'
    }
}
$ws = New-Object -ComObject WScript.Shell
$lnk = $ws.CreateShortcut([Environment]::GetFolderPath('Desktop') + '\Mini-CRM.lnk')
if ($pythonw -and (Test-Path $pythonw)) {
    $lnk.TargetPath = $pythonw
    $lnk.Arguments = "`"$appDir\crm_app.py`""
} else {
    $lnk.TargetPath = "$appDir\Mini-CRM-starten.bat"
}
$lnk.WorkingDirectory = $appDir
$lnk.IconLocation = "$appDir\icon.ico"
$lnk.WindowStyle = 1
$lnk.Save()
Write-Host "Desktop-Verknuepfung 'Mini-CRM.lnk' erstellt."
