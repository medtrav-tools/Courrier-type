# Installation : débloque les fichiers et crée le raccourci Ctrl+Alt+M sur le Bureau.
$ErrorActionPreference = 'Stop'
$racine = Split-Path -Parent $PSScriptRoot
try {
    Get-ChildItem $racine -Recurse -File | Unblock-File -ErrorAction SilentlyContinue

    $sh = New-Object -ComObject WScript.Shell
    $bureau = [Environment]::GetFolderPath('Desktop')
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'

    $lnk = $sh.CreateShortcut((Join-Path $bureau 'Courrier MT.lnk'))
    $lnk.TargetPath = $ps
    $lnk.Arguments = '-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "' + (Join-Path $PSScriptRoot 'CourrierMT.ps1') + '"'
    $lnk.WorkingDirectory = $PSScriptRoot
    $lnk.Hotkey = 'CTRL+ALT+M'
    $lnk.WindowStyle = 7
    $lnk.IconLocation = (Join-Path $env:SystemRoot 'System32\shell32.dll') + ',156'
    $lnk.Description = 'Courrier médical pré-rempli (Ctrl+Alt+M)'
    $lnk.Save()

    $lnk3 = $sh.CreateShortcut((Join-Path $bureau 'Aptitude MT.lnk'))
    $lnk3.TargetPath = $ps
    $lnk3.Arguments = '-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "' + (Join-Path $PSScriptRoot 'Aptitude.ps1') + '"'
    $lnk3.WorkingDirectory = $PSScriptRoot
    $lnk3.Hotkey = 'CTRL+ALT+A'
    $lnk3.WindowStyle = 7
    $lnk3.IconLocation = (Join-Path $env:SystemRoot 'System32\shell32.dll') + ',144'
    $lnk3.Description = 'Attestation d''aptitude pré-remplie (Ctrl+Alt+A)'
    $lnk3.Save()

    $lnk4 = $sh.CreateShortcut((Join-Path $bureau 'Courrier MT - mise à jour.lnk'))
    $lnk4.TargetPath = Join-Path $racine 'METTRE A JOUR.cmd'
    $lnk4.WorkingDirectory = $racine
    $lnk4.IconLocation = (Join-Path $env:SystemRoot 'System32\shell32.dll') + ',238'
    $lnk4.Save()

    $lnk2 = $sh.CreateShortcut((Join-Path $bureau 'Courrier MT - réglage des zones.lnk'))
    $lnk2.TargetPath = $ps
    $lnk2.Arguments = '-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "' + (Join-Path $PSScriptRoot 'Reglage-zones.ps1') + '"'
    $lnk2.WorkingDirectory = $PSScriptRoot
    $lnk2.WindowStyle = 7
    $lnk2.IconLocation = (Join-Path $env:SystemRoot 'System32\shell32.dll') + ',22'
    $lnk2.Save()

    Write-Host ''
    Write-Host 'Installation terminée.' -ForegroundColor Green
    Write-Host 'Quatre raccourcis ont été créés sur le Bureau :'
    Write-Host '  - « Courrier MT » : se lance aussi avec Ctrl+Alt+M'
    Write-Host '  - « Aptitude MT » : se lance aussi avec Ctrl+Alt+A'
    Write-Host '  - « Courrier MT - réglage des zones » : à lancer une première fois'
    Write-Host '  - « Courrier MT - mise à jour » : télécharge la dernière version depuis internet'
    Write-Host ''
    $loc = Join-Path $racine 'local\medecins'
    if (-not (Test-Path $loc)) {
        New-Item -ItemType Directory -Path $loc -Force | Out-Null
        Copy-Item (Join-Path $racine 'medecins\exemple.json') (Join-Path $loc 'exemple.json')
    }
    Write-Host "Réglages personnels et signature (PNG) : $loc"
    Write-Host 'Renommez exemple.json avec votre nom tel qu''il apparaît après « User = » dans le logiciel.'
}
catch {
    Write-Host "Erreur : $($_.Exception.Message)" -ForegroundColor Red
}
