# Installation : une seule icône sur le Bureau (« Courrier MT », l'app de réglage) ;
# les autres raccourcis, dont Ctrl+Alt+M, Ctrl+Alt+A et Ctrl+Alt+O, sont rangés dans le menu Démarrer > Courrier MT.
param([switch]$Silencieux)
$ErrorActionPreference = 'Stop'
$racine = Split-Path -Parent $PSScriptRoot
try {
    Get-ChildItem $racine -Recurse -File | Unblock-File -ErrorAction SilentlyContinue

    $sh = New-Object -ComObject WScript.Shell
    $bureau = [Environment]::GetFolderPath('Desktop')
    $menu = Join-Path ([Environment]::GetFolderPath('Programs')) 'Courrier MT'
    New-Item -ItemType Directory -Path $menu -Force | Out-Null
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $icones = Join-Path $env:SystemRoot 'System32\shell32.dll'

    function New-Raccourci([string]$chemin, [string]$script, [string]$touches, [int]$icone, [string]$description) {
        $l = $sh.CreateShortcut($chemin)
        $l.TargetPath = $ps
        $l.Arguments = '-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "' + (Join-Path $PSScriptRoot $script) + '"'
        $l.WorkingDirectory = $PSScriptRoot
        if ($touches) { $l.Hotkey = $touches }
        $l.WindowStyle = 7
        $l.IconLocation = "$icones,$icone"
        $l.Description = $description
        $l.Save()
    }

    # Anciennes icônes du Bureau (versions précédentes) : remplacées par une seule
    foreach ($n in @('Courrier MT', 'Aptitude MT', 'Courrier MT - mise à jour', 'Courrier MT - réglage des zones', 'Courrier MT - réglages')) {
        $f = Join-Path $bureau "$n.lnk"
        if (Test-Path $f) { Remove-Item $f -Force }
    }

    # Menu Démarrer : les raccourcis clavier fonctionnent aussi depuis ce dossier
    New-Raccourci (Join-Path $menu 'Courrier au confrère.lnk') 'CourrierMT.ps1' 'CTRL+ALT+M' 156 'Courrier médical pré-rempli (Ctrl+Alt+M)'
    New-Raccourci (Join-Path $menu 'Attestation d''aptitude.lnk') 'Aptitude.ps1' 'CTRL+ALT+A' 144 'Attestation d''aptitude pré-remplie (Ctrl+Alt+A)'
    New-Raccourci (Join-Path $menu 'Bon d''examens complémentaires.lnk') 'Ordonnance.ps1' 'CTRL+ALT+O' 70 'Bon d''examens complémentaires pré-rempli (Ctrl+Alt+O)'
    New-Raccourci (Join-Path $menu 'Réglage des zones.lnk') 'Reglage-zones.ps1' '' 22 'Lecture de l''écran du logiciel'
    New-Raccourci (Join-Path $menu 'Courrier MT.lnk') 'Reglages.ps1' '' 316 'Mon profil, ma façon d''écrire, mes motifs'
    $m = $sh.CreateShortcut((Join-Path $menu 'Mise à jour.lnk'))
    $m.TargetPath = Join-Path $racine 'METTRE A JOUR.cmd'
    $m.WorkingDirectory = $racine
    $m.IconLocation = "$icones,238"
    $m.Save()

    # Bureau : une seule icône, l'app
    New-Raccourci (Join-Path $bureau 'Courrier MT.lnk') 'Reglages.ps1' '' 316 'Mon profil, ma façon d''écrire, mes motifs'

    Write-Host ''
    Write-Host 'Installation terminée.' -ForegroundColor Green
    Write-Host '  - Sur le Bureau : « Courrier MT », l''app de réglage.'
    Write-Host '  - Ctrl+Alt+M : courrier au confrère ; Ctrl+Alt+A : attestation d''aptitude ; Ctrl+Alt+O : bon d''examens.'
    Write-Host '  - Les autres raccourcis sont dans le menu Démarrer > Courrier MT.'
    if (-not $Silencieux) {
        Write-Host ''
        Write-Host 'L''app Courrier MT s''ouvre (de préférence avec le logiciel ouvert sur un dossier salarié).'
        Start-Process $ps -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-WindowStyle', 'Hidden', '-File', ('"' + (Join-Path $PSScriptRoot 'Reglages.ps1') + '"'))
    }
}
catch {
    Write-Host "Erreur : $($_.Exception.Message)" -ForegroundColor Red
}
