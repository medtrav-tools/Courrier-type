# Mise à jour depuis GitHub : remplace le logiciel, ne touche jamais au dossier « local ».
$ErrorActionPreference = 'Stop'
$racine = Split-Path -Parent $PSScriptRoot
$url = 'https://github.com/medtrav-tools/Courrier-type/archive/refs/heads/main.zip'
$tmp = Join-Path $env:TEMP ('cmt_maj_' + [guid]::NewGuid().ToString('N'))
try {
    $avant = ''
    $fv = Join-Path $racine 'VERSION'
    if (Test-Path $fv) { $avant = (Get-Content $fv -Raw).Trim() }

    Write-Host 'Téléchargement de la dernière version...'
    New-Item -ItemType Directory -Path $tmp | Out-Null
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    Invoke-WebRequest -Uri $url -OutFile (Join-Path $tmp 'maj.zip') -UseBasicParsing
    Expand-Archive (Join-Path $tmp 'maj.zip') -DestinationPath $tmp -Force
    $src = Get-ChildItem $tmp -Directory | Where-Object { $_.Name -like 'courrier-type*' } | Select-Object -First 1
    if (-not $src) { throw 'Archive téléchargée inattendue.' }

    foreach ($d in @('scripts', 'modeles', 'motifs', 'donnees', 'medecins', 'reglages')) {
        $s = Join-Path $src.FullName $d
        if (Test-Path $s) {
            $cible = Join-Path $racine $d
            if (-not (Test-Path $cible)) { New-Item -ItemType Directory -Path $cible | Out-Null }
            Copy-Item (Join-Path $s '*') $cible -Recurse -Force
        }
    }
    foreach ($f in @('README.md', 'INSTALLER.cmd', 'METTRE A JOUR.cmd', 'VERSION')) {
        $s = Join-Path $src.FullName $f
        if (Test-Path $s) { Copy-Item $s (Join-Path $racine $f) -Force }
    }
    Get-ChildItem $racine -Recurse -File | Unblock-File -ErrorAction SilentlyContinue
    # Raccourcis à jour (une seule icône sur le Bureau, le reste dans le menu Démarrer)
    $inst = Join-Path $racine 'scripts\Installer.ps1'
    if (Test-Path $inst) { & $inst -Silencieux | Out-Null }

    $apres = ''
    if (Test-Path $fv) { $apres = (Get-Content $fv -Raw).Trim() }
    Write-Host ''
    if ($avant -and $avant -eq $apres) { Write-Host "Déjà à jour (version $apres)." -ForegroundColor Green }
    else { Write-Host "Mise à jour terminée : version $apres" -ForegroundColor Green }
    Write-Host 'Vos réglages (dossier « local ») n''ont pas été modifiés.'
}
catch {
    Write-Host "Mise à jour impossible : $($_.Exception.Message)" -ForegroundColor Red
    Write-Host 'Vérifiez la connexion internet, ou téléchargez le ZIP depuis la page GitHub.'
}
finally {
    if (Test-Path $tmp) { Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue }
}
