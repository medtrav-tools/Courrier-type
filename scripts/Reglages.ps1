# Assistant de réglage (première installation, puis « Mes réglages »).
# L'app s'ouvre dans sa propre fenêtre (Edge en mode application, sans barre d'adresse), servie par ce
# script sur le poste lui-même (localhost) : rien n'est envoyé sur internet. Le script s'arrête peu après la fermeture.
# -Motif <nom> : ouvre directement les cases « Ce que je cherche » de ce courrier (bouton de Ctrl+Alt+M).
param([string]$Motif = '')

. (Join-Path $PSScriptRoot 'commun.ps1')
$ErrorActionPreference = 'Stop'

$DossierProfils = Join-Path $DossierLocal 'medecins'
$Page = Join-Path $Racine 'reglages\index.html'
$Jeton = [guid]::NewGuid().ToString('N')

function Get-NomFichier([string]$id) { return (($id -replace '[\\/:*?"<>|]', '').Trim()) }

# Nom du médecin affiché dans la barre de titre du logiciel (« User = Prénom NOM [ … ] »)
function Get-IdDetecte {
    try {
        $fen = Find-FenetreLogiciel
        if ($fen -and $fen.Titre -match 'User\s*=\s*([^\[\]]+?)\s*\[') { return $Matches[1].Trim() }
    } catch { }
    return ''
}

function Get-Profils { return @(Get-ChildItem $DossierProfils -Filter *.json -ErrorAction SilentlyContinue | Where-Object { $_.BaseName -ne 'exemple' }) }

function Get-ImageEnData([string]$chemin) {
    if (-not $chemin -or -not (Test-Path $chemin)) { return $null }
    $type = if ($chemin -match '\.jpe?g$') { 'image/jpeg' } else { 'image/png' }
    return "data:$type;base64," + [Convert]::ToBase64String([IO.File]::ReadAllBytes($chemin))
}

function Get-Etat {
    $id = Get-IdDetecte
    $detecte = [bool]$id
    $profils = Get-Profils
    if (-not $id -and $profils.Count -eq 1) { $id = $profils[0].BaseName }
    $med = $null
    if ($id) {
        $f = Join-Path $DossierProfils ((Get-NomFichier $id) + '.json')
        if (Test-Path $f) { $med = Read-Json $f }
    }
    $p = [ordered]@{
        nom_entete = $(if ($id) { "Dr $id" } else { '' }); fonction = 'Médecin du travail'; service = 'SISTRA — Papeete'
        tel = ''; mail = ''; lieu = ''; nom_signature = $(if ($id) { "Dr $id" } else { '' }); rpps = ''; dossier_courriers = ''
        prenom = ''; nom = ''
    }
    foreach ($k in @($p.Keys)) { if ((Test-Propriete $med $k) -and $null -ne $med.$k) { $p[$k] = [string]$med.$k } }
    # Ancien libellé par défaut : remplacé par celui du service
    if ($p.service -eq 'Service de santé au travail') { $p.service = 'SISTRA — Papeete' }
    $sig = $null
    if ((Test-Propriete $med 'signature') -and $med.signature) { $sig = Get-ImageEnData (Join-Path $DossierProfils $med.signature) }
    $motifs = Get-ListeMotifs
    $masques = @()
    if (Test-Propriete $med 'motifs_masques') { $masques = @($med.motifs_masques) }
    $style = $null
    if (Test-Propriete $med 'style') { $style = $med.style }
    return [ordered]@{
        id = $id; detecte = $detecte; existant = [bool]$med
        profil = $p; signature = $sig
        style = $style
        motifs_masques = $masques
        blocs = @((Read-Json $FichierStyle).blocs)
        motifs = $motifs
        zones = (Test-Path $FichierZones)
        entete = (Get-EntetePerso)
    }
}

# Charge le profil (ou en crée un) en gardant les réglages que la page ne connaît pas (cachet, dossier des aptitudes…)
function Get-Profil([string]$id) {
    $f = Join-Path $DossierProfils ((Get-NomFichier $id) + '.json')
    if (Test-Path $f) { return @{ Fichier = $f; Med = (Read-Json $f) } }
    $base = Join-Path $Racine 'medecins\exemple.json'
    $med = if (Test-Path $base) { Read-Json $base } else { [pscustomobject]@{} }
    return @{ Fichier = $f; Med = $med }
}
function Set-Valeur($o, [string]$nom, $valeur) { $o | Add-Member -NotePropertyName $nom -NotePropertyValue $valeur -Force }

# Le fichier exemple copié à l'installation ferait passer le mauvais profil : on le retire une fois le vrai créé
function Remove-ExempleLocal {
    $ex = Join-Path $DossierProfils 'exemple.json'
    if ((Test-Path $ex) -and ((Read-Json $ex).nom_entete -eq 'Dr Prénom NOM')) { Remove-Item $ex -Force }
}

function Save-Reglages($d) {
    $id = Get-NomFichier ([string]$d.id)
    if (-not $id) { throw 'Le nom affiché dans le logiciel est obligatoire.' }
    $pr = Get-Profil $id
    foreach ($k in @('prenom', 'nom', 'nom_entete', 'fonction', 'service', 'tel', 'mail', 'lieu', 'nom_signature', 'rpps', 'dossier_courriers')) {
        if (Test-Propriete $d.profil $k) { Set-Valeur $pr.Med $k ([string]$d.profil.$k) }
    }
    if (Test-Propriete $d 'style') { Set-Valeur $pr.Med 'style' $d.style }
    if (Test-Propriete $d 'motifs_masques') { Set-Valeur $pr.Med 'motifs_masques' @($d.motifs_masques) }
    Save-Json $pr.Fichier $pr.Med
    Remove-ExempleLocal
}

function Save-Signature($d) {
    $id = Get-NomFichier ([string]$d.id)
    if (-not $id) { throw 'Indique d''abord ton nom affiché dans le logiciel.' }
    if ([string]$d.data -notmatch '^data:image/(png|jpeg);base64,(.+)$') { throw 'Image non reconnue (PNG ou JPEG attendu).' }
    $ext = if ($Matches[1] -eq 'jpeg') { 'jpg' } else { 'png' }
    $nomImage = "$($id)_signature.$ext"
    New-Item -ItemType Directory -Path $DossierProfils -Force | Out-Null
    [IO.File]::WriteAllBytes((Join-Path $DossierProfils $nomImage), [Convert]::FromBase64String($Matches[2]))
    $pr = Get-Profil $id
    Set-Valeur $pr.Med 'signature' $nomImage
    Save-Json $pr.Fichier $pr.Med
    Remove-ExempleLocal
}

# Papier à en-tête : un .dotx ou .docx dont on garde l'en-tête, le pied de page et la police
function Save-Entete($ctx) {
    $ms = New-Object IO.MemoryStream
    $ctx.Request.InputStream.CopyTo($ms)
    $octets = $ms.ToArray()
    if ($octets.Length -lt 4 -or $octets[0] -ne 0x50 -or $octets[1] -ne 0x4B) { throw 'Fichier Word (.docx ou .dotx) attendu.' }
    $d = Join-Path $DossierLocal 'modeles'
    New-Item -ItemType Directory -Path $d -Force | Out-Null
    [IO.File]::WriteAllBytes((Join-Path $d 'Courrier.dotx'), $octets)
}
function Get-EntetePerso { return (Test-Path (Join-Path $DossierLocal 'modeles\Courrier.dotx')) }

# ---------- Courriers types ----------
function Get-ListeMotifs {
    # La virgule garde un tableau même avec un seul courrier (sinon PowerShell le déballe)
    return ,@(Get-Motifs | ForEach-Object {
        $texte = [IO.File]::ReadAllText($_.FullName, [Text.Encoding]::UTF8)
        $objet = if ($texte -match '^\s*Objet\s*:\s*(.*)') { $Matches[1].Trim() } else { '' }
        [ordered]@{ nom = $_.BaseName; objet = $objet; texte = ($texte -replace "`r", ''); source = $_.Source }
    })
}
function Test-NomMotif([string]$nom) {
    $nom = $nom.Trim()
    if (-not $nom) { throw 'Donne un nom au courrier.' }
    if ($nom -match '[\\/:*?"<>|]') { throw 'Le nom ne peut pas contenir \ / : * ? " < > |' }
    return $nom
}
function Save-Motif($d) {
    $nom = Test-NomMotif ([string]$d.nom)
    New-Item -ItemType Directory -Path $DossierMotifsPerso -Force | Out-Null
    $ancien = [string]$d.ancien
    if ([string]$d.nouveau -eq 'oui' -and (@(Get-Motifs) | Where-Object { $_.BaseName -eq $nom })) { throw "Un courrier « $nom » existe déjà." }
    # Renommage d'un courrier personnel : l'ancien fichier disparaît
    if ($ancien -and $ancien -ne $nom) {
        if (@(Get-Motifs) | Where-Object { $_.BaseName -eq $nom }) { throw "Un courrier « $nom » existe déjà." }
        $f = Join-Path $DossierMotifsPerso "$ancien.txt"
        if ((Test-Path $f) -and -not (Test-Path (Join-Path $DossierMotifs "$ancien.txt"))) { Remove-Item $f -Force }
    }
    $texte = ([string]$d.texte) -replace "`r", '' -replace "`n", "`r`n"
    [IO.File]::WriteAllText((Join-Path $DossierMotifsPerso "$nom.txt"), $texte, (New-Object Text.UTF8Encoding $true))
}
# Supprime la version personnelle (pour un courrier commun modifié : retour à la version commune)
function Remove-Motif($d) {
    $nom = Test-NomMotif ([string]$d.nom)
    $f = Join-Path $DossierMotifsPerso "$nom.txt"
    if (Test-Path $f) { Remove-Item $f -Force }
}

function Start-MiseAJour { Start-Process (Join-Path $Racine 'METTRE A JOUR.cmd') -WorkingDirectory $Racine }

# Fenêtre d'application : Edge (ou Chrome) avec --app, sur le profil habituel
# (un profil séparé donnait une fenêtre noire au premier lancement)
function Open-Fenetre([string]$url) {
    $candidats = @()
    foreach ($base in @(${env:ProgramFiles(x86)}, $env:ProgramFiles) | Where-Object { $_ }) { $candidats += Join-Path $base 'Microsoft\Edge\Application\msedge.exe' }
    foreach ($base in @($env:ProgramFiles, $env:LOCALAPPDATA) | Where-Object { $_ }) { $candidats += Join-Path $base 'Google\Chrome\Application\chrome.exe' }
    $nav = $candidats | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
    if (-not $nav) { Start-Process $url; return $null }
    $l = [Math]::Min(1240, [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea.Width - 80)
    $h = [Math]::Min(900, [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea.Height - 60)
    Start-Process $nav -ArgumentList @("--app=$url", "--window-size=$l,$h")
}

function Start-ReglageZones {
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    Start-Process $ps -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-WindowStyle', 'Hidden', '-File', ('"' + (Join-Path $PSScriptRoot 'Reglage-zones.ps1') + '"'))
}

# ---------------- Petit serveur local ----------------
function Send-Octets($ctx, [byte[]]$octets, [string]$type, [int]$code = 200) {
    $r = $ctx.Response
    $r.StatusCode = $code; $r.ContentType = $type
    $r.Headers['Cache-Control'] = 'no-store'
    $r.ContentLength64 = $octets.Length
    $r.OutputStream.Write($octets, 0, $octets.Length)
    $r.OutputStream.Close()
}
function Send-Json($ctx, $objet, [int]$code = 200) {
    Send-Octets $ctx ([Text.Encoding]::UTF8.GetBytes(($objet | ConvertTo-Json -Depth 8 -Compress))) 'application/json; charset=utf-8' $code
}
function Read-Corps($ctx) {
    $sr = New-Object IO.StreamReader($ctx.Request.InputStream, [Text.Encoding]::UTF8)
    try { return ($sr.ReadToEnd() | ConvertFrom-Json) } finally { $sr.Dispose() }
}

function Invoke-Requete($ctx) {
    $chemin = $ctx.Request.Url.AbsolutePath
    $methode = $ctx.Request.HttpMethod
    if ($chemin -eq '/' -and $methode -eq 'GET') {
        Send-Octets $ctx ([IO.File]::ReadAllBytes($Page)) 'text/html; charset=utf-8'; return
    }
    # Seule la page ouverte par ce script (qui connaît le jeton) peut lire ou modifier les réglages
    $jetonRecu = $ctx.Request.Headers['X-Jeton']
    if (-not $jetonRecu) { $jetonRecu = $ctx.Request.QueryString['t'] }
    if ($jetonRecu -ne $Jeton) { Send-Json $ctx @{ erreur = 'Accès refusé' } 403; return }
    switch ("$methode $chemin") {
        'GET /api/etat'        { Send-Json $ctx (Get-Etat) }
        'POST /api/enregistrer' { Save-Reglages (Read-Corps $ctx); Send-Json $ctx @{ ok = $true } }
        'POST /api/signature'  { Save-Signature (Read-Corps $ctx); Send-Json $ctx @{ ok = $true } }
        'POST /api/zones'      { Start-ReglageZones; Send-Json $ctx @{ ok = $true } }
        'GET /api/zones'       { Send-Json $ctx @{ zones = (Test-Path $FichierZones) } }
        'POST /api/ping'       { Send-Json $ctx @{ ok = $true } }
        'POST /api/fermer'     { $script:fermeture = Get-Date; Send-Json $ctx @{ ok = $true } }
        'POST /api/maj'        { Start-MiseAJour; Send-Json $ctx @{ ok = $true } }
        'GET /api/motifs'      { Send-Json $ctx @{ motifs = (Get-ListeMotifs) } }
        'POST /api/motif'      { Save-Motif (Read-Corps $ctx); Send-Json $ctx @{ motifs = (Get-ListeMotifs) } }
        'POST /api/motif-supprimer' { Remove-Motif (Read-Corps $ctx); Send-Json $ctx @{ motifs = (Get-ListeMotifs) } }
        'POST /api/entete'     { Save-Entete $ctx; Send-Json $ctx @{ ok = $true } }
        'POST /api/entete-defaut' { $f = Join-Path $DossierLocal 'modeles\Courrier.dotx'; if (Test-Path $f) { Remove-Item $f -Force }; Send-Json $ctx @{ ok = $true } }
        default                { Send-Json $ctx @{ erreur = 'Introuvable' } 404 }
    }
}

function Get-PortLibre {
    $t = New-Object Net.Sockets.TcpListener ([Net.IPAddress]::Loopback), 0
    $t.Start(); $port = $t.LocalEndpoint.Port; $t.Stop()
    return $port
}

# Fichier du serveur en cours (port, jeton) : relancer l'app rouvre la même, sans second serveur
$FichierServeur = Join-Path $DossierLocal 'serveur.json'
function Test-ServeurOuvert {
    if (-not (Test-Path $FichierServeur)) { return $null }
    try {
        $s = Read-Json $FichierServeur
        if (-not (Get-Process -Id ([int]$s.pid) -ErrorAction SilentlyContinue)) { return $null }
        $r = Invoke-WebRequest -Uri "http://localhost:$($s.port)/api/ping" -Method Post -Headers @{ 'X-Jeton' = [string]$s.jeton } -Body '{}' -ContentType 'application/json' -TimeoutSec 3 -UseBasicParsing
        if ($r.StatusCode -eq 200) { return $s }
    } catch { }
    return $null
}
$deja = Test-ServeurOuvert
if ($deja) {
    $url = "http://localhost:$($deja.port)/?t=$($deja.jeton)"
    if ($Motif) { $url += '&motif=' + [uri]::EscapeDataString($Motif) }
    Open-Fenetre $url
    exit
}

$http = $null
$script:fermeture = $null
try {
    $port = Get-PortLibre
    $http = New-Object Net.HttpListener
    $http.Prefixes.Add("http://localhost:$port/")
    $http.Start()
    $url = "http://localhost:$port/?t=$Jeton"
    if ($Motif) { $url += '&motif=' + [uri]::EscapeDataString($Motif) }
    try { Save-Json $FichierServeur @{ port = $port; jeton = $Jeton; pid = $PID } } catch { }
    Open-Fenetre $url
    $dernier = Get-Date
    while ($http.IsListening) {
        $attente = $http.GetContextAsync()
        while (-not $attente.AsyncWaitHandle.WaitOne(1000)) {
            # Fenêtre fermée : elle le signale en partant (/api/fermer) ; 10 s sans nouvelles ensuite = vraiment fermée
            # (un simple rechargement de la page redonne des nouvelles tout de suite)
            if ($script:fermeture -and ((Get-Date) - $dernier).TotalSeconds -gt 10) { return }
            # Filet de sécurité : Edge met en veille les fenêtres en arrière-plan, d'où un délai long
            if (((Get-Date) - $dernier).TotalHours -gt 8) { return }
        }
        $ctx = $attente.Result
        $dernier = Get-Date
        if ($ctx.Request.Url.AbsolutePath -ne '/api/fermer') { $script:fermeture = $null }
        try { Invoke-Requete $ctx }
        catch { try { Send-Json $ctx @{ erreur = $_.Exception.Message } 500 } catch { } }
    }
} catch {
    Show-Message ("L'assistant de réglage n'a pas pu démarrer :`n" + $_.Exception.Message) 'Courrier MT' 'Error'
} finally {
    if ($http) { $http.Close() }
    # Le fichier du serveur n'est retiré que s'il décrit ce serveur-ci
    try { if ((Test-Path $FichierServeur) -and ((Read-Json $FichierServeur).pid -eq $PID)) { Remove-Item $FichierServeur -Force } } catch { }
}
