# Bon d'examens complémentaires : Ctrl+Alt+O dans le dossier salarié -> on coche les examens -> bon Word + PDF
# sur le papier à en-tête du service (logo SISTRA). Remplace le bon papier « Examens complémentaires prescrits ».
# Tout se fait en local.

. (Join-Path $PSScriptRoot 'commun.ps1')
. (Join-Path $PSScriptRoot 'Word.ps1')

# ---8<---
# Liste des examens : « # Groupe » puis une ligne par examen (donnees\examens.txt, ou local\examens.txt s'il existe)
function Read-ListeExamens([string]$fichier) {
    $gs = New-Object System.Collections.ArrayList; $g = $null
    foreach ($l in (Get-Content $fichier -Encoding UTF8)) {
        $l = $l.Trim()
        if (-not $l -or $l.StartsWith('//')) { continue }
        if ($l -match '^#\s*(.*)$') {
            # Les commentaires d'en-tête du fichier (phrases longues) ne sont pas des groupes
            $t = $Matches[1].Trim()
            if ($t.Length -gt 40 -or $t -match '[.;:]\s*$|«') { continue }
            $g = [pscustomobject]@{ titre = $t; items = (New-Object System.Collections.ArrayList) }; [void]$gs.Add($g); continue
        }
        if (-not $g) { $g = [pscustomobject]@{ titre = 'Examens'; items = (New-Object System.Collections.ArrayList) }; [void]$gs.Add($g) }
        [void]$g.items.Add($l)
    }
    return @($gs | Where-Object { $_.items.Count })
}
# ---8<---

function Remove-Accents([string]$s) {
    $n = $s.Normalize([Text.NormalizationForm]::FormD)
    -join ($n.ToCharArray() | Where-Object { [Globalization.CharUnicodeInfo]::GetUnicodeCategory($_) -ne 'NonSpacingMark' })
}
function Format-Poste([string]$poste, [string]$civ) {
    $p = $poste.Trim()
    if ($civ -eq 'Mme') { $p = $p -replace '\(e\)', 'e' -replace '\(se\)', 'se' -replace '\(ère\)', 'ère' }
    else { $p = $p -replace '\((e|se|ère)\)', '' }
    if ($p) { $p = $p.Substring(0, 1).ToUpper() + $p.Substring(1) }
    return $p
}

$FichierExamens = if (Test-Path (Join-Path $DossierLocal 'examens.txt')) { Join-Path $DossierLocal 'examens.txt' } else { Join-Path $DossierDonnees 'examens.txt' }
$FichierBon = Join-Path $DossierLocal 'bon_examens.json'

# ---------------- Lecture de l'écran ----------------
$actif = Get-FenetreActive
$zones = Read-Zones
if (-not $zones) { Show-Message "Les zones de lecture ne sont pas encore réglées. Lancez d'abord « Réglage des zones » depuis le menu Démarrer > Courrier MT." 'Bon d''examens' 'Warning'; exit }
$classe = ''
if ($zones._fenetre) { $classe = $zones._fenetre.classe }
$fen = Find-FenetreLogiciel $classe
if (-not $fen -and $actif -and $classe -and $actif.Classe -eq $classe) { $fen = $actif }
if (-not $fen) { Show-Message "Fenêtre du logiciel introuvable. Ouvrez le dossier du salarié puis refaites Ctrl+Alt+O." 'Bon d''examens' 'Warning'; exit }

$lu = @{}
try {
    $cap = Get-CaptureFenetre $fen.Handle
    $lu = Read-ZonesParallele $cap.Image $zones @('nom_prenom', 'nom_naissance', 'sexe', 'date_naissance', 'employeur', 'poste')
} catch {
    Show-Message ("Lecture de l'écran impossible :`n" + $_.Exception.Message) 'Bon d''examens' 'Error'; exit
} finally { if ($cap) { $cap.Image.Dispose() } }

$utilisateur = ''
if ($fen.Titre -match 'User\s*=\s*([^\[\]]+?)\s*\[') { $utilisateur = $Matches[1].Trim() }
$cfgFichier = Join-Path $DossierMedecins "$utilisateur.json"
if (-not (Test-Path $cfgFichier)) { $cfgFichier = Get-ChildItem $DossierMedecins -Filter *.json | Select-Object -First 1 -ExpandProperty FullName }
if (-not $cfgFichier) { Show-Message "Aucun fichier médecin : ouvrez d'abord l'app Courrier MT." 'Bon d''examens' 'Error'; exit }
$med = Get-Content $cfgFichier -Raw -Encoding UTF8 | ConvertFrom-Json
function Get-Champ([string]$nom) { if (Test-Propriete $med $nom) { return [string]$med.$nom } return '' }

$civ = ''
$sx = Remove-Accents $lu.sexe
if ($sx -match '(?i)fem') { $civ = 'Mme' } elseif ($sx -match '(?i)mas') { $civ = 'M.' }
$nom = (($lu.nom_prenom -split ',')[0]).Trim()
$neLe = ''
$dn = ($lu.date_naissance -replace '[Oo]', '0' -replace '[lI|]', '1')
if ($dn -match '(\d{2})\s*[/.\-]\s*(\d{2})\s*[/.\-]\s*(\d{4})') { $neLe = "$($Matches[1])/$($Matches[2])/$($Matches[3])" }
$naiss = $lu.nom_naissance.Trim()
if ($naiss -and $nom -and (($nom -split '\s+')[0] -eq $naiss)) { $naiss = '' }

# Numéro de bon : le dernier saisi + 1 (modifiable)
$numero = ''
if (Test-Path $FichierBon) { try { $d = Read-Json $FichierBon; if ("$($d.dernier)" -match '^\d+$') { $numero = [string]([int64]$d.dernier + 1) } } catch { } }

$groupes = @(Read-ListeExamens $FichierExamens)

# ---------------- Fenêtre de saisie ----------------
$orange = [System.Drawing.Color]::FromArgb(255, 255, 214, 153)
$f = New-Object System.Windows.Forms.Form
$f.Text = 'Bon d''examens complémentaires : cochez puis validez'
$f.StartPosition = 'CenterScreen'; $f.TopMost = $true
$f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false
$f.Font = New-Object System.Drawing.Font 'Segoe UI', 9
$f.AutoScroll = $true
$script:y = 10

function Add-Titre([string]$t) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $t; $l.Font = New-Object System.Drawing.Font 'Segoe UI', 10, ([System.Drawing.FontStyle]::Bold)
    $l.ForeColor = [System.Drawing.Color]::FromArgb(27, 58, 107)
    $l.Location = New-Object System.Drawing.Point 12, $script:y; $l.AutoSize = $true
    $f.Controls.Add($l); $script:y += 26
}
function Add-Champ([string]$libelle, [string]$valeur, [bool]$aVerifier = $true, [int]$largeur = 440) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $libelle; $l.Location = New-Object System.Drawing.Point 20, ($script:y + 3); $l.Size = New-Object System.Drawing.Size 150, 20
    $t = New-Object System.Windows.Forms.TextBox
    $t.Text = $valeur; $t.Location = New-Object System.Drawing.Point 175, $script:y; $t.Width = $largeur
    if ($aVerifier -and -not $valeur) { $t.BackColor = $orange }
    $t.Add_TextChanged({ param($s) if ($s.Text) { $s.BackColor = [System.Drawing.SystemColors]::Window } })
    $f.Controls.Add($l); $f.Controls.Add($t); $script:y += 28
    return $t
}

Add-Titre 'Salarié (lu à l''écran : vérifiez)'
$tbNom   = Add-Champ 'Nom & prénom' $nom
$tbNaiss = Add-Champ 'Nom de naissance' $naiss $false
$tbNeLe  = Add-Champ 'Né(e) le' $neLe $true 110
$tbEmp   = Add-Champ 'Employeur' $lu.employeur
$tbPoste = Add-Champ 'Poste de travail' (Format-Poste $lu.poste $civ)
$tbDate  = Add-Champ 'Date' ((Get-Date).ToString('dd/MM/yyyy')) $true 110
$tbNum   = Add-Champ 'Bon n°' $numero $false 110
$l = New-Object System.Windows.Forms.Label; $l.Text = '(facultatif : le dernier numéro + 1 est proposé)'; $l.ForeColor = [System.Drawing.Color]::Gray; $l.AutoSize = $true
$l.Location = New-Object System.Drawing.Point 295, ($script:y - 25); $f.Controls.Add($l)

$script:y += 6; Add-Titre 'Nature des actes demandés : cochez'
$cases = @()   # pour chaque groupe : les cases, dans l'ordre des examens
foreach ($g in $groupes) {
    $l = New-Object System.Windows.Forms.Label; $l.Text = $g.titre; $l.AutoSize = $true
    $l.Font = New-Object System.Drawing.Font 'Segoe UI', 9, ([System.Drawing.FontStyle]::Bold)
    $l.Location = New-Object System.Drawing.Point 20, $script:y; $f.Controls.Add($l); $script:y += 22
    $liste = @(); $col = 0
    foreach ($e in $g.items) {
        $c = New-Object System.Windows.Forms.CheckBox
        $c.Text = $e; $c.AutoSize = $true
        $large = if ($c.PreferredSize.Width -gt 195) { 2 } else { 1 }
        if ($col + $large -gt 3) { $col = 0; $script:y += 24 }
        $c.Location = New-Object System.Drawing.Point (30 + 200 * $col), $script:y
        $f.Controls.Add($c); $liste += $c
        $col += $large; if ($col -ge 3) { $col = 0; $script:y += 24 }
    }
    if ($col -ne 0) { $script:y += 24 }
    $cases += , $liste
    $script:y += 4
}

$l = New-Object System.Windows.Forms.Label; $l.Text = 'Autres (un examen par ligne, écrivez ce que vous voulez)'; $l.AutoSize = $true
$l.Font = New-Object System.Drawing.Font 'Segoe UI', 9, ([System.Drawing.FontStyle]::Bold)
$l.Location = New-Object System.Drawing.Point 20, $script:y; $f.Controls.Add($l); $script:y += 22
$tbAutres = New-Object System.Windows.Forms.TextBox
$tbAutres.Multiline = $true; $tbAutres.AcceptsReturn = $true; $tbAutres.ScrollBars = 'Vertical'
$tbAutres.Location = New-Object System.Drawing.Point 20, $script:y; $tbAutres.Size = New-Object System.Drawing.Size 595, 70
$f.Controls.Add($tbAutres); $script:y += 84

$btnOk = New-Object System.Windows.Forms.Button; $btnOk.Text = 'Créer le bon'; $btnOk.Size = New-Object System.Drawing.Size 160, 34
$btnOk.Location = New-Object System.Drawing.Point 290, $script:y
$btnAnn = New-Object System.Windows.Forms.Button; $btnAnn.Text = 'Annuler'; $btnAnn.Size = New-Object System.Drawing.Size 140, 34
$btnAnn.Location = New-Object System.Drawing.Point 465, $script:y; $btnAnn.DialogResult = 'Cancel'
$btnBrut = New-Object System.Windows.Forms.Button; $btnBrut.Text = 'Voir la lecture brute'; $btnBrut.Size = New-Object System.Drawing.Size 150, 34
$btnBrut.Location = New-Object System.Drawing.Point 20, $script:y
$btnBrut.Add_Click({ Show-LectureBrute $lu })
$f.Controls.AddRange(@($btnBrut, $btnOk, $btnAnn))
$f.CancelButton = $btnAnn
$btnOk.Add_Click({
    $manque = @()
    if (-not $tbNom.Text.Trim()) { $manque += 'nom' }
    $nb = 0; foreach ($liste in $cases) { foreach ($c in $liste) { if ($c.Checked) { $nb++ } } }
    if (-not $nb -and -not $tbAutres.Text.Trim()) { $manque += 'au moins un examen' }
    if ($manque.Count) { [void][System.Windows.Forms.MessageBox]::Show("À compléter : " + ($manque -join ', '), 'Bon d''examens'); return }
    $f.DialogResult = 'OK'; $f.Close()
})
$hauteur = [Math]::Min($script:y + 50, [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea.Height - 60)
$f.ClientSize = New-Object System.Drawing.Size 660, $hauteur
$f.Add_Shown({ $f.Activate() })

if ($f.ShowDialog() -ne 'OK') { exit }

# ---------------- Bon Word + PDF ----------------
$gs = @()
for ($i = 0; $i -lt $groupes.Count; $i++) {
    $items = @()
    for ($j = 0; $j -lt $groupes[$i].items.Count; $j++) { $items += @{ nom = $groupes[$i].items[$j]; coche = $cases[$i][$j].Checked } }
    $gs += @{ titre = $groupes[$i].titre; items = $items }
}
$numero = $tbNum.Text.Trim()
if ($numero -match '^\d+$') { try { Save-Json $FichierBon @{ dernier = $numero } } catch { } }

try {
    $dossier = if (Get-Champ 'dossier_bons') { [Environment]::ExpandEnvironmentVariables((Get-Champ 'dossier_bons')) } else { Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Bons d''examens' }
    if (-not (Test-Path $dossier)) { New-Item -ItemType Directory -Path $dossier | Out-Null }
    $morceaux = $tbNom.Text.Trim() -split '\s+'
    $prenom = if ($morceaux.Count -gt 1) { $morceaux[1] } else { '' }
    $nomFichier = ("{0}_{1}_{2}_bon-examens" -f (Get-Date).ToString('yyyy-MM-dd'), $morceaux[0], $prenom) -replace '[\\/:*?"<>|]', '' -replace '\s+', '-' -replace '_+', '_'
    $chemin = Join-Path $dossier "$nomFichier.docx"; $n = 2
    while (Test-Path $chemin) { $chemin = Join-Path $dossier "$($nomFichier)_$n.docx"; $n++ }

    $png = if (Get-Champ 'signature') { Join-Path $DossierMedecins (Get-Champ 'signature') } else { '' }
    $cachet = if (Get-Champ 'cachet') { Join-Path $DossierMedecins (Get-Champ 'cachet') } else { '' }
    $fonction = Get-Champ 'fonction'; if (-not $fonction) { $fonction = 'Médecin du travail' }
    New-BonExamensDocx $Modele $chemin @{
        numero = $numero; date = $tbDate.Text.Trim(); nom = $tbNom.Text.Trim(); naissance = $tbNaiss.Text.Trim(); ne_le = $tbNeLe.Text.Trim()
        employeur = $tbEmp.Text.Trim(); poste = $tbPoste.Text.Trim(); groupes = $gs; autres = $tbAutres.Text
        signature = $png; cachet = $cachet; nom_signature = (Get-Champ 'nom_signature'); fonction = $fonction; rpps = (Get-Champ 'rpps')
    }
} catch {
    Show-Message ("Le bon n'a pas pu être créé :`n" + $_.Exception.Message) 'Bon d''examens' 'Error'; exit
}

# Ouverture dans Word pour relecture et impression, et copie PDF à côté (à envoyer par mail)
try {
    try { $word = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application') } catch { $word = New-Object -ComObject Word.Application }
    $word.Visible = $true
    $doc = $word.Documents.Open($chemin)
    try { $doc.ExportAsFixedFormat(([IO.Path]::ChangeExtension($chemin, '.pdf')), 17) } catch { }
    $doc.Activate()
    $word.Activate()
} catch {
    Start-Process $chemin
}
