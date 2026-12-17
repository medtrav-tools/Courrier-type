# Courrier MT : Ctrl+Alt+M dans le dossier salarié -> fenêtre de validation -> courrier Word pré-rempli.
# Tout se fait en local : capture en mémoire, OCR Windows, Word.

. (Join-Path $PSScriptRoot 'commun.ps1')

# ---------------- Outils texte ----------------
function Remove-Accents([string]$s) {
    $n = $s.Normalize([Text.NormalizationForm]::FormD)
    -join ($n.ToCharArray() | Where-Object { [Globalization.CharUnicodeInfo]::GetUnicodeCategory($_) -ne 'NonSpacingMark' })
}
function Get-Normalise([string]$s) {
    ' ' + ((Remove-Accents $s).ToLower() -replace "[^a-z0-9]+", ' ').Trim() + ' '
}
function Join-Liste([string[]]$items) {
    $items = @($items | Where-Object { $_ -and $_.Trim() })
    if ($items.Count -eq 0) { return '' }
    if ($items.Count -eq 1) { return $items[0] }
    return (($items[0..($items.Count - 2)]) -join ', ') + ' et ' + $items[-1]
}
function Format-Poste([string]$poste, [string]$civ) {
    $p = $poste.Trim()
    if ($civ -eq 'Mme') { $p = $p -replace '\(e\)', 'e' -replace '\(se\)', 'se' -replace '\(ère\)', 'ère' }
    else { $p = $p -replace '\((e|se|ère)\)', '' }
    if ($p.Length -gt 1 -and $p.Substring(0, 2) -cmatch '^[A-ZÀ-Ý][a-zà-ÿ]') { $p = $p.Substring(0, 1).ToLower() + $p.Substring(1) }
    return $p
}
function Get-Chiffres([string]$s) { if ($s -match '(\d{1,3})') { return $Matches[1] } return '' }

# ---------------- Lecture de l'écran ----------------
$actif = Get-FenetreActive
$zones = Read-Zones
if (-not $zones) { Show-Message "Les zones de lecture ne sont pas encore réglées. Lancez d'abord « Courrier MT - réglage des zones » depuis le Bureau." 'Courrier MT' 'Warning'; exit }
$classe = ''
if ($zones._fenetre) { $classe = $zones._fenetre.classe }
$fen = Find-FenetreLogiciel $classe
if (-not $fen -and $actif -and $classe -and $actif.Classe -eq $classe) { $fen = $actif }
if (-not $fen) { Show-Message "Fenêtre « $TitreFenetre » introuvable. Ouvrez le dossier du salarié puis refaites Ctrl+Alt+M." 'Courrier MT' 'Warning'; exit }

$lu = @{}
try {
    $cap = Get-CaptureFenetre $fen.Handle
    $lu = Read-ZonesParallele $cap.Image $zones @('type_rdv','nom_prenom','nom_naissance','sexe','age','date_naissance','employeur','poste','ta_max','ta_min','imc')
} catch {
    Show-Message ("Lecture de l'écran impossible :`n" + $_.Exception.Message) 'Courrier MT' 'Error'; exit
} finally { if ($cap) { $cap.Image.Dispose() } }

# Médecin connecté (barre de titre « User = Prénom NOM [ ... ] »)
$utilisateur = ''
if ($fen.Titre -match 'User\s*=\s*([^\[\]]+?)\s*\[') { $utilisateur = $Matches[1].Trim() }
$cfgFichier = Join-Path $DossierMedecins "$utilisateur.json"
if (-not (Test-Path $cfgFichier)) { $cfgFichier = Get-ChildItem $DossierMedecins -Filter *.json | Select-Object -First 1 -ExpandProperty FullName }
if (-not $cfgFichier) { Show-Message "Aucun fichier médecin dans le dossier « medecins »." 'Courrier MT' 'Error'; exit }
$med = Get-Content $cfgFichier -Raw -Encoding UTF8 | ConvertFrom-Json

# Interprétation des valeurs lues
$civ = ''
$sx = Remove-Accents $lu.sexe
if ($sx -match '(?i)fem') { $civ = 'Mme' } elseif ($sx -match '(?i)mas') { $civ = 'M.' }
$nomPrenom = (($lu.nom_prenom -split ',')[0]).Trim()
$age = Get-Chiffres $lu.age
$taMax = Get-Chiffres $lu.ta_max; $taMin = Get-Chiffres $lu.ta_min
$ta1 = if ($taMax -and $taMin -and [int]$taMax -gt 0) { "$taMax/$taMin" } else { '' }
$imc = 0.0
if ($lu.imc -match '(\d{2})[\.,](\d{1,2})') { $imc = [double]("$($Matches[1]).$($Matches[2])") }
elseif ($lu.imc -match '(\d{2})') { $imc = [double]$Matches[1] }
$typeVisite = $lu.type_rdv.Trim()
if ($typeVisite) { $typeVisite = $typeVisite.Substring(0, 1).ToLower() + $typeVisite.Substring(1) }

# Base expositions
$base = @(Import-Csv $FichierExpositions -Delimiter ';' -Encoding UTF8)
$posteNorm = Get-Normalise $lu.poste
$meilleur = $null; $score = 0
foreach ($m in $base) {
    foreach ($kw in ($m.mots_cles -split '\|')) {
        $k = (Get-Normalise $kw)
        if ($k.Trim() -and $posteNorm.Contains($k) -and $k.Length -gt $score) { $meilleur = $m; $score = $k.Length }
    }
}

# Motifs disponibles
$motifs = @(Get-Motifs)
# Motifs décochés par le médecin dans l'assistant de réglage
if (Test-Propriete $med 'motifs_masques') {
    $visibles = @($motifs | Where-Object { @($med.motifs_masques) -notcontains $_.BaseName })
    if ($visibles.Count) { $motifs = $visibles }
}
# Contenu de chaque motif : texte du courrier, recueil (cases propres au motif), besoin de la TA et des FRCV
$infos = @{}
foreach ($m in $motifs) {
    $parts = Split-Motif ([IO.File]::ReadAllText($m.FullName, [Text.Encoding]::UTF8))
    $infos[$m.BaseName] = @{
        corps = $parts.corps; recueil = $parts.recueil; groupes = @(Read-Recueil $parts.recueil)
        ta = $parts.corps -match '\{(TA1|TA2|PHRASE_TA2)\}'; frcv = $parts.corps -match '\{PHRASE_FRCV\}'
    }
}

# ---------------- Fenêtre de validation ----------------
$orange = [System.Drawing.Color]::FromArgb(255, 255, 214, 153)
$blanc = [System.Drawing.SystemColors]::Window
$f = New-Object System.Windows.Forms.Form
$f.Text = 'Courrier MT : vérifiez puis validez'
$f.StartPosition = 'CenterScreen'; $f.TopMost = $true
$f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false
$f.ClientSize = New-Object System.Drawing.Size 640, 880
$f.Font = New-Object System.Drawing.Font 'Segoe UI', 9
$f.AutoScroll = $true
$script:y = 10
$script:cible = $f   # conteneur où Add-Titre et Add-Champ ajoutent leurs contrôles

function Add-Titre([string]$t) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $t; $l.Font = New-Object System.Drawing.Font 'Segoe UI', 10, ([System.Drawing.FontStyle]::Bold)
    $l.ForeColor = [System.Drawing.Color]::FromArgb(27, 58, 107)
    $l.Location = New-Object System.Drawing.Point 12, $script:y; $l.AutoSize = $true
    $script:cible.Controls.Add($l); $script:y += 26
}
function Add-Champ([string]$libelle, [string]$valeur, [bool]$aVerifier = $true, [int]$largeur = 440) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $libelle; $l.Location = New-Object System.Drawing.Point 20, ($script:y + 3); $l.Size = New-Object System.Drawing.Size 150, 20
    $t = New-Object System.Windows.Forms.TextBox
    $t.Text = $valeur; $t.Location = New-Object System.Drawing.Point 175, $script:y; $t.Width = $largeur
    if ($aVerifier -and -not $valeur) { $t.BackColor = $orange }
    $t.Add_TextChanged({ param($s) if ($s.Text) { $s.BackColor = [System.Drawing.SystemColors]::Window } })
    $script:cible.Controls.Add($l); $script:cible.Controls.Add($t); $script:y += 28
    return $t
}

# ---- Salarié : une ligne de résumé ; les champs ne s'ouvrent que si la lecture a raté quelque chose (ou sur « Corriger ») ----
Add-Titre 'Salarié'
$lblId = New-Object System.Windows.Forms.Label; $lblId.AutoSize = $false; $lblId.Size = New-Object System.Drawing.Size 500, 20
$lblId.Location = New-Object System.Drawing.Point 20, $script:y; $f.Controls.Add($lblId)
$lnkId = New-Object System.Windows.Forms.LinkLabel; $lnkId.Text = 'Corriger'; $lnkId.AutoSize = $true
$lnkId.Location = New-Object System.Drawing.Point 545, $script:y; $f.Controls.Add($lnkId)
$script:y += 24
$pnlId = New-Object System.Windows.Forms.Panel; $pnlId.Location = New-Object System.Drawing.Point 0, $script:y; $pnlId.Width = 620
$f.Controls.Add($pnlId)
$nbApresId = $f.Controls.Count
$script:cible = $pnlId; $script:y = 0
$l = New-Object System.Windows.Forms.Label; $l.Text = 'Civilité'; $l.Location = New-Object System.Drawing.Point 20, ($script:y + 3); $l.AutoSize = $true; $pnlId.Controls.Add($l)
$cbCiv = New-Object System.Windows.Forms.ComboBox; $cbCiv.DropDownStyle = 'DropDownList'
[void]$cbCiv.Items.AddRange(@('M.', 'Mme')); $cbCiv.Location = New-Object System.Drawing.Point 175, $script:y; $cbCiv.Width = 80
if ($civ) { $cbCiv.SelectedItem = $civ } else { $cbCiv.BackColor = $orange }
$pnlId.Controls.Add($cbCiv)
$l = New-Object System.Windows.Forms.Label; $l.Text = 'Âge'; $l.Location = New-Object System.Drawing.Point 280, ($script:y + 3); $l.AutoSize = $true; $pnlId.Controls.Add($l)
$tbAge = New-Object System.Windows.Forms.TextBox; $tbAge.Text = $age; $tbAge.Location = New-Object System.Drawing.Point 315, $script:y; $tbAge.Width = 50
if (-not $age) { $tbAge.BackColor = $orange }
$tbAge.Add_TextChanged({ param($s) if ($s.Text) { $s.BackColor = [System.Drawing.SystemColors]::Window } })
$pnlId.Controls.Add($tbAge); $script:y += 28
$tbNom      = Add-Champ 'Nom Prénom' $nomPrenom
$tbNaiss    = Add-Champ 'Nom de naissance' $lu.nom_naissance $false
$tbEmp      = Add-Champ 'Employeur' $lu.employeur
$tbPoste    = Add-Champ 'Poste' $lu.poste
$tbVisite   = Add-Champ 'Type de visite' $typeVisite
$hauteurId = $script:y + 4
$script:cible = $f; $script:y = $pnlId.Top
# Ouvert d'office si un champ utile n'a pas été lu
$idComplet = $civ -and $nomPrenom -and $age -and $lu.employeur.Trim() -and $lu.poste.Trim() -and $typeVisite
if ($idComplet) { $pnlId.Height = 0; $pnlId.Visible = $false } else { $pnlId.Height = $hauteurId; $script:y += $hauteurId }
function Update-ResumeId {
    $t = (@([string]$cbCiv.SelectedItem, $tbNom.Text.Trim()) | Where-Object { $_ }) -join ' '
    if ($tbAge.Text.Trim()) { $t += ", $($tbAge.Text.Trim()) ans" }
    $pe = (@($tbPoste.Text.Trim(), $tbEmp.Text.Trim()) | Where-Object { $_ }) -join ', '
    if ($pe) { $t += " — $pe" }
    if ($tbVisite.Text.Trim()) { $t += " — $($tbVisite.Text.Trim())" }
    $lblId.Text = $(if ($t.Trim()) { $t } else { '(rien de lu à l''écran : complétez)' })
    $lblId.ForeColor = $(if ($cbCiv.SelectedItem -and $tbNom.Text.Trim() -and $tbAge.Text.Trim()) { [System.Drawing.SystemColors]::ControlText } else { [System.Drawing.Color]::FromArgb(255, 170, 90, 0) })
}
foreach ($c in @($tbNom, $tbAge, $tbEmp, $tbPoste, $tbVisite)) { $c.Add_TextChanged({ Update-ResumeId }) }
$cbCiv.Add_SelectedIndexChanged({ Update-ResumeId })
Update-ResumeId
$lnkId.Text = $(if ($pnlId.Visible) { 'Replier' } else { 'Corriger' })

$script:y += 6; Add-Titre 'Courrier'
$l = New-Object System.Windows.Forms.Label; $l.Text = 'Motif'; $l.Location = New-Object System.Drawing.Point 20, ($script:y + 3); $l.AutoSize = $true; $f.Controls.Add($l)
$cbMotif = New-Object System.Windows.Forms.ComboBox; $cbMotif.DropDownStyle = 'DropDownList'
foreach ($m in $motifs) { [void]$cbMotif.Items.Add($m.BaseName) }
# Courrier choisi d'office : celui qui s'appelle « vierge » (pour tout ce qui sort des motifs), sinon le premier
if ($cbMotif.Items.Count -gt 0) {
    $cbMotif.SelectedIndex = 0
    for ($i = 0; $i -lt $cbMotif.Items.Count; $i++) { if ((Remove-Accents ([string]$cbMotif.Items[$i])).Trim() -match '^(?i)vierge$') { $cbMotif.SelectedIndex = $i; break } }
}
$cbMotif.Location = New-Object System.Drawing.Point 175, $script:y; $cbMotif.Width = 200
$f.Controls.Add($cbMotif); $script:y += 28

# ---- Partie propre au motif : TA, FRCV (courriers qui les utilisent) et recueil du motif ----
function New-Panneau { $p = New-Object System.Windows.Forms.Panel; $p.Width = 620; $p.Left = 0; return $p }
$zone = New-Panneau; $zone.Top = $script:y; $f.Controls.Add($zone)
$pnlTa = New-Panneau; $pnlFrcv = New-Panneau; $pnlRec = New-Panneau
$zone.Controls.AddRange(@($pnlTa, $pnlFrcv, $pnlRec))

$script:cible = $pnlTa; $script:y = 0
$tbTa1 = Add-Champ 'TA 1re mesure' $ta1 $true 100
# TA recontrôlée : décochée par défaut ; cochée, la phrase « recontrôlée à … mmHg » est ajoutée
$chkTa2 = New-Object System.Windows.Forms.CheckBox
$chkTa2.Text = 'TA recontrôlée'; $chkTa2.AutoSize = $true; $chkTa2.Checked = $false
$chkTa2.Location = New-Object System.Drawing.Point 20, ($script:y + 2)
$tbTa2 = New-Object System.Windows.Forms.TextBox
$tbTa2.Location = New-Object System.Drawing.Point 175, $script:y; $tbTa2.Width = 100; $tbTa2.Enabled = $false
$chkTa2.Add_CheckedChanged({ $tbTa2.Enabled = $chkTa2.Checked; if ($chkTa2.Checked) { $tbTa2.Focus() } })
$pnlTa.Controls.Add($chkTa2); $pnlTa.Controls.Add($tbTa2); $script:y += 28
$pnlTa.Height = $script:y

$script:cible = $pnlFrcv; $script:y = 6
Add-Titre 'Facteurs de risque cardiovasculaire'
$frcv = @('Tabagisme actif', 'Surpoids', 'Obésité', 'Dyslipidémie connue', 'Diabète connu', 'Antécédents familiaux CV', 'Sédentarité')
$cases = @{}
$col = 0
foreach ($fr in $frcv) {
    $c = New-Object System.Windows.Forms.CheckBox
    $c.Text = $fr; $c.AutoSize = $true
    $c.Location = New-Object System.Drawing.Point (20 + 205 * $col), $script:y
    $pnlFrcv.Controls.Add($c); $cases[$fr] = $c
    $col++; if ($col -eq 3) { $col = 0; $script:y += 24 }
}
if ($col -ne 0) { $script:y += 24 }
if ($imc -ge 30) { $cases['Obésité'].Checked = $true } elseif ($imc -ge 25) { $cases['Surpoids'].Checked = $true }
if ($imc -gt 0) {
    $l = New-Object System.Windows.Forms.Label; $l.Text = "IMC lu : $imc"; $l.ForeColor = [System.Drawing.Color]::Gray
    $l.Location = New-Object System.Drawing.Point 20, $script:y; $l.AutoSize = $true; $pnlFrcv.Controls.Add($l); $script:y += 22
}
$pnlFrcv.Height = $script:y

# Recueil : une case à trois états (présent / absent / non mentionné), un champ ou une liste par item
$vert = [System.Drawing.Color]::FromArgb(255, 24, 120, 60); $rouge = [System.Drawing.Color]::FromArgb(255, 170, 40, 30)
$script:recCtrls = @()   # pour chaque groupe : liste des contrôles, dans l'ordre des items
# Case cochée = présent (en vert). Les cases non cochées ne s'écrivent pas, sauf si « Écrire aussi ce qui n'est pas coché »
$script:chkReste = $null
function Build-Recueil($groupes) {
    $pnlRec.SuspendLayout()
    foreach ($c in @($pnlRec.Controls)) { $c.Dispose() }
    $pnlRec.Controls.Clear()
    $script:recCtrls = @()
    $script:cible = $pnlRec; $script:y = 0
    $script:y = 4
    $lien = New-Object System.Windows.Forms.LinkLabel
    $lien.Text = $(if ($groupes.Count) { 'Ajouter, modifier ou supprimer ces cases…' } else { 'Ajouter des cases « Ce que je cherche » à ce courrier…' })
    $lien.AutoSize = $true; $lien.Location = New-Object System.Drawing.Point 20, $script:y
    $lien.Add_LinkClicked({ Open-EditeurCases })
    $pnlRec.Controls.Add($lien); $script:y += 22
    $script:chkReste = $null
    if (@($groupes | ForEach-Object { $_.items } | Where-Object { $_.type -eq 'case' }).Count) {
        $script:y += 2
        $script:chkReste = New-Object System.Windows.Forms.CheckBox
        $script:chkReste.Text = 'Écrire aussi ce qui n''est pas coché (« pas de … »)'; $script:chkReste.AutoSize = $true
        $script:chkReste.ForeColor = [System.Drawing.Color]::DimGray
        $script:chkReste.Location = New-Object System.Drawing.Point 20, $script:y; $pnlRec.Controls.Add($script:chkReste); $script:y += 24
    }
    foreach ($g in $groupes) {
        $script:y += 4; Add-Titre $(if ($g.titre) { $g.titre } else { 'À rechercher' })
        $ctrls = @(); $col = 0
        foreach ($it in $g.items) {
            if ($it.type -eq 'case') {
                $c = New-Object System.Windows.Forms.CheckBox
                $c.AutoSize = $true; $c.Text = $it.libelle
                # Libellé long : la case prend deux colonnes
                $large = if ($c.PreferredSize.Width -gt 195) { 2 } else { 1 }
                if ($col + $large -gt 3) { $col = 0; $script:y += 24 }
                $c.Location = New-Object System.Drawing.Point (20 + 200 * $col), $script:y
                $c.Add_CheckedChanged({ param($s) $s.ForeColor = $(if ($s.Checked) { $vert } else { [System.Drawing.SystemColors]::ControlText }) })
                $pnlRec.Controls.Add($c); $ctrls += $c
                $col += $large; if ($col -ge 3) { $col = 0; $script:y += 24 }
                continue
            }
            if ($col -ne 0) { $col = 0; $script:y += 24 }
            $l = New-Object System.Windows.Forms.Label
            $l.Text = $it.libelle; $l.Location = New-Object System.Drawing.Point 20, ($script:y + 3); $l.Size = New-Object System.Drawing.Size 150, 20
            $pnlRec.Controls.Add($l)
            if ($it.type -eq 'choix') {
                $t = New-Object System.Windows.Forms.ComboBox
                [void]$t.Items.Add(''); foreach ($o in $it.options) { [void]$t.Items.Add($o) }
                $t.Width = 220
            } else { $t = New-Object System.Windows.Forms.TextBox; $t.Width = 100 }
            $t.Location = New-Object System.Drawing.Point 175, $script:y
            $pnlRec.Controls.Add($t); $ctrls += $t
            if ($it.type -eq 'champ' -and $it.unite) {
                $u = New-Object System.Windows.Forms.Label; $u.Text = $it.unite; $u.AutoSize = $true
                $u.Location = New-Object System.Drawing.Point 282, ($script:y + 3); $pnlRec.Controls.Add($u)
            }
            $script:y += 28
        }
        if ($col -ne 0) { $script:y += 24 }
        $script:recCtrls += , $ctrls
    }
    $pnlRec.Height = $script:y
    $pnlRec.ResumeLayout()
    $script:cible = $f
}
# « Modifier ces cases » : l'app Courrier MT s'ouvre sur ce courrier ; au retour dans cette fenêtre, les cases sont relues
function Open-EditeurCases {
    $f.TopMost = $false
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    Start-Process $ps -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-WindowStyle', 'Hidden', '-File', ('"' + (Join-Path $PSScriptRoot 'Reglages.ps1') + '"'), '-Motif', ('"' + [string]$cbMotif.SelectedItem + '"'))
}
function Update-Motifs {
    foreach ($m in @(Get-Motifs)) {
        $parts = Split-Motif ([IO.File]::ReadAllText($m.FullName, [Text.Encoding]::UTF8))
        $i = $infos[$m.BaseName]
        if ($i -and $i.corps -eq $parts.corps -and $i.recueil -eq $parts.recueil) { continue }
        $infos[$m.BaseName] = @{
            corps = $parts.corps; recueil = $parts.recueil; groupes = @(Read-Recueil $parts.recueil)
            ta = $parts.corps -match '\{(TA1|TA2|PHRASE_TA2)\}'; frcv = $parts.corps -match '\{PHRASE_FRCV\}'; change = $true
        }
    }
}
# Réponses d'un groupe : 'oui' (coché) / 'non' (non coché, si « Écrire aussi ce qui n'est pas coché ») / '' pour une case, le texte saisi pour un champ ou une liste
function Get-Reponses($ctrls) {
    return , @($ctrls | ForEach-Object {
        if ($_ -is [System.Windows.Forms.CheckBox]) {
            if ($_.Checked) { 'oui' } elseif ($script:chkReste -and $script:chkReste.Checked) { 'non' } else { '' }
        }
        else { $_.Text }
    })
}
# Affiche la partie du motif choisi et décale la suite de la fenêtre
$script:apres = @()
function Update-Zone {
    $info = $infos[[string]$cbMotif.SelectedItem]
    if (-not $info) { $info = @{ ta = $true; frcv = $true; groupes = @() } }
    Build-Recueil $info.groupes
    $pnlTa.Visible = [bool]$info.ta; $pnlFrcv.Visible = [bool]$info.frcv
    $h = 0
    foreach ($p in @($pnlTa, $pnlFrcv, $pnlRec)) { if ($p.Visible) { $p.Top = $h; $h += $p.Height } }
    $delta = $h - $zone.Height
    $zone.Height = $h
    foreach ($c in $script:apres) { $c.Top += $delta }
}
Update-Zone
$script:cible = $f; $script:y = $zone.Bottom
$nbAvant = $f.Controls.Count

$script:y += 6; Add-Titre 'Aptitude et suivi'
$rbApte = New-Object System.Windows.Forms.RadioButton; $rbApte.Text = 'Apte (pas de mention)'; $rbApte.Checked = $true
$rbRestr = New-Object System.Windows.Forms.RadioButton; $rbRestr.Text = 'Apte avec restriction'
$rbInapte = New-Object System.Windows.Forms.RadioButton; $rbInapte.Text = 'Inapte temporaire'
$xr = 20; foreach ($rb in @($rbApte, $rbRestr, $rbInapte)) { $rb.AutoSize = $true; $rb.Location = New-Object System.Drawing.Point $xr, $script:y; $f.Controls.Add($rb); $xr += 200 }
$script:y += 26
$tbRestr = Add-Champ 'Restriction' '' $false
$tbRestr.Enabled = $false
$rbRestr.Add_CheckedChanged({ $tbRestr.Enabled = $rbRestr.Checked; if ($rbRestr.Checked) { $tbRestr.Focus() } })
# Poste de sécurité : une phrase à cocher (type proposé d'après le poste lu, modifiable)
$chkSecu = New-Object System.Windows.Forms.CheckBox
$chkSecu.Text = 'Incompatible avec le poste de sécurité :'; $chkSecu.AutoSize = $true
$chkSecu.Location = New-Object System.Drawing.Point 20, ($script:y + 2)
$cbSecu = New-Object System.Windows.Forms.ComboBox
[void]$cbSecu.Items.AddRange(@('conduite de véhicule', "conduite d'engins", 'travail en hauteur', 'navigation', 'plongée', 'aéronautique'))
$cbSecu.Location = New-Object System.Drawing.Point 260, $script:y; $cbSecu.Width = 200
if ($meilleur -and $meilleur.poste_securite) { $cbSecu.Text = ([string]$meilleur.poste_securite).ToLower() }
$cbSecu.Add_TextChanged({ if ($cbSecu.Focused -and $cbSecu.Text) { $chkSecu.Checked = $true } })
$f.Controls.Add($chkSecu); $f.Controls.Add($cbSecu); $script:y += 30
$l = New-Object System.Windows.Forms.Label; $l.Text = 'Revu(e) dans'; $l.Location = New-Object System.Drawing.Point 20, ($script:y + 3); $l.AutoSize = $true; $f.Controls.Add($l)
$cbDelai = New-Object System.Windows.Forms.ComboBox
[void]$cbDelai.Items.AddRange(@('Non', '1 mois', '3 mois', '6 mois', '1 an')); $cbDelai.Text = 'Non'
$cbDelai.Location = New-Object System.Drawing.Point 175, $script:y; $cbDelai.Width = 120
$f.Controls.Add($cbDelai); $script:y += 34

# ---- Bon d'examens complémentaires : rubrique fermée, elle s'ouvre si on coche « Oui » ----
$script:y += 6; Add-Titre 'Bon d''examens complémentaires'
$chkBon = New-Object System.Windows.Forms.CheckBox
$chkBon.Text = 'Oui, faire aussi un bon d''examens (il s''ouvre dans un 2e Word)'; $chkBon.AutoSize = $true
$chkBon.Location = New-Object System.Drawing.Point 20, $script:y; $f.Controls.Add($chkBon); $script:y += 28
$zoneBon = New-Object System.Windows.Forms.Panel
$zoneBon.Location = New-Object System.Drawing.Point 0, $script:y; $zoneBon.Width = 620; $zoneBon.Height = 0; $zoneBon.Visible = $false
$f.Controls.Add($zoneBon)
$script:cible = $zoneBon; $script:y = 0
$neLe = ''
$dn = ([string]$lu.date_naissance -replace '[Oo]', '0' -replace '[lI|]', '1')
if ($dn -match '(\d{2})\s*[/.\-]\s*(\d{2})\s*[/.\-]\s*(\d{4})') { $neLe = "$($Matches[1])/$($Matches[2])/$($Matches[3])" }
$tbNeLe = Add-Champ 'Né(e) le' $neLe $true 110
$tbNumBon = Add-Champ 'Bon n°' (Get-NumeroBon) $false 110
$l = New-Object System.Windows.Forms.Label; $l.Text = '(le dernier numéro + 1 est proposé)'; $l.ForeColor = [System.Drawing.Color]::Gray; $l.AutoSize = $true
$l.Location = New-Object System.Drawing.Point 295, ($script:y - 25); $zoneBon.Controls.Add($l)
$groupesBon = @()
try { $groupesBon = @(Read-ListeExamens $FichierExamens) } catch { }
$casesBon = @()   # pour chaque groupe : les cases, dans l'ordre des examens
foreach ($g in $groupesBon) {
    $l = New-Object System.Windows.Forms.Label; $l.Text = $g.titre; $l.AutoSize = $true
    $l.Font = New-Object System.Drawing.Font 'Segoe UI', 9, ([System.Drawing.FontStyle]::Bold)
    $l.Location = New-Object System.Drawing.Point 20, ($script:y + 2); $zoneBon.Controls.Add($l); $script:y += 24
    $liste = @(); $col = 0
    foreach ($e in $g.items) {
        $c = New-Object System.Windows.Forms.CheckBox
        $c.Text = $e; $c.AutoSize = $true
        $large = if ($c.PreferredSize.Width -gt 195) { 2 } else { 1 }
        if ($col + $large -gt 3) { $col = 0; $script:y += 24 }
        $c.Location = New-Object System.Drawing.Point (30 + 200 * $col), $script:y
        $zoneBon.Controls.Add($c); $liste += $c
        $col += $large; if ($col -ge 3) { $col = 0; $script:y += 24 }
    }
    if ($col -ne 0) { $script:y += 24 }
    $casesBon += , $liste
}
$l = New-Object System.Windows.Forms.Label; $l.Text = 'Autres (un examen par ligne, écrivez ce que vous voulez)'; $l.AutoSize = $true
$l.Font = New-Object System.Drawing.Font 'Segoe UI', 9, ([System.Drawing.FontStyle]::Bold)
$l.Location = New-Object System.Drawing.Point 20, ($script:y + 4); $zoneBon.Controls.Add($l); $script:y += 26
$tbAutresBon = New-Object System.Windows.Forms.TextBox
$tbAutresBon.Multiline = $true; $tbAutresBon.AcceptsReturn = $true; $tbAutresBon.ScrollBars = 'Vertical'
$tbAutresBon.Location = New-Object System.Drawing.Point 20, $script:y; $tbAutresBon.Size = New-Object System.Drawing.Size 595, 60
$zoneBon.Controls.Add($tbAutresBon); $script:y += 66
$hauteurBon = $script:y
$script:cible = $f; $script:y = $zoneBon.Bottom + 12
$nbAvantBoutons = $f.Controls.Count

$btnOk = New-Object System.Windows.Forms.Button; $btnOk.Text = 'Créer le courrier'; $btnOk.Size = New-Object System.Drawing.Size 160, 34
$btnOk.Location = New-Object System.Drawing.Point 290, $script:y
$btnAnn = New-Object System.Windows.Forms.Button; $btnAnn.Text = 'Annuler'; $btnAnn.Size = New-Object System.Drawing.Size 140, 34
$btnAnn.Location = New-Object System.Drawing.Point 465, $script:y; $btnAnn.DialogResult = 'Cancel'
# Dépannage de la lecture d'écran : un simple lien, discret
$btnBrut = New-Object System.Windows.Forms.LinkLabel; $btnBrut.Text = 'Lecture brute de l''écran'; $btnBrut.AutoSize = $true
$btnBrut.Location = New-Object System.Drawing.Point 20, ($script:y + 10)
$btnBrut.Add_LinkClicked({ Show-LectureBrute $lu })
$f.Controls.Add($btnBrut)
$f.Controls.Add($btnOk); $f.Controls.Add($btnAnn)
$f.AcceptButton = $btnOk; $f.CancelButton = $btnAnn
# « Corriger » / « Replier » : ouvre ou ferme les champs du salarié, tout le reste suit
$apresId = @(for ($i = $nbApresId; $i -lt $f.Controls.Count; $i++) { $f.Controls[$i] })
function Set-Identite([bool]$ouvert) {
    $f.SuspendLayout()
    $h = if ($ouvert) { $hauteurId } else { 0 }
    $delta = $h - $pnlId.Height
    $pnlId.Height = $h; $pnlId.Visible = $ouvert
    foreach ($c in $apresId) { $c.Top += $delta }
    $lnkId.Text = $(if ($ouvert) { 'Replier' } else { 'Corriger' })
    $f.ResumeLayout()
    if ($ouvert) { $tbNom.Focus() }
}
$lnkId.Add_LinkClicked({ Set-Identite (-not $pnlId.Visible) })
# Tout ce qui est sous la partie du motif descend ou remonte quand on change de motif
$script:apres = @(for ($i = $nbAvant; $i -lt $f.Controls.Count; $i++) { $f.Controls[$i] })
# Les boutons descendent quand la rubrique « Bon d'examens » s'ouvre
$apresBon = @(for ($i = $nbAvantBoutons; $i -lt $f.Controls.Count; $i++) { $f.Controls[$i] })
$chkBon.Add_CheckedChanged({
    $f.SuspendLayout()
    $h = if ($chkBon.Checked) { $hauteurBon } else { 0 }
    $delta = $h - $zoneBon.Height
    $zoneBon.Height = $h; $zoneBon.Visible = $chkBon.Checked
    foreach ($c in $apresBon) { $c.Top += $delta }
    $f.ResumeLayout()
    if ($chkBon.Checked) { $f.ScrollControlIntoView($zoneBon) }
})
$cbMotif.Add_SelectedIndexChanged({ $f.SuspendLayout(); Update-Zone; $f.ResumeLayout() })
# Retour dans la fenêtre après « Modifier ces cases » : si le courrier affiché a changé, ses cases sont reconstruites
$f.Add_Activated({
    if ($f.TopMost) { return }
    try { Update-Motifs } catch { return }
    $i = $infos[[string]$cbMotif.SelectedItem]
    if ($i -and $i.change) {
        foreach ($k in @($infos.Keys)) { $infos[$k].change = $false }
        $f.SuspendLayout(); Update-Zone; $f.ResumeLayout()
    }
})
$btnOk.Add_Click({
    $manque = @()
    if (-not $cbCiv.SelectedItem) { $manque += 'civilité' }
    if (-not $tbNom.Text.Trim()) { $manque += 'nom' }
    if (-not $tbAge.Text.Trim()) { $manque += 'âge' }
    if ($chkBon.Checked) {
        $nb = 0; foreach ($liste in $casesBon) { foreach ($c in $liste) { if ($c.Checked) { $nb++ } } }
        if (-not $nb -and -not $tbAutresBon.Text.Trim()) { $manque += 'au moins un examen sur le bon (ou décochez « Oui »)' }
    }
    if ($manque.Count) {
        if (-not $pnlId.Visible -and ($manque -match 'civilité|nom|âge')) { Set-Identite $true }
        [void][System.Windows.Forms.MessageBox]::Show("À compléter : " + ($manque -join ', '), 'Courrier MT'); return
    }
    $f.DialogResult = 'OK'; $f.Close()
})
$f.Add_Shown({
    $f.Activate()
    if ($pnlTa.Visible) { $tbTa1.Focus() } elseif ($script:recCtrls.Count) { $script:recCtrls[0][0].Focus() }
})

if ($f.ShowDialog() -ne 'OK') { exit }

# ---------------- Construction du texte ----------------
$civ = [string]$cbCiv.SelectedItem
$fem = $civ -eq 'Mme'
$nom = $tbNom.Text.Trim()
$poste = Format-Poste $tbPoste.Text $civ
$emp = $tbEmp.Text.Trim()

$frChoisis = @($frcv | Where-Object { $cases[$_].Checked } | ForEach-Object {
    $t = $_.ToLower() -replace 'cv$', 'cardiovasculaires'
    if (($_ -eq 'Surpoids' -or $_ -eq 'Obésité') -and $imc -gt 0) { $t += " (IMC $($imc.ToString([Globalization.CultureInfo]'fr-FR')))" }
    $t })
$infoMotif = $infos[[string]$cbMotif.SelectedItem]
$phrasesRecueil = @()
for ($i = 0; $i -lt $script:recCtrls.Count; $i++) {
    $p = Format-Groupe $infoMotif.groupes[$i] (Get-Reponses $script:recCtrls[$i])
    if ($p) { $phrasesRecueil += $p }
}
$phraseRecueil = $phrasesRecueil -join ' '
$phraseFrcv = if ($frChoisis.Count) { "Facteurs de risque cardiovasculaire associés : $(Join-Liste $frChoisis)." } else { "Pas d'autre facteur de risque cardiovasculaire retrouvé." }

$typeSecu = $cbSecu.Text.Trim()
$phrasePoste = ''
if ($chkSecu.Checked) { $phrasePoste = "Son état de santé n'est pas compatible avec le maintien à son poste de sécurité$(if ($typeSecu) { " ($($typeSecu.ToLower()))" })." }

$e = if ($fem) { 'e' } else { '' }
$phraseAptitude = ''
if ($rbRestr.Checked) {
    $r = $tbRestr.Text.Trim()
    $phraseAptitude = if ($r) { " Dans l'attente, je l'ai déclaré$e apte avec restriction ($r)." } else { " Dans l'attente, je l'ai déclaré$e apte avec restriction." }
} elseif ($rbInapte.Checked) { $phraseAptitude = " Dans l'attente, je l'ai déclaré$e temporairement inapte à son poste." }

$valeurs = @{
    '{TYPE_VISITE}' = $tbVisite.Text.Trim(); '{CIVILITE}' = $civ; '{NOM_PRENOM}' = $nom; '{AGE}' = $tbAge.Text.Trim()
    '{POSTE}' = $poste; '{EMPLOYEUR}' = $emp; '{TA1}' = $tbTa1.Text.Trim(); '{TA2}' = $tbTa2.Text.Trim()
    '{PHRASE_TA2}' = $(if ($chkTa2.Checked -and $tbTa2.Text.Trim()) { ", recontrôlée à $($tbTa2.Text.Trim()) mmHg" } else { '' })
    '{IL_ELLE}' = $(if ($fem) { 'Elle' } else { 'Il' }); '{LE_LA}' = $(if ($fem) { 'la' } else { 'le' }); '{E}' = $e
    '{PHRASE_FRCV}' = $phraseFrcv; '{PHRASE_POSTE}' = $phrasePoste; '{PHRASE_APTITUDE}' = $phraseAptitude; '{RECUEIL}' = $phraseRecueil; '{DELAI}' = $cbDelai.Text.Trim()
}
# Blocs de style du médecin (assistant de réglage) : ouverture, demande, suivi, remerciement, appel, formule
$blocsStyle = @()
if (Test-Path $FichierStyle) { $blocsStyle = @((Read-Json $FichierStyle).blocs) }
$style = if (Test-Propriete $med 'style') { $med.style } else { $null }
$tu = $true
if (Test-Propriete $style 'tu') { $tu = [bool]$style.tu }
$champsStyle = @{ civ = $civ; nom = $nom; age = $tbAge.Text.Trim(); poste = $poste; emp = $emp; visite = $tbVisite.Text.Trim(); delai = $cbDelai.Text.Trim() }
foreach ($cle in @('ouverture', 'demande', 'suivi', 'remerciement')) {
    $valeurs['{' + $cle.ToUpper() + '}'] = Format-Style (Get-TexteBloc $blocsStyle $style $cle) $champsStyle $tu $fem
}
# « Revu(e) dans : Non » : pas de phrase de suivi
$delaiTexte = $cbDelai.Text.Trim()
if (-not $delaiTexte -or $delaiTexte -match '^(?i)non$') { $valeurs['{SUIVI}'] = '' }
$appel = Format-Style (Get-TexteBloc $blocsStyle $style 'appel') $champsStyle $tu $fem $false
$formule = Format-Style (Get-TexteBloc $blocsStyle $style 'formule') $champsStyle $tu $fem $false

$motifNom = [string]$cbMotif.SelectedItem
$brut = $infoMotif.corps
# Pas d'étiquette {RECUEIL} dans le courrier : les phrases vont à la fin du premier paragraphe
if ($phraseRecueil -and -not $brut.Contains('{RECUEIL}')) {
    $p = [regex]::Match($brut, '(?s)^\s*Objet\s*:[^\n]*\n\s*\n')
    $debut = if ($p.Success) { $p.Length } else { 0 }
    $fin = $brut.IndexOf("`n`n", $debut); if ($fin -lt 0) { $fin = $brut.TrimEnd().Length }
    $brut = $brut.Insert($fin, " $phraseRecueil")
}
foreach ($k in $valeurs.Keys) { $brut = $brut.Replace($k, $valeurs[$k]) }
$brut = Format-Accords $brut $tu $fem
$blocs = @(($brut -replace "`r", '') -split "`n\s*`n" | ForEach-Object { (($_ -replace "`n", ' ') -replace '\s{2,}', ' ' -replace ' \.', '.').Trim() } | Where-Object { $_ })
$objet = 'Courrier médical'
if ($blocs[0] -match '^Objet\s*:\s*(.+)$') { $objet = $Matches[1].Trim(); $blocs = @($blocs | Select-Object -Skip 1) }

$culture = [Globalization.CultureInfo]'fr-FR'
$auj = Get-Date
$jour = if ($auj.Day -eq 1) { '1er' } else { [string]$auj.Day }
$dateTexte = "$jour $($auj.ToString('MMMM yyyy', $culture))"
$lieuDate = if ($med.lieu) { "$($med.lieu), le $dateTexte" } else { "Le $dateTexte" }
$naiss = $tbNaiss.Text.Trim()
$nomFamille = ($nom -split '\s+')[0]
$concernant = "$civ $nom"
if ($naiss -and ($naiss -ne $nomFamille)) { $concernant += " ($(if ($fem) { 'née' } else { 'né' }) $naiss)" }
$concernant += ", $($tbAge.Text.Trim()) ans"
$posteMaj = $poste
if ($posteMaj) { $posteMaj = $posteMaj.Substring(0, 1).ToUpper() + $posteMaj.Substring(1) }
$entreprise = (@($emp, $posteMaj) | Where-Object { $_ }) -join ' — '

# ---------------- Courrier Word ----------------
# Le courrier est écrit directement dans un .docx, sur le papier à en-tête (en-tête, pied de page, police)
. (Join-Path $PSScriptRoot 'Word.ps1')
function Get-Champ([string]$nom) { if (Test-Propriete $med $nom) { return [string]$med.$nom } return '' }
try {
    $fonction = Get-Champ 'fonction'; if (-not $fonction) { $fonction = 'Médecin du travail' }
    $gris = @{ couleur = '666666'; taille = 10 }
    $entete = @(@{ t = (Get-Champ 'nom_entete'); f = @{ b = $true; couleur = '1B3A6B' } }, @{ t = $fonction; f = @{ i = $true; couleur = '666666'; taille = 10 } })
    $service = Get-Champ 'service'; if ($service -eq 'Service de santé au travail') { $service = 'SISTRA — Papeete' }
    if ($service) { $entete += @{ t = $service; f = $gris } }
    if (Get-Champ 'tel') { $entete += @{ t = "Tél. : $(Get-Champ 'tel')"; f = $gris } }
    if (Get-Champ 'rpps') { $entete += @{ t = "RPPS : $(Get-Champ 'rpps')"; f = $gris } }
    if (Get-Champ 'mail') { $entete += @{ t = "Email : $(Get-Champ 'mail')"; f = $gris } }
    $png = if (Get-Champ 'signature') { Join-Path $DossierMedecins (Get-Champ 'signature') } else { '' }

    $dossier = if (Get-Champ 'dossier_courriers') { [Environment]::ExpandEnvironmentVariables((Get-Champ 'dossier_courriers')) } else { Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Courriers' }
    if (-not (Test-Path $dossier)) { New-Item -ItemType Directory -Path $dossier | Out-Null }
    $morceaux = $nom -split '\s+'
    $prenom = if ($morceaux.Count -gt 1) { $morceaux[1] } else { '' }
    $nomFichier = ("{0}_{1}_{2}_{3}" -f $auj.ToString('yyyy-MM-dd'), $morceaux[0], $prenom, $motifNom) -replace '[\\/:*?"<>|]', '' -replace '\s+', '-' -replace '_+', '_'
    $chemin = Join-Path $dossier "$nomFichier.docx"; $n = 2
    while (Test-Path $chemin) { $chemin = Join-Path $dossier "$($nomFichier)_$n.docx"; $n++ }

    New-CourrierDocx $Modele $chemin @{
        entete = $entete; lieu_date = $lieuDate; objet = $objet; concernant = $concernant; entreprise = $entreprise
        appel = $appel; paragraphes = $blocs; formule = $formule
        signature = $png; nom_signature = (Get-Champ 'nom_signature'); fonction = $fonction
    }
} catch {
    Show-Message ("Le courrier n'a pas pu être créé :`n" + $_.Exception.Message) 'Courrier MT' 'Error'; exit
}

# Bon d'examens (rubrique cochée « Oui ») : 2e document
$cheminBon = ''
if ($chkBon.Checked) {
    $gs = @()
    for ($i = 0; $i -lt $groupesBon.Count; $i++) {
        $items = @()
        for ($j = 0; $j -lt $groupesBon[$i].items.Count; $j++) { $items += @{ nom = $groupesBon[$i].items[$j]; coche = $casesBon[$i][$j].Checked } }
        $gs += @{ titre = $groupesBon[$i].titre; items = $items }
    }
    try {
        $cheminBon = Save-BonExamens $med @{
            numero = $tbNumBon.Text.Trim(); date = $auj.ToString('dd/MM/yyyy'); nom = $nom; naissance = $(if ($naiss -and $naiss -ne $nomFamille) { $naiss } else { '' })
            ne_le = $tbNeLe.Text.Trim(); employeur = $emp; poste = $posteMaj; groupes = $gs; autres = $tbAutresBon.Text
        }
    } catch {
        Show-Message ("Le courrier est créé, mais pas le bon d'examens :`n" + $_.Exception.Message) 'Courrier MT' 'Warning'
    }
}

# Ouverture dans Word pour relecture (les fichiers sont déjà enregistrés) : le bon, puis le courrier devant
if ($cheminBon) { Open-Word $cheminBon -Pdf }
Open-Word $chemin
