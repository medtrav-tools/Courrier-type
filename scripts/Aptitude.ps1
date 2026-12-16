# Attestation d'aptitude : Ctrl+Alt+A dans le dossier salarié -> fenêtre de saisie -> attestation Word + PDF.
# Tout se fait en local.

. (Join-Path $PSScriptRoot 'commun.ps1')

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

# L'OCR confond parfois 0/O, 1/l, et lit « 09:00 » en « 09.00 », « 09 : 00 » ou « 0900 »
function ConvertTo-ChiffresOcr([string]$t) {
    if (-not $t) { return '' }
    return ($t -replace '[Oo]', '0' -replace '[lI|]', '1' -replace '[;,]', ':')
}
function Get-HeureLue([string]$texte) {
    $t = ConvertTo-ChiffresOcr $texte
    if (-not $t) { return '' }
    $reste = $t
    $m = [regex]::Match($t, '\d{2}\s*[/.\-]\s*\d{2}\s*[/.\-]\s*\d{4}')
    if ($m.Success) { $reste = $t.Substring($m.Index + $m.Length) }
    $motif = if ($m.Success) { '(?<!\d)(\d{1,2})\s*[:h.]?\s*(\d{2})(?!\d)' } else { '(?<!\d)(\d{1,2})\s*[:h]\s*(\d{2})(?!\d)' }
    $h = [regex]::Match($reste, $motif)
    if ($h.Success) {
        $hh = [int]$h.Groups[1].Value; $mm = [int]$h.Groups[2].Value
        if ($hh -le 23 -and $mm -le 59) { return ('{0:00}h{1:00}' -f $hh, $mm) }
    }
    return ''
}

$ModeleApt = Get-Modele 'Attestation_aptitude.dotx'

# ---------------- Lecture de l'écran ----------------
$actif = Get-FenetreActive
$zones = Read-Zones
if (-not $zones) { Show-Message "Les zones de lecture ne sont pas encore réglées. Lancez d'abord « Courrier MT - réglage des zones » depuis le Bureau." 'Aptitude MT' 'Warning'; exit }
$classe = ''
if ($zones._fenetre) { $classe = $zones._fenetre.classe }
$fen = Find-FenetreLogiciel $classe
if (-not $fen -and $actif -and $classe -and $actif.Classe -eq $classe) { $fen = $actif }
if (-not $fen) { Show-Message "Fenêtre du logiciel introuvable. Ouvrez le dossier du salarié puis refaites Ctrl+Alt+A." 'Aptitude MT' 'Warning'; exit }

$lu = @{}
try {
    $cap = Get-CaptureFenetre $fen.Handle
    $lu = Read-ZonesParallele $cap.Image $zones @('date_heure','type_rdv','nom_prenom','sexe','categorie','employeur','poste')
} catch {
    Show-Message ("Lecture de l'écran impossible :`n" + $_.Exception.Message) 'Aptitude MT' 'Error'; exit
} finally { if ($cap) { $cap.Image.Dispose() } }

$utilisateur = ''
if ($fen.Titre -match 'User\s*=\s*([^\[\]]+?)\s*\[') { $utilisateur = $Matches[1].Trim() }
$cfgFichier = Join-Path $DossierMedecins "$utilisateur.json"
if (-not (Test-Path $cfgFichier)) { $cfgFichier = Get-ChildItem $DossierMedecins -Filter *.json | Select-Object -First 1 -ExpandProperty FullName }
$med = Get-Content $cfgFichier -Raw -Encoding UTF8 | ConvertFrom-Json

# Interprétation
$civ = ''
$sx = Remove-Accents $lu.sexe
if ($sx -match '(?i)fem') { $civ = 'Mme' } elseif ($sx -match '(?i)mas') { $civ = 'M.' }
$nom = (($lu.nom_prenom -split ',')[0]).Trim()
$cat = ''
# Tolérant aux erreurs d'OCR (SM0, SMQ…) et s'appuie aussi sur le libellé long
$catTxt = (Remove-Accents $lu.categorie).ToLower()
if ($catTxt -match 'ordinaire|\bsm[o0q]\b') { $cat = 'SMO' } elseif ($catTxt -match 'renforc|\bsmr\b') { $cat = 'SMR' }
$tv = (Remove-Accents $lu.type_rdv).ToLower()
$typeIdx = 7
if ($tv -match 'embauche') { $typeIdx = $(if ($cat -eq 'SMR') { 1 } else { 2 }) }
elseif ($tv -match 'quinquennal') { $typeIdx = 5 }
elseif ($tv -match 'annuel|periodique|suivi') {
    # Le logiciel appelle « Visite annuelle » toute visite périodique : c'est la catégorie qui tranche
    if ($cat -eq 'SMO') { $typeIdx = 4 } else { $typeIdx = 3 }
}
elseif ($tv -match 'reprise') { $typeIdx = 6 }
$date = (Get-Date).ToString('dd/MM/yyyy'); $arrivee = ''
$arrivee = Get-HeureLue $lu.date_heure
$dh = ConvertTo-ChiffresOcr $lu.date_heure
if ($dh -match '(\d{2})\s*[/.\-]\s*(\d{2})\s*[/.\-]\s*(\d{4})') { $date = "$($Matches[1])/$($Matches[2])/$($Matches[3])" }
$depart = (Get-Date).ToString("HH'h'mm")

# ---------------- Fenêtre de saisie ----------------
$orange = [System.Drawing.Color]::FromArgb(255, 255, 214, 153)
$f = New-Object System.Windows.Forms.Form
$f.Text = "Attestation d'aptitude : vérifiez puis validez"
$f.StartPosition = 'CenterScreen'; $f.TopMost = $true
$f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false
$f.ClientSize = New-Object System.Drawing.Size 640, 700
$f.Font = New-Object System.Drawing.Font 'Segoe UI', 9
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
$tbNom   = Add-Champ 'NOM, prénom' $nom
$tbEmp   = Add-Champ 'Entreprise' $lu.employeur
$tbPoste = Add-Champ 'Poste de travail' (Format-Poste $lu.poste $civ)

$script:y += 6; Add-Titre 'Visite'
$types = @('Embauche SMR', 'Embauche SMO', 'Annuelle (SMR)', 'Bisannuelle (SMO)', 'Quinquennale (SMO)', 'Reprise', 'Autres')
$radios = @()
$col = 0
for ($i = 0; $i -lt $types.Count; $i++) {
    $rb = New-Object System.Windows.Forms.RadioButton
    $rb.Text = $types[$i]; $rb.AutoSize = $true
    $rb.Location = New-Object System.Drawing.Point (20 + 205 * $col), $script:y
    $f.Controls.Add($rb); $radios += $rb
    $col++; if ($col -eq 3) { $col = 0; $script:y += 24 }
}
if ($col -ne 0) { $script:y += 26 }
$radios[$typeIdx - 1].Checked = $true
$tbDate = Add-Champ 'Date' $date $true 110
$tbArr  = Add-Champ 'Heure d''arrivée' $arrivee $true 80
$tbDep  = Add-Champ 'Heure de départ' $depart $true 80

$script:y += 6; Add-Titre 'Avis médical'
$note = New-Object System.Windows.Forms.Label
$note.Text = "Ce document part chez l'employeur : aucune information médicale, seulement l'avis et les restrictions."
$note.ForeColor = [System.Drawing.Color]::Gray; $note.AutoSize = $true
$note.Location = New-Object System.Drawing.Point 20, $script:y; $f.Controls.Add($note); $script:y += 24

$tbAvis = New-Object System.Windows.Forms.TextBox
$tbAvis.Multiline = $true; $tbAvis.ScrollBars = 'Vertical'; $tbAvis.MaxLength = 450; $tbAvis.AcceptsReturn = $true
$tbAvis.Location = New-Object System.Drawing.Point 20, ($script:y + 34); $tbAvis.Size = New-Object System.Drawing.Size 595, 110

$phrases = [ordered]@{
    'Apte'                    = 'Apte au poste de travail.'
    'Apte avec restrictions'  = 'Apte au poste de travail avec restrictions : '
    'Inapte temporaire'       = 'Inapte temporaire au poste de travail.'
    'Aménagement de poste'    = 'Aménagement de poste à prévoir : '
}
$xb = 20
foreach ($k in $phrases.Keys) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $k; $b.Tag = $phrases[$k]; $b.AutoSize = $true; $b.Height = 28
    $b.Location = New-Object System.Drawing.Point $xb, $script:y
    $b.Add_Click({ param($s)
        if ($tbAvis.Text.Trim()) { $tbAvis.AppendText("`r`n" + $s.Tag) } else { $tbAvis.Text = $s.Tag }
        $tbAvis.Focus(); $tbAvis.SelectionStart = $tbAvis.Text.Length })
    $f.Controls.Add($b); $xb += 148
}
$f.Controls.Add($tbAvis); $script:y += 34 + 118

$l = New-Object System.Windows.Forms.Label; $l.Text = 'Prochaine visite'; $l.Location = New-Object System.Drawing.Point 20, ($script:y + 3); $l.AutoSize = $true; $f.Controls.Add($l)
$cbProch = New-Object System.Windows.Forms.ComboBox
[void]$cbProch.Items.AddRange(@('', 'dans 1 mois', 'dans 3 mois', 'dans 6 mois', 'dans 1 an', 'dans 2 ans', 'dans 3 ans', 'dans 5 ans', 'à la reprise'))
$cbProch.Location = New-Object System.Drawing.Point 175, $script:y; $cbProch.Width = 160
$f.Controls.Add($cbProch)
$lblCat = New-Object System.Windows.Forms.Label; $lblCat.ForeColor = [System.Drawing.Color]::Gray; $lblCat.AutoSize = $true
$lblCat.Location = New-Object System.Drawing.Point 345, ($script:y + 3); $f.Controls.Add($lblCat)
$script:y += 40

# Périodicité d'office : SMR = 1 an, SMO = 2 ans (déduit de la case cochée, sinon de la catégorie lue)
function Update-ProchaineVisite {
    $idx = 0; for ($i = 0; $i -lt $radios.Count; $i++) { if ($radios[$i].Checked) { $idx = $i + 1 } }
    $c = switch ($idx) { 1 { 'SMR' } 3 { 'SMR' } 2 { 'SMO' } 4 { 'SMO' } 5 { 'SMO' } default { $cat } }
    if ($c -eq 'SMR') { $cbProch.Text = 'dans 1 an'; $lblCat.Text = 'SMR : 1 an d''office' }
    elseif ($c -eq 'SMO') { $cbProch.Text = 'dans 2 ans'; $lblCat.Text = 'SMO : 2 ans d''office' }
    else { $lblCat.Text = 'Catégorie non lue : à choisir' }
}
foreach ($rb in $radios) { $rb.Add_CheckedChanged({ param($s) if ($s.Checked) { Update-ProchaineVisite } }) }
Update-ProchaineVisite

$btnOk = New-Object System.Windows.Forms.Button; $btnOk.Text = "Créer l'attestation"; $btnOk.Size = New-Object System.Drawing.Size 160, 34
$btnOk.Location = New-Object System.Drawing.Point 290, $script:y
$btnAnn = New-Object System.Windows.Forms.Button; $btnAnn.Text = 'Annuler'; $btnAnn.Size = New-Object System.Drawing.Size 140, 34
$btnAnn.Location = New-Object System.Drawing.Point 465, $script:y; $btnAnn.DialogResult = 'Cancel'
$btnBrut = New-Object System.Windows.Forms.Button; $btnBrut.Text = 'Voir la lecture brute'; $btnBrut.Size = New-Object System.Drawing.Size 150, 34
$btnBrut.Location = New-Object System.Drawing.Point 20, $script:y
$btnBrut.Add_Click({ Show-LectureBrute $lu })
$f.Controls.Add($btnBrut)
$f.Controls.Add($btnOk); $f.Controls.Add($btnAnn)
$f.CancelButton = $btnAnn
$btnOk.Add_Click({
    $manque = @()
    if (-not $tbNom.Text.Trim()) { $manque += 'nom' }
    if (-not $tbAvis.Text.Trim()) { $manque += 'avis médical' }
    if ($manque.Count) { [void][System.Windows.Forms.MessageBox]::Show("À compléter : " + ($manque -join ', '), 'Aptitude MT'); return }
    $f.DialogResult = 'OK'; $f.Close()
})
$f.ClientSize = New-Object System.Drawing.Size 640, ($script:y + 50)
$f.Add_Shown({ $f.Activate(); $tbAvis.Focus() })

if ($f.ShowDialog() -ne 'OK') { exit }

# ---------------- Remplissage ----------------
$avis = ($tbAvis.Text.Trim() -replace "`r`n", "`n")
if ($cbProch.Text.Trim()) { $avis += "`nProchaine visite : $($cbProch.Text.Trim())." }
$avis = $avis -replace "`n", "`r"
$typeChoisi = 0
for ($i = 0; $i -lt $radios.Count; $i++) { if ($radios[$i].Checked) { $typeChoisi = $i + 1 } }

$jetons = [ordered]@{
    '«ENTREPRISE»' = $tbEmp.Text.Trim(); '«DATE»' = $tbDate.Text.Trim(); '«NOM»' = $tbNom.Text.Trim()
    '«POSTE»' = $tbPoste.Text.Trim(); '«ARRIVEE»' = $tbArr.Text.Trim(); '«DEPART»' = $tbDep.Text.Trim()
    '«MEDECIN»' = $med.nom_signature; '«AVIS»' = $avis
}
for ($i = 1; $i -le 7; $i++) { $jetons["«X$i»"] = $(if ($i -eq $typeChoisi) { 'X' } else { '' }) }

try {
    try { $word = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application') } catch { $word = New-Object -ComObject Word.Application }
    $word.Visible = $true
    $doc = $word.Documents.Add($ModeleApt)

    function Find-Jeton([string]$jeton) {
        $r = $doc.Content
        $r.Find.ClearFormatting()
        if ($r.Find.Execute($jeton)) { return $r } else { return $null }
    }
    foreach ($k in $jetons.Keys) {
        for ($n = 0; $n -lt 10; $n++) { $r = Find-Jeton $k; if (-not $r) { break }; $r.Text = $jetons[$k] }
    }
    $png = if ($med.signature) { Join-Path $DossierMedecins $med.signature } else { '' }
    $cachet = if ($med.cachet) { Join-Path $DossierMedecins $med.cachet } else { '' }
    for ($n = 0; $n -lt 10; $n++) {
        $r = Find-Jeton '«SIGNATURE»'; if (-not $r) { break }
        $r.Text = ''
        if ($cachet -and (Test-Path $cachet)) { $c = $doc.InlineShapes.AddPicture($cachet, $false, $true, $r); $c.LockAspectRatio = -1; $c.Height = 50 }
        if ($png -and (Test-Path $png)) { $s = $doc.InlineShapes.AddPicture($png, $false, $true, $r); $s.LockAspectRatio = -1; $s.Height = 48 }
    }

    $dossier = if ($med.dossier_aptitudes) { [Environment]::ExpandEnvironmentVariables($med.dossier_aptitudes) } else { Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Aptitudes' }
    if (-not (Test-Path $dossier)) { New-Item -ItemType Directory -Path $dossier | Out-Null }
    $morceaux = $tbNom.Text.Trim() -split '\s+'
    $prenom = if ($morceaux.Count -gt 1) { $morceaux[1] } else { '' }
    $nomFichier = ("{0}_{1}_{2}_aptitude" -f (Get-Date).ToString('yyyy-MM-dd'), $morceaux[0], $prenom) -replace '[\\/:*?"<>|]', '' -replace '\s+', '-' -replace '_+', '_'
    $chemin = Join-Path $dossier "$nomFichier.docx"; $n = 2
    while (Test-Path $chemin) { $chemin = Join-Path $dossier "$($nomFichier)_$n.docx"; $n++ }
    $doc.SaveAs2($chemin, 16)
    $doc.ExportAsFixedFormat(([IO.Path]::ChangeExtension($chemin, '.pdf')), 17)
    $doc.Activate()
    $word.Activate()
} catch {
    Show-Message ("L'attestation n'a pas pu être créée dans Word :`n" + $_.Exception.Message) 'Aptitude MT' 'Error'
}
