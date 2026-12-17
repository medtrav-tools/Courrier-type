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
function Add-PrepositionA([string]$s) {
    $s = $s.Trim()
    if ($s -match '^(le) (.+)$')  { return "au $($Matches[2])" }
    if ($s -match '^(les) (.+)$') { return "aux $($Matches[2])" }
    if ($s -match '^(au|aux|à) ') { return $s }
    return "à $s"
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
    $lu = Read-ZonesParallele $cap.Image $zones @('type_rdv','nom_prenom','nom_naissance','sexe','age','employeur','poste','ta_max','ta_min','imc')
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
$motifs = @(Get-ChildItem $DossierMotifs -Filter *.txt | Sort-Object Name)
# Motifs décochés par le médecin dans l'assistant de réglage
if (Test-Propriete $med 'motifs_masques') {
    $visibles = @($motifs | Where-Object { @($med.motifs_masques) -notcontains $_.BaseName })
    if ($visibles.Count) { $motifs = $visibles }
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

Add-Titre 'Identité (lue à l''écran : vérifiez)'
$l = New-Object System.Windows.Forms.Label; $l.Text = 'Civilité'; $l.Location = New-Object System.Drawing.Point 20, ($script:y + 3); $l.AutoSize = $true; $f.Controls.Add($l)
$cbCiv = New-Object System.Windows.Forms.ComboBox; $cbCiv.DropDownStyle = 'DropDownList'
[void]$cbCiv.Items.AddRange(@('M.', 'Mme')); $cbCiv.Location = New-Object System.Drawing.Point 175, $script:y; $cbCiv.Width = 80
if ($civ) { $cbCiv.SelectedItem = $civ } else { $cbCiv.BackColor = $orange }
$f.Controls.Add($cbCiv); $script:y += 28
$tbNom      = Add-Champ 'Nom Prénom' $nomPrenom
$tbNaiss    = Add-Champ 'Nom de naissance' $lu.nom_naissance $false
$tbAge      = Add-Champ 'Âge' $age $true 60
$tbEmp      = Add-Champ 'Employeur' $lu.employeur
$tbPoste    = Add-Champ 'Poste' $lu.poste
$tbVisite   = Add-Champ 'Type de visite' $typeVisite

$script:y += 6; Add-Titre 'Courrier'
$l = New-Object System.Windows.Forms.Label; $l.Text = 'Motif'; $l.Location = New-Object System.Drawing.Point 20, ($script:y + 3); $l.AutoSize = $true; $f.Controls.Add($l)
$cbMotif = New-Object System.Windows.Forms.ComboBox; $cbMotif.DropDownStyle = 'DropDownList'
foreach ($m in $motifs) { [void]$cbMotif.Items.Add($m.BaseName) }
if ($cbMotif.Items.Count -gt 0) { $cbMotif.SelectedIndex = 0 }
$cbMotif.Location = New-Object System.Drawing.Point 175, $script:y; $cbMotif.Width = 200
$f.Controls.Add($cbMotif); $script:y += 28
$tbTa1 = Add-Champ 'TA 1re mesure' $ta1 $true 100
$tbTa2 = Add-Champ 'TA recontrôlée' '' $true 100

$script:y += 6; Add-Titre 'Facteurs de risque cardiovasculaire'
$frcv = @('Tabagisme actif', 'Surpoids', 'Obésité', 'Dyslipidémie connue', 'Diabète connu', 'Antécédents familiaux CV', 'Sédentarité')
$cases = @{}
$col = 0
foreach ($fr in $frcv) {
    $c = New-Object System.Windows.Forms.CheckBox
    $c.Text = $fr; $c.AutoSize = $true
    $c.Location = New-Object System.Drawing.Point (20 + 205 * $col), $script:y
    $f.Controls.Add($c); $cases[$fr] = $c
    $col++; if ($col -eq 3) { $col = 0; $script:y += 24 }
}
if ($col -ne 0) { $script:y += 24 }
if ($imc -ge 30) { $cases['Obésité'].Checked = $true } elseif ($imc -ge 25) { $cases['Surpoids'].Checked = $true }
if ($imc -gt 0) {
    $l = New-Object System.Windows.Forms.Label; $l.Text = "IMC lu : $imc"; $l.ForeColor = [System.Drawing.Color]::Gray
    $l.Location = New-Object System.Drawing.Point 20, $script:y; $l.AutoSize = $true; $f.Controls.Add($l); $script:y += 22
}

$script:y += 6; Add-Titre 'Expositions du poste'
$l = New-Object System.Windows.Forms.Label; $l.Text = 'Métier'; $l.Location = New-Object System.Drawing.Point 20, ($script:y + 3); $l.AutoSize = $true; $f.Controls.Add($l)
$cbMetier = New-Object System.Windows.Forms.ComboBox; $cbMetier.DropDownStyle = 'DropDownList'
[void]$cbMetier.Items.Add('(aucun)')
foreach ($m in $base) { [void]$cbMetier.Items.Add($m.metier) }
$cbMetier.Location = New-Object System.Drawing.Point 175, $script:y; $cbMetier.Width = 320; $cbMetier.DropDownHeight = 400
$f.Controls.Add($cbMetier); $script:y += 30
$clExpo = New-Object System.Windows.Forms.CheckedListBox
$clExpo.CheckOnClick = $true
$clExpo.Location = New-Object System.Drawing.Point 20, $script:y; $clExpo.Size = New-Object System.Drawing.Size 595, 112
$f.Controls.Add($clExpo); $script:y += 118
$tbAutres = Add-Champ 'Autres (ex. : au froid)' '' $false

$chkSecu = New-Object System.Windows.Forms.CheckBox
$chkSecu.Text = 'Poste de sécurité :'; $chkSecu.AutoSize = $true
$chkSecu.Location = New-Object System.Drawing.Point 20, ($script:y + 2)
$cbSecu = New-Object System.Windows.Forms.ComboBox
[void]$cbSecu.Items.AddRange(@('Conduite de véhicule', "Conduite d'engins", 'Travail en hauteur', 'Navigation', 'Plongée', 'Aéronautique'))
$cbSecu.Location = New-Object System.Drawing.Point 175, $script:y; $cbSecu.Width = 220
$f.Controls.Add($chkSecu); $f.Controls.Add($cbSecu); $script:y += 30

$cbMetier.Add_SelectedIndexChanged({
    $clExpo.Items.Clear()
    $m = $base | Where-Object { $_.metier -eq $cbMetier.SelectedItem } | Select-Object -First 1
    if ($m) {
        foreach ($e in ($m.expositions -split '\|')) { [void]$clExpo.Items.Add($e, $true) }
        if ($m.poste_securite) { $chkSecu.Checked = $true; $cbSecu.Text = $m.poste_securite } else { $chkSecu.Checked = $false; $cbSecu.Text = '' }
    }
})
if ($meilleur) { $cbMetier.SelectedItem = $meilleur.metier } else { $cbMetier.SelectedIndex = 0 }

$script:y += 6; Add-Titre 'Aptitude et suivi'
$rbApte = New-Object System.Windows.Forms.RadioButton; $rbApte.Text = 'Apte (pas de mention)'; $rbApte.Checked = $true
$rbRestr = New-Object System.Windows.Forms.RadioButton; $rbRestr.Text = 'Apte avec restriction'
$rbInapte = New-Object System.Windows.Forms.RadioButton; $rbInapte.Text = 'Inapte temporaire'
$xr = 20; foreach ($rb in @($rbApte, $rbRestr, $rbInapte)) { $rb.AutoSize = $true; $rb.Location = New-Object System.Drawing.Point $xr, $script:y; $f.Controls.Add($rb); $xr += 200 }
$script:y += 26
$tbRestr = Add-Champ 'Restriction' '' $false
$l = New-Object System.Windows.Forms.Label; $l.Text = 'Revu(e) dans'; $l.Location = New-Object System.Drawing.Point 20, ($script:y + 3); $l.AutoSize = $true; $f.Controls.Add($l)
$cbDelai = New-Object System.Windows.Forms.ComboBox
[void]$cbDelai.Items.AddRange(@('1 mois', '3 mois', '6 mois', '1 an')); $cbDelai.Text = '1 mois'
$cbDelai.Location = New-Object System.Drawing.Point 175, $script:y; $cbDelai.Width = 120
$f.Controls.Add($cbDelai); $script:y += 40

$btnOk = New-Object System.Windows.Forms.Button; $btnOk.Text = 'Créer le courrier'; $btnOk.Size = New-Object System.Drawing.Size 160, 34
$btnOk.Location = New-Object System.Drawing.Point 290, $script:y
$btnAnn = New-Object System.Windows.Forms.Button; $btnAnn.Text = 'Annuler'; $btnAnn.Size = New-Object System.Drawing.Size 140, 34
$btnAnn.Location = New-Object System.Drawing.Point 465, $script:y; $btnAnn.DialogResult = 'Cancel'
$btnBrut = New-Object System.Windows.Forms.Button; $btnBrut.Text = 'Voir la lecture brute'; $btnBrut.Size = New-Object System.Drawing.Size 150, 34
$btnBrut.Location = New-Object System.Drawing.Point 20, $script:y
$btnBrut.Add_Click({ Show-LectureBrute $lu })
$f.Controls.Add($btnBrut)
$f.Controls.Add($btnOk); $f.Controls.Add($btnAnn)
$f.AcceptButton = $btnOk; $f.CancelButton = $btnAnn
$btnOk.Add_Click({
    $manque = @()
    if (-not $cbCiv.SelectedItem) { $manque += 'civilité' }
    if (-not $tbNom.Text.Trim()) { $manque += 'nom' }
    if (-not $tbAge.Text.Trim()) { $manque += 'âge' }
    if ($manque.Count) { [void][System.Windows.Forms.MessageBox]::Show("À compléter : " + ($manque -join ', '), 'Courrier MT'); return }
    $f.DialogResult = 'OK'; $f.Close()
})
$f.Add_Shown({ $f.Activate(); $tbTa2.Focus() })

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
$phraseFrcv = if ($frChoisis.Count) { "Facteurs de risque cardiovasculaire associés : $(Join-Liste $frChoisis)." } else { "Pas d'autre facteur de risque cardiovasculaire retrouvé." }

$expos = @($clExpo.CheckedItems | ForEach-Object { Add-PrepositionA $_ })
if ($tbAutres.Text.Trim()) { $expos += ($tbAutres.Text -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
$phrasePoste = if ($expos.Count) { "Son poste l'expose $(Join-Liste $expos)." } else { '' }
if ($chkSecu.Checked -and $cbSecu.Text.Trim()) { $phrasePoste = ("$phrasePoste Il s'agit d'un poste de sécurité ($($cbSecu.Text.Trim().ToLower())).").Trim() }

$e = if ($fem) { 'e' } else { '' }
$phraseAptitude = ''
if ($rbRestr.Checked) {
    $r = $tbRestr.Text.Trim()
    $phraseAptitude = if ($r) { " Dans l'attente, je l'ai déclaré$e apte avec restriction ($r)." } else { " Dans l'attente, je l'ai déclaré$e apte avec restriction." }
} elseif ($rbInapte.Checked) { $phraseAptitude = " Dans l'attente, je l'ai déclaré$e temporairement inapte à son poste." }

$valeurs = @{
    '{TYPE_VISITE}' = $tbVisite.Text.Trim(); '{CIVILITE}' = $civ; '{NOM_PRENOM}' = $nom; '{AGE}' = $tbAge.Text.Trim()
    '{POSTE}' = $poste; '{EMPLOYEUR}' = $emp; '{TA1}' = $tbTa1.Text.Trim(); '{TA2}' = $tbTa2.Text.Trim()
    '{IL_ELLE}' = $(if ($fem) { 'Elle' } else { 'Il' }); '{LE_LA}' = $(if ($fem) { 'la' } else { 'le' }); '{E}' = $e
    '{PHRASE_FRCV}' = $phraseFrcv; '{PHRASE_POSTE}' = $phrasePoste; '{PHRASE_APTITUDE}' = $phraseAptitude; '{DELAI}' = $cbDelai.Text.Trim()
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
$appel = Format-Style (Get-TexteBloc $blocsStyle $style 'appel') $champsStyle $tu $fem $false
$formule = Format-Style (Get-TexteBloc $blocsStyle $style 'formule') $champsStyle $tu $fem $false

$motifNom = [string]$cbMotif.SelectedItem
$brut = Get-Content (Join-Path $DossierMotifs "$motifNom.txt") -Raw -Encoding UTF8
foreach ($k in $valeurs.Keys) { $brut = $brut.Replace($k, $valeurs[$k]) }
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

# ---------------- Word ----------------
try {
    try { $word = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application') } catch { $word = New-Object -ComObject Word.Application }
    $word.Visible = $true
    $doc = $word.Documents.Add($Modele)

    function Set-Champ([string]$tag, [string]$texte) {
        $col = $doc.SelectContentControlsByTag($tag)
        for ($i = 1; $i -le $col.Count; $i++) { $col.Item($i).Range.Text = $texte }
        return $col.Count
    }
    # Pour un modèle Word personnel sans champ prévu : on remplace le texte d'origine
    function Set-TexteRemplace([string]$ancien, [string]$nouveau) {
        $fd = $doc.Content.Find
        $fd.ClearFormatting(); $fd.Replacement.ClearFormatting()
        [void]$fd.Execute($ancien, $true, $false, $false, $false, $false, $true, 0, $false, $nouveau, 2)
    }
    [void](Set-Champ 'med_nom' $med.nom_entete)
    [void](Set-Champ 'med_tel' ("Tél. : " + $med.tel))
    [void](Set-Champ 'med_mail' ("Email : " + $med.mail))
    [void](Set-Champ 'med_signature' $med.nom_signature)
    if ((Test-Propriete $med 'fonction') -and $med.fonction) { [void](Set-Champ 'med_fonction' $med.fonction) }
    if ((Test-Propriete $med 'service') -and $med.service) { [void](Set-Champ 'med_service' $med.service) }
    $rpps = if (Test-Propriete $med 'rpps') { [string]$med.rpps } else { '' }
    $ccRpps = $doc.SelectContentControlsByTag('med_rpps')
    for ($i = $ccRpps.Count; $i -ge 1; $i--) {
        if ($rpps.Trim()) { $ccRpps.Item($i).Range.Text = "RPPS : $($rpps.Trim())" } else { $ccRpps.Item($i).Range.Paragraphs.Item(1).Range.Delete() | Out-Null }
    }
    [void](Set-Champ 'lieu_date' $lieuDate)
    [void](Set-Champ 'objet' $objet)
    [void](Set-Champ 'concernant' $concernant)
    [void](Set-Champ 'entreprise' $entreprise)
    [void](Set-Champ 'corps' ($blocs -join "`r"))
    if ($appel -and (Set-Champ 'appel' $appel) -eq 0) { Set-TexteRemplace 'Cher(e) confrère,' $appel }
    if ($formule -and (Set-Champ 'formule' $formule) -eq 0) { Set-TexteRemplace 'Confraternellement,' $formule }

    # Signature : insérée seulement ici, après validation
    $sig = $doc.SelectContentControlsByTag('signature')
    if ($sig.Count -ge 1) {
        $cc = $sig.Item(1)
        $cc.Range.Text = ''
        $png = if ($med.signature) { Join-Path $DossierMedecins $med.signature } else { '' }
        if ($png -and (Test-Path $png)) {
            $img = $doc.InlineShapes.AddPicture($png, $false, $true, $cc.Range)
            $img.LockAspectRatio = -1
            $img.Height = 48
        }
    }
    # On retire les champs : le courrier final est un document Word ordinaire
    for ($i = $doc.ContentControls.Count; $i -ge 1; $i--) { $doc.ContentControls.Item($i).Delete($false) }

    # Enregistrement immédiat
    $dossier = if ($med.dossier_courriers) { [Environment]::ExpandEnvironmentVariables($med.dossier_courriers) } else { Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Courriers' }
    if (-not (Test-Path $dossier)) { New-Item -ItemType Directory -Path $dossier | Out-Null }
    $morceaux = $nom -split '\s+'
    $prenom = if ($morceaux.Count -gt 1) { $morceaux[1] } else { '' }
    $nomFichier = ("{0}_{1}_{2}_{3}" -f $auj.ToString('yyyy-MM-dd'), $morceaux[0], $prenom, $motifNom) -replace '[\\/:*?"<>|]', '' -replace '\s+', '-' -replace '_+', '_'
    $chemin = Join-Path $dossier "$nomFichier.docx"; $n = 2
    while (Test-Path $chemin) { $chemin = Join-Path $dossier "$($nomFichier)_$n.docx"; $n++ }
    $doc.SaveAs2($chemin, 16)
    $doc.Activate()
    $word.Activate()
} catch {
    Show-Message ("Le courrier n'a pas pu être créé dans Word :`n" + $_.Exception.Message) 'Courrier MT' 'Error'
}
