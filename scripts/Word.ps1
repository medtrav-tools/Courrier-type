# Fabrique le courrier .docx directement, sans piloter Word :
# du modèle (papier à en-tête) on garde l'en-tête, le pied de page, les marges et la police ;
# le corps du courrier est écrit ici. N'importe quel .dotx ou .docx peut donc servir de papier à en-tête.

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function ConvertTo-TexteXml([string]$s) { return [Security.SecurityElement]::Escape([string]$s) }

# Un morceau de texte : $f peut contenir b (gras), i (italique), couleur (ex. '1B3A6B'), taille (en points)
function New-RunXml([string]$texte, [hashtable]$f = @{}) {
    $p = ''
    if ($f.police) { $p += "<w:rFonts w:ascii=`"$($f.police)`" w:hAnsi=`"$($f.police)`" w:cs=`"$($f.police)`"/>" }
    if ($f.b) { $p += '<w:b/><w:bCs/>' }
    if ($f.i) { $p += '<w:i/><w:iCs/>' }
    if ($f.couleur) { $p += "<w:color w:val=`"$($f.couleur)`"/>" }
    if ($f.taille) { $t = [int]($f.taille * 2); $p += "<w:sz w:val=`"$t`"/><w:szCs w:val=`"$t`"/>" }
    if ($p) { $p = "<w:rPr>$p</w:rPr>" }
    return "<w:r>$p<w:t xml:space=`"preserve`">$(ConvertTo-TexteXml $texte)</w:t></w:r>"
}

# Un paragraphe : $p peut contenir jc ('left','right','both','center'), avant / apres (en points),
# bordure (couleur d'un filet sous le paragraphe), interligne (en points, exact)
function New-ParaXml([string]$runs, [hashtable]$p = @{}) {
    $pp = ''
    if ($p.bordure) { $pp += "<w:pBdr><w:bottom w:val=`"single`" w:sz=`"8`" w:space=`"2`" w:color=`"$($p.bordure)`"/></w:pBdr>" }
    $sp = ''
    if ($null -ne $p.avant) { $sp += " w:before=`"$([int]($p.avant * 20))`"" }
    if ($null -ne $p.apres) { $sp += " w:after=`"$([int]($p.apres * 20))`"" }
    if ($p.interligne) { $sp += " w:line=`"$([int]($p.interligne * 20))`" w:lineRule=`"exact`"" }
    if ($sp) { $pp += "<w:spacing$sp/>" }
    if ($p.jc) { $pp += "<w:jc w:val=`"$($p.jc)`"/>" }
    if ($pp) { $pp = "<w:pPr>$pp</w:pPr>" }
    return "<w:p>$pp$runs</w:p>"
}

function Get-TailleImage([string]$chemin) {
    try {
        $img = [System.Drawing.Image]::FromFile($chemin)
        try { return @($img.Width, $img.Height) } finally { $img.Dispose() }
    } catch { }
    $o = [IO.File]::ReadAllBytes($chemin)
    if ($o.Length -gt 24 -and $o[1] -eq 0x50 -and $o[2] -eq 0x4E -and $o[3] -eq 0x47) {
        $l = ($o[16] -shl 24) -bor ($o[17] -shl 16) -bor ($o[18] -shl 8) -bor $o[19]
        $h = ($o[20] -shl 24) -bor ($o[21] -shl 16) -bor ($o[22] -shl 8) -bor $o[23]
        return @($l, $h)
    }
    # JPEG : taille lue dans le marqueur SOF
    if ($o.Length -gt 4 -and $o[0] -eq 0xFF -and $o[1] -eq 0xD8) {
        $i = 2
        while ($i + 9 -lt $o.Length) {
            if ($o[$i] -ne 0xFF) { $i++; continue }
            $m = $o[$i + 1]
            if ($m -ge 0xC0 -and $m -le 0xCF -and $m -notin 0xC4, 0xC8, 0xCC) {
                return @((($o[$i + 7] -shl 8) -bor $o[$i + 8]), (($o[$i + 5] -shl 8) -bor $o[$i + 6]))
            }
            $i += 2 + (($o[$i + 2] -shl 8) -bor $o[$i + 3])
        }
    }
    return @(300, 100)
}

function New-ImageXml([string]$relId, [int]$largeurPx, [int]$hauteurPx, [double]$hauteurPt, [int]$numero = 9001) {
    $cy = [int64]($hauteurPt * 12700)
    $cx = [int64]($cy * $largeurPx / [Math]::Max(1, $hauteurPx))
    return '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
        "<wp:extent cx=`"$cx`" cy=`"$cy`"/><wp:docPr id=`"$numero`" name=`"Image$numero`"/>" +
        '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
        '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="0" name="image"/><pic:cNvPicPr/></pic:nvPicPr>' +
        "<pic:blipFill><a:blip r:embed=`"$relId`" xmlns:r=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships`"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>" +
        "<pic:spPr><a:xfrm><a:off x=`"0`" y=`"0`"/><a:ext cx=`"$cx`" cy=`"$cy`"/></a:xfrm><a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom></pic:spPr>" +
        '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
}

function Read-EntreeZip($entree) {
    $sr = New-Object IO.StreamReader($entree.Open(), [Text.Encoding]::UTF8)
    try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
}

# $c : entete (lignes du bloc médecin : @{ t; f }), lieu_date, objet, concernant, entreprise, appel,
#      paragraphes (tableau), formule, signature (chemin d'image ou vide), nom_signature, fonction
function New-CourrierDocx([string]$modele, [string]$sortie, [hashtable]$c) {
    $bleu = '1B3A6B'; $gris = '666666'
    $corps = New-Object Text.StringBuilder
    $lignes = @($c.entete)
    for ($i = 0; $i -lt $lignes.Count; $i++) {
        $apres = if ($i -eq $lignes.Count - 1) { 15 } else { 1 }
        [void]$corps.Append((New-ParaXml (New-RunXml $lignes[$i].t $lignes[$i].f) @{ apres = $apres }))
    }
    [void]$corps.Append((New-ParaXml (New-RunXml $c.lieu_date) @{ jc = 'right'; apres = 15 }))
    foreach ($l in @(@('Objet : ', $c.objet), @('Concernant : ', $c.concernant), @('Entreprise : ', $c.entreprise))) {
        if ($l[1]) { [void]$corps.Append((New-ParaXml ((New-RunXml $l[0] @{ b = $true }) + (New-RunXml $l[1])) @{ apres = 3 })) }
    }
    [void]$corps.Append((New-ParaXml '' @{ apres = 12 }))
    if ($c.appel) { [void]$corps.Append((New-ParaXml (New-RunXml $c.appel) @{ apres = 12 })) }
    foreach ($p in @($c.paragraphes)) {
        if ($p) { [void]$corps.Append((New-ParaXml (New-RunXml $p) @{ jc = 'both'; apres = 8 })) }
    }
    if ($c.formule) { [void]$corps.Append((New-ParaXml (New-RunXml $c.formule) @{ avant = 6; apres = 6 })) }
    $images = @()
    if ($c.signature -and (Test-Path $c.signature)) {
        $taille = Get-TailleImage $c.signature
        $images += @{ chemin = $c.signature }
        [void]$corps.Append((New-ParaXml (New-ImageXml 'rIdCmtImg1' $taille[0] $taille[1] $(if ($taille[0] -lt 2.5 * $taille[1]) { 80 } else { 48 })) @{ jc = 'right'; apres = 0 }))
    } else {
        [void]$corps.Append((New-ParaXml '' @{ apres = 24 }))
    }
    [void]$corps.Append((New-ParaXml (New-RunXml $c.nom_signature @{ b = $true; couleur = $bleu }) @{ jc = 'right'; apres = 1 }))
    if ($c.fonction) { [void]$corps.Append((New-ParaXml (New-RunXml $c.fonction @{ couleur = $gris; taille = 10 }) @{ jc = 'right'; apres = 0 })) }
    Write-DocxModele $modele $sortie $corps.ToString() $images
}

# Écrit $sortie (.docx) : le corps $corpsXml sur le papier à en-tête $modele (en-tête, pied de page, marges, police).
# $images : @{ chemin } dans l'ordre, appelées rIdCmtImg1, rIdCmtImg2… dans le corps.
# $textes : remplacements de texte dans les autres parties (ex. 'word/footer2.xml' = @(@('ancien', 'nouveau'))).
function Write-DocxModele([string]$modele, [string]$sortie, [string]$corpsXml, [object[]]$images = @(), [hashtable]$textes = @{}) {
    if (Test-Path $sortie) { Remove-Item $sortie -Force }
    # Le modèle est lu en mémoire, en laissant les autres programmes l'ouvrir (Word, synchronisation OneDrive…)
    $octets = $null
    for ($essai = 1; -not $octets; $essai++) {
        try {
            $fs = New-Object IO.FileStream($modele, [IO.FileMode]::Open, [IO.FileAccess]::Read, ([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
            try { $ms = New-Object IO.MemoryStream; $fs.CopyTo($ms); $octets = $ms.ToArray() } finally { $fs.Dispose() }
        } catch {
            if ($essai -ge 5) { throw "Le papier à en-tête est bloqué par un autre programme : $modele" }
            Start-Sleep -Milliseconds 400
        }
    }
    $src = New-Object IO.Compression.ZipArchive((New-Object IO.MemoryStream(,$octets)), [IO.Compression.ZipArchiveMode]::Read)
    $dst = [IO.Compression.ZipFile]::Open($sortie, 'Create')
    try {
        $remplacements = @{}
        # Corps : on garde la balise d'ouverture du document (espaces de noms) et la mise en page (sectPr : marges, en-tête, pied)
        $doc = Read-EntreeZip $src.GetEntry('word/document.xml')
        $debut = $doc.Substring(0, $doc.IndexOf('<w:body>') + '<w:body>'.Length)
        $m = [regex]::Match($doc, '<w:sectPr[\s>][\s\S]*</w:sectPr>\s*</w:body>')
        $sect = if ($m.Success) { $m.Value -replace '\s*</w:body>$', '' } else { '' }
        $remplacements['word/document.xml'] = $debut + $corpsXml + $sect + '</w:body></w:document>'

        # Le modèle (.dotx) devient un document (.docx)
        $ct = Read-EntreeZip $src.GetEntry('[Content_Types].xml')
        $ct = $ct.Replace('application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml')
        $ct = $ct.Replace('application/vnd.ms-word.template.macroEnabledTemplate.main+xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml')
        $medias = @()
        for ($n = 0; $n -lt $images.Count; $n++) {
            $ext = if ($images[$n].chemin -match '\.jpe?g$') { 'jpeg' } else { 'png' }
            $medias += @{ id = "rIdCmtImg$($n + 1)"; cible = "media/cmt_image$($n + 1).$ext"; chemin = $images[$n].chemin }
            if ($ct -notmatch "Extension=`"$ext`"") { $ct = $ct -replace '(<Types[^>]*>)', "`$1<Default Extension=`"$ext`" ContentType=`"image/$ext`"/>" }
        }
        $remplacements['[Content_Types].xml'] = $ct

        if ($medias.Count) {
            $rels = Read-EntreeZip $src.GetEntry('word/_rels/document.xml.rels')
            foreach ($m in $medias) {
                $rels = $rels.Replace('</Relationships>', "<Relationship Id=`"$($m.id)`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image`" Target=`"$($m.cible)`"/></Relationships>")
            }
            $remplacements['word/_rels/document.xml.rels'] = $rels
        }
        foreach ($partie in $textes.Keys) {
            $e = $src.GetEntry($partie)
            if (-not $e) { continue }
            $x = Read-EntreeZip $e
            foreach ($paire in $textes[$partie]) { $x = $x.Replace((ConvertTo-TexteXml $paire[0]), (ConvertTo-TexteXml $paire[1])) }
            $remplacements[$partie] = $x
        }

        foreach ($e in $src.Entries) {
            if (@($medias | Where-Object { "word/$($_.cible)" -eq $e.FullName }).Count) { continue }
            $n = $dst.CreateEntry($e.FullName, [IO.Compression.CompressionLevel]::Optimal)
            $out = $n.Open()
            try {
                if ($remplacements.ContainsKey($e.FullName)) {
                    $o = (New-Object Text.UTF8Encoding $false).GetBytes($remplacements[$e.FullName])
                    $out.Write($o, 0, $o.Length)
                } else {
                    $in = $e.Open(); try { $in.CopyTo($out) } finally { $in.Dispose() }
                }
            } finally { $out.Dispose() }
        }
        foreach ($m in $medias) {
            $n = $dst.CreateEntry("word/$($m.cible)")
            $out = $n.Open()
            try { $o = [IO.File]::ReadAllBytes($m.chemin); $out.Write($o, 0, $o.Length) } finally { $out.Dispose() }
        }
    } finally {
        $src.Dispose(); $dst.Dispose()
    }
}

# ---------- Bon « Examens complémentaires prescrits » (Ctrl+Alt+O) ----------
# Reproduit le bon papier du SISTRA : A5 paysage, logo, titre, BON N°, lignes pointillées, cadre cachet/signature,
# tableau des actes (la case après l'intitulé), mentions de bas de page.
function New-CelluleXml([string]$contenu, [int]$largeur, [hashtable]$o = @{}) {
    $pr = "<w:tcW w:w=`"$largeur`" w:type=`"dxa`"/>"
    if ($o.span) { $pr += "<w:gridSpan w:val=`"$($o.span)`"/>" }
    if ($o.fusion) { $pr += "<w:vMerge w:val=`"$($o.fusion)`"/>" } elseif ($o.suite) { $pr += '<w:vMerge/>' }
    if ($o.cadre) {
        $c = ''; foreach ($cote in @('top', 'left', 'bottom', 'right')) { $c += "<w:$cote w:val=`"single`" w:sz=`"8`" w:space=`"0`" w:color=`"$($o.cadre)`"/>" }
        $pr += "<w:tcBorders>$c</w:tcBorders>"
    }
    if ($o.fond) { $pr += "<w:shd w:val=`"clear`" w:color=`"auto`" w:fill=`"$($o.fond)`"/>" }
    if ($o.vcentre) { $pr += '<w:vAlign w:val="center"/>' } elseif ($o.bas) { $pr += '<w:vAlign w:val="bottom"/>' }
    if (-not $contenu) { $contenu = '<w:p/>' }
    return "<w:tc><w:tcPr>$pr</w:tcPr>$contenu</w:tc>"
}
# $bordures : '' (aucune), une couleur (filets partout) ou 'cadre:couleur' (seulement le tour)
# $hauteur : hauteur minimale de chaque ligne (twips), pour des lignes régulières
function New-TableXml([int[]]$colonnes, [string[]]$lignes, [string]$bordures = '', [int]$marge = 100, [int]$hauteur = 0) {
    $trPr = '<w:cantSplit/>' + $(if ($hauteur) { "<w:trHeight w:val=`"$hauteur`" w:hRule=`"atLeast`"/>" } else { '' })
    $total = ($colonnes | Measure-Object -Sum).Sum
    $cadre = $bordures -match '^cadre:(.+)$'; $coul = if ($cadre) { $Matches[1] } else { $bordures }
    $b = ''
    foreach ($cote in @('top', 'left', 'bottom', 'right', 'insideH', 'insideV')) {
        $trait = $coul -and (-not $cadre -or $cote -notmatch '^inside')
        $b += if ($trait) { "<w:$cote w:val=`"single`" w:sz=`"8`" w:space=`"0`" w:color=`"$coul`"/>" } else { "<w:$cote w:val=`"nil`"/>" }
    }
    $grille = ($colonnes | ForEach-Object { "<w:gridCol w:w=`"$_`"/>" }) -join ''
    return "<w:tbl><w:tblPr><w:tblW w:w=`"$total`" w:type=`"dxa`"/><w:tblBorders>$b</w:tblBorders><w:tblLayout w:type=`"fixed`"/>" +
        "<w:tblCellMar><w:top w:w=`"20`" w:type=`"dxa`"/><w:left w:w=`"$marge`" w:type=`"dxa`"/><w:bottom w:w=`"20`" w:type=`"dxa`"/><w:right w:w=`"$marge`" w:type=`"dxa`"/></w:tblCellMar></w:tblPr>" +
        "<w:tblGrid>$grille</w:tblGrid>" + (($lignes | ForEach-Object { "<w:tr><w:trPr>$trPr</w:trPr>$_</w:tr>" }) -join '') + '</w:tbl>'
}
# Paragraphe avec pointillés jusqu'à $pos (twips) : « Libellé valeur.......... »
function New-LignePointillee([string]$runs, [int]$pos, [hashtable]$p = @{}) {
    $pp = "<w:tabs><w:tab w:val=`"right`" w:leader=`"dot`" w:pos=`"$pos`"/></w:tabs><w:spacing w:before=`"$([int](20 * $(if ($null -ne $p.avant) { $p.avant } else { 5 })))`" w:after=`"0`"/>"
    return "<w:p><w:pPr>$pp</w:pPr>$runs<w:r><w:rPr><w:color w:val=`"$($p.couleur)`"/></w:rPr><w:tab/></w:r></w:p>"
}

# Les actes du bon papier, colonne par colonne (5 lignes) : nom = celui de la fenêtre, texte = tel qu'imprimé.
# Une case sans nom est un intitulé sans case ; « fusion » : la case occupe aussi la ligne suivante.
$GrilleBon = @(
    @(@{ nom = 'Audiogramme tonal' }, @{ nom = 'Tympanogramme' }, @{ nom = 'ECG de repos' }, @{ nom = 'ECG d''effort' }, @{ nom = 'EEG avec SLI' }),
    @(@{ nom = 'Radiographie pulmonaire' }, @{ texte = 'Radiographie grosses articulations :' }, @{ nom = 'Radiographie épaules'; texte = '- épaules' }, @{ nom = 'Radiographie hanches face'; texte = '- hanches face' }, @{ nom = 'Radiographie genoux profils'; texte = '- genoux profils' }),
    @(@{ nom = 'EFR' }, @{ nom = 'Électromyogramme' }, @{ nom = 'NFS-VS' }, @{ nom = 'TP-TCK' }, @{ nom = 'Glycémie' }),
    @(@{ nom = 'Créatininémie' }, @{ nom = 'Uricémie' }, @{ nom = 'Cholestérol total' }, @{ nom = 'Cholestérol HDL' }, @{ nom = 'Cholestérol LDL' }),
    @(@{ nom = 'Triglycérides' }, @{ nom = 'Gamma GT' }, @{ nom = 'Transaminases ASAT (GOT) / ALAT (GPT)'; fusion = $true }, $null, @{ nom = 'TPHA-VDRL' }),
    @(@{ nom = 'Cholinestérases' }, @{ nom = 'Dosage AcHbs' }, @{ nom = 'Plombémie - PPZ' }, @{ autres = $true }, @{ lignes = $true })
)

# Document Word autonome (sans papier à en-tête) : A5 paysage, police Calibri
function Write-DocxSimple([string]$sortie, [string]$corpsXml, [object[]]$images = @()) {
    $ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    $sect = '<w:sectPr><w:pgSz w:w="11906" w:h="8391" w:orient="landscape"/><w:pgMar w:top="420" w:right="620" w:bottom="360" w:left="620" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>'
    $parties = [ordered]@{}
    $parties['[Content_Types].xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
        '<Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'
    $parties['_rels/.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
    $parties['word/styles.xml'] = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><w:styles $ns><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=`"Calibri`" w:hAnsi=`"Calibri`" w:cs=`"Calibri`" w:eastAsia=`"Calibri`"/><w:noProof/><w:sz w:val=`"19`"/><w:szCs w:val=`"19`"/><w:lang w:val=`"fr-FR`"/></w:rPr></w:rPrDefault>" +
        '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>'
    $rels = '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    $medias = @()
    for ($n = 0; $n -lt $images.Count; $n++) {
        $ext = if ($images[$n].chemin -match '\.jpe?g$') { 'jpeg' } else { 'png' }
        $cible = "media/cmt_image$($n + 1).$ext"
        $rels += "<Relationship Id=`"rIdCmtImg$($n + 1)`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image`" Target=`"$cible`"/>"
        $medias += @{ cible = "word/$cible"; chemin = $images[$n].chemin }
    }
    $parties['word/_rels/document.xml.rels'] = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`">$rels</Relationships>"
    $parties['word/document.xml'] = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><w:document $ns><w:body>$corpsXml$sect</w:body></w:document>"
    if (Test-Path $sortie) { Remove-Item $sortie -Force }
    $dst = [IO.Compression.ZipFile]::Open($sortie, 'Create')
    try {
        foreach ($k in $parties.Keys) {
            $e = $dst.CreateEntry($k, [IO.Compression.CompressionLevel]::Optimal); $out = $e.Open()
            try { $o = (New-Object Text.UTF8Encoding $false).GetBytes($parties[$k]); $out.Write($o, 0, $o.Length) } finally { $out.Dispose() }
        }
        foreach ($m in $medias) {
            $e = $dst.CreateEntry($m.cible); $out = $e.Open()
            try { $o = [IO.File]::ReadAllBytes($m.chemin); $out.Write($o, 0, $o.Length) } finally { $out.Dispose() }
        }
    } finally { $dst.Dispose() }
}

# $b : numero, date, nom, naissance, ne_le, employeur, poste, groupes (@{ titre; items = @(@{ nom; coche }) }),
#      autres (texte libre, une ligne par examen), signature, cachet, logo (chemins d'images), nom_signature, fonction, rpps
function New-BonExamensDocx([string]$modele, [string]$sortie, [hashtable]$b) {
    $bleu = '2B4C9B'; $rouge = '9B2C2C'
    $f = @{ couleur = $bleu }
    $x = New-Object Text.StringBuilder
    $images = @()
    function Add-Image([string]$chemin, [double]$hauteurPt) {
        if (-not $chemin -or -not (Test-Path $chemin)) { return '' }
        $script:imagesBon += @{ chemin = $chemin }
        $t = Get-TailleImage $chemin; $n = $script:imagesBon.Count
        return New-ImageXml "rIdCmtImg$n" $t[0] $t[1] $hauteurPt (9100 + $n)
    }
    $script:imagesBon = @()
    $coches = @{}; foreach ($g in @($b.groupes)) { foreach ($it in @($g.items)) { if ($it.coche) { $coches[$it.nom] = $true } } }

    # En-tête : logo | titre et coordonnées | BON N°
    $logo = Add-Image $b.logo 76
    $centre = (New-ParaXml (New-RunXml 'EXAMENS COMPLÉMENTAIRES PRESCRITS' @{ b = $true; couleur = $bleu; taille = 13 }) @{ jc = 'center'; apres = 1 }) +
        (New-ParaXml ('<w:r><w:rPr><w:b/><w:i/><w:u w:val="single"/><w:color w:val="' + $bleu + '"/><w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">Service Interentreprises de Santé au Travail :</w:t></w:r>') @{ jc = 'center'; apres = 1 }) +
        (New-ParaXml (New-RunXml 'BP 972 – 98713 PAPEETE – Tél. 50 19 99 – Fax 45 63 64' @{ b = $true; couleur = $bleu; taille = 8.5 }) @{ jc = 'center'; apres = 0 }) +
        (New-ParaXml (New-RunXml 'E-mail : sistra@mail.pf - Site : www.sistra.pf' @{ b = $true; couleur = $bleu; taille = 8.5 }) @{ jc = 'center'; apres = 0 })
    $num = (New-RunXml 'BON N° ' @{ b = $true; couleur = $bleu; taille = 13 }) + $(if ($b.numero) { New-RunXml $b.numero @{ couleur = $rouge; taille = 18; police = 'Consolas' } } else { New-RunXml '………' @{ couleur = $bleu } })
    [void]$x.Append((New-TableXml @(2400, 5466, 2800) @((New-CelluleXml (New-ParaXml $logo @{ apres = 0 }) 2400 @{ vcentre = $true }) + (New-CelluleXml $centre 5466 @{ vcentre = $true }) + (New-CelluleXml (New-ParaXml $num @{ jc = 'right'; apres = 0 }) 2800 @{ vcentre = $true })) '' 40))

    # Identité (pointillés) | Date et cadre « Cachet et signature »
    $val = { param($t) if ($t) { New-RunXml " $t " @{ b = $true; couleur = '1A1A1A'; taille = 10 } } else { '' } }
    $ne = if ($b.ne_le) { & $val $b.ne_le } else { New-RunXml '……………/……………/……………' $f }
    $gauche = (New-LignePointillee ((New-RunXml 'Nom & Prénom' $f) + (& $val $b.nom)) 6050 @{ couleur = $bleu; avant = 4 }) +
        (New-LignePointillee ((New-RunXml 'Épouse' $f) + (& $val $b.naissance)) 6050 @{ couleur = $bleu }) +
        (New-ParaXml ((New-RunXml 'Né(e) le' $f) + $ne) @{ avant = 5; apres = 0 }) +
        (New-LignePointillee ((New-RunXml 'Nom de l''employeur' $f) + (& $val $b.employeur)) 6050 @{ couleur = $bleu }) +
        (New-LignePointillee ((New-RunXml 'Poste de travail' $f) + (& $val $b.poste)) 6050 @{ couleur = $bleu })
    $sig = ''
    foreach ($ch in @($b.cachet, $b.signature)) { $i = Add-Image $ch 46; if ($i) { $sig += $i + (New-RunXml '  ') } }
    $cadre = (New-ParaXml (New-RunXml 'Cachet et signature du médecin prescripteur :' @{ i = $true; couleur = $bleu; taille = 10 }) @{ apres = 0 }) +
        $(if ($sig) { New-ParaXml $sig @{ jc = 'center'; avant = 6; apres = 2 } } else { New-ParaXml '' @{ apres = 40 } }) +
        (New-ParaXml (New-RunXml (@($b.nom_signature, $(if ($b.rpps) { "RPPS $($b.rpps)" })) -join '  •  ').Trim(' •') @{ b = $true; couleur = $bleu; taille = 8 }) @{ jc = 'center'; apres = 0 })
    $droite = (New-LignePointillee ((New-RunXml 'Date' $f) + (& $val $b.date)) 4200 @{ couleur = $bleu; avant = 4 }) +
        (New-TableXml @(4300) @((New-CelluleXml $cadre 4300 @{ cadre = $bleu })) '' 80 1400) + '<w:p><w:pPr><w:spacing w:after="0" w:line="20" w:lineRule="exact"/></w:pPr></w:p>'
    [void]$x.Append((New-TableXml @(6300, 4366) @((New-CelluleXml $gauche 6300) + (New-CelluleXml $droite 4366)) '' 40))

    # Actes
    [void]$x.Append((New-ParaXml (New-RunXml 'Nature acte(s) demandé(s) :' @{ b = $true; couleur = $bleu; taille = 11 }) @{ jc = 'center'; avant = 4; apres = 3 }))
    $connus = @{}; foreach ($col in $GrilleBon) { foreach ($c in $col) { if ($c -and $c.nom) { $connus[$c.nom] = $true } } }
    $autres = @(([string]$b.autres -split "`r?`n") | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    # Une case cochée absente du bon papier (liste personnelle) va dans « Autres »
    foreach ($k in $coches.Keys) { if (-not $connus.ContainsKey($k)) { $autres = @($k) + $autres } }
    # Espace insécable : la case ne part jamais seule à la ligne
    $nb = [string][char]0xA0
    $case = { param($oui) if ($oui) { New-RunXml "$nb☒" @{ police = 'Segoe UI Symbol'; couleur = $bleu; taille = 10.5; b = $true } } else { New-RunXml "$nb☐" @{ police = 'Segoe UI Symbol'; couleur = $bleu; taille = 10.5 } } }
    $largeurs = @(1850, 1800, 1850, 1620, 1916, 1630)
    $pc = @{ apres = 0; interligne = 11.5 }
    $lignes = @()
    for ($r = 0; $r -lt 5; $r++) {
        $ligne = ''
        for ($c = 0; $c -lt 6; $c++) {
            $e = $GrilleBon[$c][$r]; $w = $largeurs[$c]
            if (-not $e) { $ligne += New-CelluleXml '' $w @{ suite = $true }; continue }
            if ($e.lignes) {
                $p = if ($autres.Count) { ($autres | ForEach-Object { New-LignePointillee (New-RunXml "$_ " @{ b = $true; couleur = '1A1A1A'; taille = 9 }) ($w - 120) @{ couleur = $bleu; avant = 0 } }) -join '' } else { New-LignePointillee '' ($w - 120) @{ couleur = $bleu; avant = 0 } }
                $ligne += New-CelluleXml $p $w @{ vcentre = $true }; continue
            }
            if ($e.autres) { $ligne += New-CelluleXml (New-ParaXml ((New-RunXml 'Autres' @{ couleur = $bleu; taille = 9 }) + (& $case ($autres.Count -gt 0))) $pc) $w @{ vcentre = $true }; continue }
            $texte = if ($e.texte) { $e.texte } else { $e.nom }
            $oui = $e.nom -and $coches.ContainsKey($e.nom)
            $runs = if ($oui) { New-RunXml $texte @{ b = $true; couleur = $bleu; taille = 9 } } else { New-RunXml $texte @{ couleur = $bleu; taille = 9 } }
            if ($e.nom) { $runs += & $case $oui }
            $o = @{ vcentre = $true }; if ($e.fusion) { $o.fusion = 'restart' }
            $ligne += New-CelluleXml (New-ParaXml $runs $pc) $w $o
        }
        $lignes += $ligne
    }
    [void]$x.Append((New-TableXml $largeurs $lignes "cadre:$bleu" 55 480))

    # Mentions
    [void]$x.Append((New-ParaXml (New-RunXml 'Ne seront remboursés que les actes notifiés. Tout examen complémentaire supplémentaire désiré par le spécialiste consulté, devra faire l''accord écrit du médecin du travail (un second bon sera nécessaire).' @{ i = $true; couleur = $bleu; taille = 8.5 }) @{ jc = 'both'; avant = 3; apres = 2 }))
    [void]$x.Append((New-ParaXml (New-RunXml 'BON À JOINDRE À LA FACTURE POUR RÈGLEMENT - Facture à adresser au SISTRA' @{ b = $true; i = $true; couleur = $bleu; taille = 11 }) @{ jc = 'center'; apres = 0 }))

    Write-DocxSimple $sortie $x.ToString() $script:imagesBon
}

# Crée le bon (dossier « Documents\Bons d'examens », ou dossier_bons du profil) et retient son numéro.
# $b : comme New-BonExamensDocx, sans les champs du médecin (signature, cachet, nom, fonction, RPPS), lus dans $med.
function Save-BonExamens($med, [hashtable]$b) {
    function Get-ChampMed([string]$n) { if (Test-Propriete $med $n) { return [string]$med.$n } return '' }
    if ("$($b.numero)" -match '^\d+$') { try { Save-Json $FichierBon @{ dernier = $b.numero } } catch { } }
    $dossier = if (Get-ChampMed 'dossier_bons') { [Environment]::ExpandEnvironmentVariables((Get-ChampMed 'dossier_bons')) } else { Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Bons d''examens' }
    if (-not (Test-Path $dossier)) { New-Item -ItemType Directory -Path $dossier | Out-Null }
    $morceaux = ([string]$b.nom).Trim() -split '\s+'
    $prenom = if ($morceaux.Count -gt 1) { $morceaux[1] } else { '' }
    $nomFichier = ("{0}_{1}_{2}_bon-examens" -f (Get-Date).ToString('yyyy-MM-dd'), $morceaux[0], $prenom) -replace '[\\/:*?"<>|]', '' -replace '\s+', '-' -replace '_+', '_'
    $chemin = Join-Path $dossier "$nomFichier.docx"; $n = 2
    while (Test-Path $chemin) { $chemin = Join-Path $dossier "$($nomFichier)_$n.docx"; $n++ }
    $b.signature = if (Get-ChampMed 'signature') { Join-Path $DossierMedecins (Get-ChampMed 'signature') } else { '' }
    $b.cachet = if (Get-ChampMed 'cachet') { Join-Path $DossierMedecins (Get-ChampMed 'cachet') } else { '' }
    $b.fonction = Get-ChampMed 'fonction'; if (-not $b.fonction) { $b.fonction = 'Médecin du travail' }
    $b.nom_signature = Get-ChampMed 'nom_signature'; $b.rpps = Get-ChampMed 'rpps'
    $b.logo = Get-Modele 'logo_bon.jpg'
    New-BonExamensDocx $Modele $chemin $b
    return $chemin
}

# Ouvre un document dans Word (celui qui est déjà lancé, sinon un nouveau) ; -Pdf : copie PDF enregistrée à côté
function Open-Word([string]$chemin, [switch]$Pdf) {
    try {
        try { $word = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application') } catch { $word = New-Object -ComObject Word.Application }
        $word.Visible = $true
        $doc = $word.Documents.Open($chemin)
        if ($Pdf) { try { $doc.ExportAsFixedFormat(([IO.Path]::ChangeExtension($chemin, '.pdf')), 17) } catch { } }
        $doc.Activate()
        $word.Activate()
    } catch {
        Start-Process $chemin
    }
}
