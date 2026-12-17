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
function New-CelluleXml([string]$contenu, [int]$largeur, [hashtable]$o = @{}) {
    $pr = "<w:tcW w:w=`"$largeur`" w:type=`"dxa`"/>"
    if ($o.span) { $pr += "<w:gridSpan w:val=`"$($o.span)`"/>" }
    if ($o.fond) { $pr += "<w:shd w:val=`"clear`" w:color=`"auto`" w:fill=`"$($o.fond)`"/>" }
    if ($o.vcentre) { $pr += '<w:vAlign w:val="center"/>' }
    if (-not $contenu) { $contenu = '<w:p/>' }
    return "<w:tc><w:tcPr>$pr</w:tcPr>$contenu</w:tc>"
}
# $bordures : '' (aucune) ou une couleur (filets fins tout autour et entre les cellules)
function New-TableXml([int[]]$colonnes, [string[]]$lignes, [string]$bordures = '') {
    $total = ($colonnes | Measure-Object -Sum).Sum
    $b = ''
    foreach ($cote in @('top', 'left', 'bottom', 'right', 'insideH', 'insideV')) {
        $b += if ($bordures) { "<w:$cote w:val=`"single`" w:sz=`"6`" w:space=`"0`" w:color=`"$bordures`"/>" } else { "<w:$cote w:val=`"nil`"/>" }
    }
    $grille = ($colonnes | ForEach-Object { "<w:gridCol w:w=`"$_`"/>" }) -join ''
    return "<w:tbl><w:tblPr><w:tblW w:w=`"$total`" w:type=`"dxa`"/><w:tblBorders>$b</w:tblBorders><w:tblLayout w:type=`"fixed`"/>" +
        '<w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
        "<w:tblGrid>$grille</w:tblGrid>" + (($lignes | ForEach-Object { "<w:tr><w:trPr><w:cantSplit/></w:trPr>$_</w:tr>" }) -join '') + '</w:tbl>'
}
# Répartit les groupes d'examens sur $n colonnes : un groupe trop long continue dans la colonne suivante (« (suite) »)
function Split-Colonnes($groupes, [int]$n = 3) {
    $total = 0; foreach ($g in $groupes) { $total += 1 + @($g.items).Count }
    $cible = [Math]::Ceiling($total / $n); $marge = $cible + 3
    $cols = @(); $col = @(); $h = 0
    foreach ($g in $groupes) {
        $items = @($g.items); $titre = $g.titre
        while ($items.Count) {
            if ($h -and ($h + 1 + $items.Count) -le $marge) {
                $col += , @{ titre = $titre; items = $items }; $h += 1 + $items.Count; $items = @()
            } elseif (-not $h -or (1 + $items.Count) -gt $cible) {
                if ($h -ge $cible -or ($cible - $h) -lt 2) { $cols += , $col; $col = @(); $h = 0 }
                $place = [Math]::Max(1, $cible - $h - 1)
                $pris = @($items | Select-Object -First $place)
                $col += , @{ titre = $titre; items = $pris }; $h += 1 + $pris.Count
                $items = @($items | Select-Object -Skip $pris.Count)
                if ($items.Count) { $titre = "$($g.titre) (suite)"; $cols += , $col; $col = @(); $h = 0 }
            } else { $cols += , $col; $col = @(); $h = 0 }
        }
    }
    if ($col.Count) { $cols += , $col }
    while ($cols.Count -lt $n) { $cols += , @() }
    return , $cols
}
# $b : numero, date, nom, naissance, ne_le, employeur, poste, groupes (@{ titre; items = @(@{ nom; coche }) }),
#      autres (texte libre, une ligne par examen), signature, cachet (chemins d'images), nom_signature, fonction, rpps
function New-BonExamensDocx([string]$modele, [string]$sortie, [hashtable]$b) {
    $bleu = '1B3A6B'; $gris = '666666'; $rouge = 'A3201A'; $largeur = 9638
    $x = New-Object Text.StringBuilder
    $sym = @{ police = 'Segoe UI Symbol' }
    $titre = New-ParaXml (New-RunXml 'EXAMENS COMPLÉMENTAIRES PRESCRITS' @{ b = $true; couleur = $bleu; taille = 15 }) @{ apres = 0 }
    $num = if ($b.numero) { (New-RunXml 'BON N° ' @{ b = $true; couleur = $bleu; taille = 11 }) + (New-RunXml $b.numero @{ b = $true; couleur = $rouge; taille = 15 }) } else { '' }
    [void]$x.Append((New-TableXml @(6638, 3000) @((New-CelluleXml $titre 6638 @{ vcentre = $true }) + (New-CelluleXml (New-ParaXml $num @{ jc = 'right'; apres = 0 }) 3000 @{ vcentre = $true }))))
    [void]$x.Append((New-ParaXml ((New-RunXml 'Date : ' @{ couleur = $gris }) + (New-RunXml $b.date @{ b = $true })) @{ jc = 'right'; avant = 2; apres = 4 }))

    # Identité
    $lig = @()
    $champs = @(@('Nom & prénom', $b.nom), @('Nom de naissance', $b.naissance), @('Né(e) le', $b.ne_le), @('Nom de l''employeur', $b.employeur), @('Poste de travail', $b.poste))
    foreach ($c in $champs) {
        if ($c[0] -eq 'Nom de naissance' -and -not $c[1]) { continue }
        $val = if ($c[1]) { New-RunXml $c[1] @{ b = $true } } else { New-RunXml '……………………………' @{ couleur = 'BBBBBB' } }
        $lig += (New-CelluleXml (New-ParaXml (New-RunXml $c[0] @{ couleur = $gris }) @{ apres = 0 }) 2600 @{ fond = 'EEF2F8' }) + (New-CelluleXml (New-ParaXml $val @{ apres = 0 }) 7038)
    }
    [void]$x.Append((New-TableXml @(2600, 7038) $lig 'C9D3E3'))

    # Examens : toutes les cases du bon papier, cochées ou non
    [void]$x.Append((New-ParaXml (New-RunXml 'Nature des acte(s) demandé(s)' @{ b = $true; couleur = $bleu; taille = 12 }) @{ jc = 'center'; avant = 8; apres = 4; bordure = $bleu }))
    $cols = Split-Colonnes $b.groupes 3
    $cellules = ''
    foreach ($col in $cols) {
        $p = ''
        foreach ($g in @($col)) {
            if (-not $g) { continue }
            $p += New-ParaXml (New-RunXml $g.titre @{ b = $true; couleur = $bleu; taille = 10 }) @{ avant = 3; apres = 1 }
            foreach ($it in @($g.items)) {
                $p += if ($it.coche) { New-ParaXml ((New-RunXml '☒ ' ($sym + @{ couleur = $bleu; taille = 12 })) + (New-RunXml $it.nom @{ b = $true; taille = 10 })) @{ apres = 0; interligne = 13 } }
                      else { New-ParaXml ((New-RunXml '☐ ' ($sym + @{ couleur = '999999'; taille = 12 })) + (New-RunXml $it.nom @{ couleur = '555555'; taille = 10 })) @{ apres = 0; interligne = 13 } }
            }
        }
        $cellules += New-CelluleXml $p 3212
    }
    $autres = @(([string]$b.autres -split "`r?`n") | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $pa = if ($autres.Count) { New-RunXml '☒ ' ($sym + @{ couleur = $bleu; taille = 12 }) } else { New-RunXml '☐ ' ($sym + @{ couleur = '999999'; taille = 12 }) }
    $pAutres = New-ParaXml ($pa + (New-RunXml 'Autres :' @{ b = $true; couleur = $bleu; taille = 10 })) @{ avant = 2; apres = 2 }
    if ($autres.Count) { foreach ($a in $autres) { $pAutres += New-ParaXml (New-RunXml "• $a" @{ b = $true; taille = 10 }) @{ apres = 0 } } }
    else { $pAutres += New-ParaXml (New-RunXml '………………………………………………………………………' @{ couleur = 'BBBBBB' }) @{ apres = 2 } }
    [void]$x.Append((New-TableXml @(3212, 3213, 3213) @($cellules, (New-CelluleXml $pAutres 9638 @{ span = 3; fond = 'F6F8FB' })) 'C9D3E3'))

    # Cachet et signature
    $images = @(); $sig = New-ParaXml (New-RunXml 'Cachet et signature du médecin prescripteur :' @{ i = $true; couleur = $gris; taille = 10 }) @{ apres = 4 }
    $imgs = ''
    foreach ($chemin in @($b.cachet, $b.signature)) {
        if ($chemin -and (Test-Path $chemin)) {
            $images += @{ chemin = $chemin }; $t = Get-TailleImage $chemin
            $imgs += New-ImageXml "rIdCmtImg$($images.Count)" $t[0] $t[1] $(if ($t[0] -lt 2.5 * $t[1]) { 52 } else { 36 }) (9100 + $images.Count)
            $imgs += New-RunXml '   '
        }
    }
    $sig += if ($imgs) { New-ParaXml $imgs @{ jc = 'center'; apres = 2 } } else { New-ParaXml '' @{ apres = 34 } }
    $sig += New-ParaXml (New-RunXml $b.nom_signature @{ b = $true; couleur = $bleu }) @{ jc = 'center'; apres = 0 }
    $sous = (@($b.fonction, $(if ($b.rpps) { "RPPS $($b.rpps)" })) | Where-Object { $_ }) -join ' • '
    if ($sous) { $sig += New-ParaXml (New-RunXml $sous @{ couleur = $gris; taille = 9 }) @{ jc = 'center'; apres = 0 } }
    # À gauche : les mentions du bon papier ; à droite : cachet et signature
    $mention = 'Ne seront remboursés que les actes notifiés. Tout examen complémentaire supplémentaire désiré par le spécialiste consulté devra faire l''accord écrit du médecin du travail (un second bon sera nécessaire).'
    $gauche = (New-ParaXml (New-RunXml $mention @{ i = $true; couleur = $gris; taille = 9 }) @{ jc = 'both'; avant = 6; apres = 8 }) +
        (New-ParaXml (New-RunXml 'BON À JOINDRE À LA FACTURE POUR RÈGLEMENT' @{ b = $true; i = $true; couleur = $bleu; taille = 10 }) @{ apres = 0 }) +
        (New-ParaXml (New-RunXml 'Facture à adresser au SISTRA' @{ b = $true; i = $true; couleur = $bleu; taille = 10 }) @{ apres = 0 })
    [void]$x.Append((New-ParaXml '' @{ apres = 2 }))
    [void]$x.Append((New-TableXml @(4338, 5300) @((New-CelluleXml $gauche 4338) + (New-CelluleXml $sig 5300)) ''))

    Write-DocxModele $modele $sortie $x.ToString() $images @{ 'word/footer2.xml' = @(, @('Confidentiel — Courrier médical', 'Examens complémentaires prescrits')) }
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
