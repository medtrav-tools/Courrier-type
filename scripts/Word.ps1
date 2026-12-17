# Fabrique le courrier .docx directement, sans piloter Word :
# du modèle (papier à en-tête) on garde l'en-tête, le pied de page, les marges et la police ;
# le corps du courrier est écrit ici. N'importe quel .dotx ou .docx peut donc servir de papier à en-tête.

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function ConvertTo-TexteXml([string]$s) { return [Security.SecurityElement]::Escape([string]$s) }

# Un morceau de texte : $f peut contenir b (gras), i (italique), couleur (ex. '1B3A6B'), taille (en points)
function New-RunXml([string]$texte, [hashtable]$f = @{}) {
    $p = ''
    if ($f.b) { $p += '<w:b/><w:bCs/>' }
    if ($f.i) { $p += '<w:i/><w:iCs/>' }
    if ($f.couleur) { $p += "<w:color w:val=`"$($f.couleur)`"/>" }
    if ($f.taille) { $t = [int]($f.taille * 2); $p += "<w:sz w:val=`"$t`"/><w:szCs w:val=`"$t`"/>" }
    if ($p) { $p = "<w:rPr>$p</w:rPr>" }
    return "<w:r>$p<w:t xml:space=`"preserve`">$(ConvertTo-TexteXml $texte)</w:t></w:r>"
}

# Un paragraphe : $p peut contenir jc ('left','right','both'), avant / apres (en points)
function New-ParaXml([string]$runs, [hashtable]$p = @{}) {
    $pp = ''
    $sp = ''
    if ($null -ne $p.avant) { $sp += " w:before=`"$([int]($p.avant * 20))`"" }
    if ($null -ne $p.apres) { $sp += " w:after=`"$([int]($p.apres * 20))`"" }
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

function New-ImageXml([string]$relId, [int]$largeurPx, [int]$hauteurPx, [double]$hauteurPt) {
    $cy = [int64]($hauteurPt * 12700)
    $cx = [int64]($cy * $largeurPx / [Math]::Max(1, $hauteurPx))
    return '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
        "<wp:extent cx=`"$cx`" cy=`"$cy`"/><wp:docPr id=`"9001`" name=`"Signature`"/>" +
        '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
        '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="0" name="signature"/><pic:cNvPicPr/></pic:nvPicPr>' +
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
    $relId = 'rIdCmtSignature'
    $media = ''
    $avecImage = $c.signature -and (Test-Path $c.signature)
    $extImage = if ($avecImage -and $c.signature -match '\.jpe?g$') { 'jpeg' } else { 'png' }
    if ($avecImage) {
        $taille = Get-TailleImage $c.signature
        [void]$corps.Append((New-ParaXml (New-ImageXml $relId $taille[0] $taille[1] $(if ($taille[0] -lt 2.5 * $taille[1]) { 80 } else { 48 })) @{ jc = 'right'; apres = 0 }))
    } else {
        [void]$corps.Append((New-ParaXml '' @{ apres = 24 }))
    }
    [void]$corps.Append((New-ParaXml (New-RunXml $c.nom_signature @{ b = $true; couleur = $bleu }) @{ jc = 'right'; apres = 1 }))
    if ($c.fonction) { [void]$corps.Append((New-ParaXml (New-RunXml $c.fonction @{ couleur = $gris; taille = 10 }) @{ jc = 'right'; apres = 0 })) }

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
        $remplacements['word/document.xml'] = $debut + $corps.ToString() + $sect + '</w:body></w:document>'

        # Le modèle (.dotx) devient un document (.docx)
        $ct = Read-EntreeZip $src.GetEntry('[Content_Types].xml')
        $ct = $ct.Replace('application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml')
        $ct = $ct.Replace('application/vnd.ms-word.template.macroEnabledTemplate.main+xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml')
        if ($avecImage -and $ct -notmatch "Extension=`"$extImage`"") {
            $ct = $ct -replace '(<Types[^>]*>)', "`$1<Default Extension=`"$extImage`" ContentType=`"image/$extImage`"/>"
        }
        $remplacements['[Content_Types].xml'] = $ct

        if ($avecImage) {
            $rels = Read-EntreeZip $src.GetEntry('word/_rels/document.xml.rels')
            $media = "media/cmt_signature.$extImage"
            $rels = $rels.Replace('</Relationships>', "<Relationship Id=`"$relId`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image`" Target=`"$media`"/></Relationships>")
            $remplacements['word/_rels/document.xml.rels'] = $rels
        }

        foreach ($e in $src.Entries) {
            if ($e.FullName -eq "word/$media") { continue }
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
        if ($avecImage) {
            $n = $dst.CreateEntry("word/$media")
            $out = $n.Open()
            try { $o = [IO.File]::ReadAllBytes($c.signature); $out.Write($o, 0, $o.Length) } finally { $out.Dispose() }
        }
    } finally {
        $src.Dispose(); $dst.Dispose()
    }
}
