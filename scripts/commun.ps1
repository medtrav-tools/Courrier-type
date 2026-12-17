# Fonctions communes : fenêtre du logiciel, capture, OCR Windows (100 % local).
# Aucune image ni donnée n'est écrite sur le disque, sauf repli temporaire effacé aussitôt.

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Runtime.WindowsRuntime

$SourceW32 = @"
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public static class W32 {
    public delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int n);
    [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr h);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr h, uint flags);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] static extern int GetWindowTextLength(IntPtr h);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left; public int Top; public int Right; public int Bottom; }
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
    public static List<IntPtr> Fenetres() {
        List<IntPtr> r = new List<IntPtr>();
        EnumWindows(delegate(IntPtr h, IntPtr l) { if (IsWindowVisible(h)) r.Add(h); return true; }, IntPtr.Zero);
        return r;
    }
    public static string Titre(IntPtr h) { int n = GetWindowTextLength(h); StringBuilder sb = new StringBuilder(n + 1); GetWindowText(h, sb, sb.Capacity); return sb.ToString(); }
    public static string Classe(IntPtr h) { StringBuilder sb = new StringBuilder(256); GetClassName(h, sb, 256); return sb.ToString(); }
    public static IntPtr Active() { IntPtr h = GetForegroundWindow(); IntPtr a = GetAncestor(h, 3); return a == IntPtr.Zero ? h : a; }
}
"@
# Le code C# n'est compilé qu'une fois : ensuite on charge la DLL en cache (gain ~1 à 2 s par lancement)
$DllW32 = Join-Path $env:LOCALAPPDATA 'CourrierMT\W32_v3.dll'
try {
    if (-not (Test-Path $DllW32)) {
        New-Item -ItemType Directory -Path (Split-Path $DllW32) -Force | Out-Null
        Add-Type -TypeDefinition $SourceW32 -OutputAssembly $DllW32 -OutputType Library
    }
    Add-Type -Path $DllW32
} catch {
    if (-not ('W32' -as [type])) { Add-Type -TypeDefinition $SourceW32 }
}
[void][W32]::SetProcessDPIAware()

$Racine       = Split-Path -Parent $PSScriptRoot
# Tout ce qui est propre à l'utilisateur (réglages, signature, modèles personnalisés, zones) vit dans « local » : jamais versionné
$DossierLocal   = Join-Path $Racine 'local'
$DossierDonnees = Join-Path $Racine 'donnees'
$DossierMotifs  = Join-Path $Racine 'motifs'
$DossierMedecins = if (Test-Path (Join-Path $DossierLocal 'medecins')) { Join-Path $DossierLocal 'medecins' } else { Join-Path $Racine 'medecins' }
$FichierZones   = Join-Path $DossierLocal 'zones.json'
$FichierExpositions = if (Test-Path (Join-Path $DossierLocal 'expositions.csv')) { Join-Path $DossierLocal 'expositions.csv' } else { Join-Path $DossierDonnees 'expositions.csv' }

# Modèle Word : la version de « local\modeles » si elle existe, sinon le modèle générique
function Get-Modele([string]$nom) {
    $l = Join-Path $DossierLocal "modeles\$nom"
    if (Test-Path $l) { return $l }
    return Join-Path $Racine "modeles\$nom"
}
$Modele = Get-Modele 'Courrier.dotx'
$TitreFenetre = 'Médecine du travail'

# Champs à régler : nom interne, libellé affiché, obligatoire ?
$ChampsZones = @(
    @{ cle = 'date_heure';    libelle = 'Date et heure de l''acte (ex. « 16/12/2026 08:40 »)'; obligatoire = $false },
    @{ cle = 'type_rdv';      libelle = 'Type de RDV (ex. « Visite annuelle »)';            obligatoire = $true  },
    @{ cle = 'nom_prenom';    libelle = 'Nom / Prénom';                                     obligatoire = $true  },
    @{ cle = 'nom_naissance'; libelle = 'Nom de naissance';                                 obligatoire = $false },
    @{ cle = 'sexe';          libelle = 'Sexe';                                             obligatoire = $true  },
    @{ cle = 'age';           libelle = 'Âge';                                              obligatoire = $true  },
    @{ cle = 'date_naissance'; libelle = 'Date de naissance (pour le bon d''examens)';       obligatoire = $false },
    @{ cle = 'categorie';     libelle = 'Catégorie de salarié (SMO / SMR)';                 obligatoire = $false },
    @{ cle = 'employeur';     libelle = 'Employeur principal : le NOM (pas le code)';       obligatoire = $true  },
    @{ cle = 'poste';         libelle = 'Poste (1re ligne du tableau, colonne « Poste »)';  obligatoire = $true  },
    @{ cle = 'ta_max';        libelle = 'TA maxi (onglet Examen)';                          obligatoire = $false },
    @{ cle = 'ta_min';        libelle = 'TA mini (onglet Examen)';                          obligatoire = $false },
    @{ cle = 'imc';           libelle = 'IMC (onglet Examen)';                              obligatoire = $false }
)

function ConvertTo-SansAccent([string]$t) {
    $n = $t.Normalize([Text.NormalizationForm]::FormD)
    return (-join ($n.ToCharArray() | Where-Object { [Globalization.CharUnicodeInfo]::GetUnicodeCategory($_) -ne 'NonSpacingMark' })).ToLower()
}

$ClassesExclues = @('Shell_TrayWnd', 'Progman', 'WorkerW', 'ConsoleWindowClass', 'CASCADIA_HOSTING_WINDOW_CLASS', 'Windows.UI.Core.CoreWindow')

function New-InfoFenetre([IntPtr]$h) {
    return [pscustomobject]@{ Handle = $h; Titre = [W32]::Titre($h); Classe = [W32]::Classe($h) }
}

# Cherche la fenêtre du logiciel : par son titre (sans tenir compte des accents), sinon par la classe mémorisée au réglage.
function Find-FenetreLogiciel([string]$classe = '') {
    $cible = ConvertTo-SansAccent $TitreFenetre
    $fenetres = [W32]::Fenetres()
    foreach ($h in $fenetres) {
        if ((ConvertTo-SansAccent ([W32]::Titre($h))).Contains($cible)) { return New-InfoFenetre $h }
    }
    if ($classe) {
        foreach ($h in $fenetres) {
            if ([W32]::Classe($h) -eq $classe -and [W32]::Titre($h)) { return New-InfoFenetre $h }
        }
    }
    return $null
}

# Fenêtre au premier plan (celle dans laquelle on a tapé Ctrl+Alt+M)
function Get-FenetreActive {
    $h = [W32]::Active()
    if ($h -eq [IntPtr]::Zero) { return $null }
    $i = New-InfoFenetre $h
    if ($ClassesExclues -contains $i.Classe -or -not $i.Titre) { return $null }
    return $i
}

# Le logiciel ouvre ses fiches dans des fenêtres séparées (« Acte médical »).
# On capture donc tout l'écran où se trouve le logiciel, après avoir mis la fiche au premier plan.
function Find-FenetreActe {
    foreach ($h in [W32]::Fenetres()) {
        if ((ConvertTo-SansAccent ([W32]::Titre($h))).Contains('acte medical')) { return $h }
    }
    return [IntPtr]::Zero
}

function Get-CaptureFenetre([IntPtr]$h) {
    $acte = Find-FenetreActe
    $cible = if ($acte -ne [IntPtr]::Zero) { $acte } else { $h }
    if ([W32]::IsIconic($cible)) { [void][W32]::ShowWindow($cible, 9) }
    [void][W32]::SetForegroundWindow($cible)
    Start-Sleep -Milliseconds 200
    $ecran = [System.Windows.Forms.Screen]::FromHandle($cible).Bounds
    $bmp = New-Object System.Drawing.Bitmap $ecran.Width, $ecran.Height
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.CopyFromScreen($ecran.Left, $ecran.Top, 0, 0, $bmp.Size)
    $g.Dispose()
    return [pscustomobject]@{ Image = $bmp; Gauche = $ecran.Left; Haut = $ecran.Top; Largeur = $ecran.Width; Hauteur = $ecran.Height }
}

# ---------- OCR Windows ----------
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
$null = [Windows.Foundation.IAsyncOperation`1, Windows.Foundation, ContentType = WindowsRuntime]
$null = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Foundation, ContentType = WindowsRuntime]
$null = [Windows.Storage.Streams.RandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
$null = [Windows.Globalization.Language, Windows.Globalization, ContentType = WindowsRuntime]

$script:AsTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and
    $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]

function Wait-WinRT($op, [Type]$type) {
    $t = $script:AsTaskGeneric.MakeGenericMethod($type).Invoke($null, @($op))
    $t.Wait(-1) | Out-Null
    return $t.Result
}

$script:Ocr = $null
function Get-MoteurOcr {
    if ($script:Ocr) { return $script:Ocr }
    $lang = New-Object Windows.Globalization.Language 'fr-FR'
    $e = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
    if (-not $e) { $e = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages() }
    if (-not $e) { throw "Reconnaissance de texte Windows indisponible : installez le pack de langue français (Paramètres > Heure et langue)." }
    $script:Ocr = $e
    return $e
}

function Get-SoftwareBitmap([System.Drawing.Bitmap]$bmp) {
    $ms = New-Object System.IO.MemoryStream
    $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    $ms.Position = 0
    $tmp = $null
    try {
        try {
            $flux = [System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($ms)
        } catch {
            # Repli : fichier temporaire, supprimé juste après
            $tmp = Join-Path $env:TEMP ("cmt_" + [guid]::NewGuid().ToString('N') + '.png')
            [System.IO.File]::WriteAllBytes($tmp, $ms.ToArray())
            $f = Wait-WinRT ([Windows.Storage.StorageFile]::GetFileFromPathAsync($tmp)) ([Windows.Storage.StorageFile])
            $flux = Wait-WinRT ($f.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
        }
        $dec = Wait-WinRT ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($flux)) ([Windows.Graphics.Imaging.BitmapDecoder])
        return (Wait-WinRT ($dec.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap]))
    } finally {
        $ms.Dispose()
        if ($tmp -and (Test-Path $tmp)) { Remove-Item $tmp -Force -ErrorAction SilentlyContinue }
    }
}

function ConvertFrom-OcrResult($res) {
    $lignes = @($res.Lines | ForEach-Object { $_.Text })
    return (($lignes -join ' ') -replace '\s+', ' ').Trim()
}

function Invoke-OcrBitmap([System.Drawing.Bitmap]$bmp) {
    $sb = Get-SoftwareBitmap $bmp
    $res = Wait-WinRT ((Get-MoteurOcr).RecognizeAsync($sb)) ([Windows.Media.Ocr.OcrResult])
    return ConvertFrom-OcrResult $res
}

function Get-Rectangle([System.Drawing.Bitmap]$bmp, $z) {
    $cadre = New-Object System.Drawing.Rectangle 0, 0, $bmp.Width, $bmp.Height
    return [System.Drawing.Rectangle]::Intersect((New-Object System.Drawing.Rectangle ([int]$z.x), ([int]$z.y), ([int]$z.w), ([int]$z.h)), $cadre)
}

# Lit tous les champs demandés en même temps (1er essai en parallèle), puis réessaie seulement ceux qui ont échoué
function Read-ZonesParallele([System.Drawing.Bitmap]$bmp, $zones, [string[]]$cles) {
    $lu = @{}
    foreach ($c in $ChampsZones) { $lu[$c.cle] = '' }
    $taches = @{}
    $lang = New-Object Windows.Globalization.Language 'fr-FR'
    $typeRes = [Windows.Media.Ocr.OcrResult]
    foreach ($cle in $cles) {
        $z = $zones.$cle
        if (-not $z) { continue }
        $r = Get-Rectangle $bmp $z
        if ($r.Width -lt 4 -or $r.Height -lt 4) { continue }
        try {
            $morceau = $bmp.Clone($r, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
            $img = New-ImageOcr $morceau 3 $false
            $sb = Get-SoftwareBitmap $img
            $img.Dispose(); $morceau.Dispose()
            $moteur = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
            if (-not $moteur) { $moteur = Get-MoteurOcr }
            $taches[$cle] = $script:AsTaskGeneric.MakeGenericMethod($typeRes).Invoke($null, @($moteur.RecognizeAsync($sb)))
        } catch { }
    }
    if ($taches.Count) {
        try { [void][System.Threading.Tasks.Task]::WaitAll([System.Threading.Tasks.Task[]]@($taches.Values), 15000) } catch { }
    }
    foreach ($cle in $cles) {
        $t = ''
        if ($taches.ContainsKey($cle)) {
            try { if ($taches[$cle].Status -eq 'RanToCompletion') { $t = ConvertFrom-OcrResult $taches[$cle].Result } } catch { }
        }
        $attendu = if ($MotifsAttendus.ContainsKey($cle)) { $MotifsAttendus[$cle] } else { '' }
        if ((-not $t) -or ($attendu -and $t -notmatch $attendu)) {
            if ($zones.$cle) { $t2 = Read-Zone $bmp $zones.$cle $cle; if ($t2) { $t = $t2 } }
        }
        $lu[$cle] = $t
    }
    return $lu
}

# Prépare un morceau d'image pour l'OCR : agrandi, marge blanche, éventuellement en noir et blanc
function New-ImageOcr([System.Drawing.Bitmap]$morceau, [int]$k, [bool]$noirBlanc) {
    $marge = 30
    $l = $morceau.Width * $k; $h = $morceau.Height * $k
    $grand = New-Object System.Drawing.Bitmap ($l + 2 * $marge), ($h + 2 * $marge)
    $g = [System.Drawing.Graphics]::FromImage($grand)
    $g.Clear([System.Drawing.Color]::White)
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $dest = New-Object System.Drawing.Rectangle $marge, $marge, $l, $h
    if ($noirBlanc) {
        # niveaux de gris puis seuil : supprime le fond bleuté des champs
        $cm = New-Object System.Drawing.Imaging.ColorMatrix
        $cm.Matrix00 = 0.3; $cm.Matrix01 = 0.3; $cm.Matrix02 = 0.3
        $cm.Matrix10 = 0.59; $cm.Matrix11 = 0.59; $cm.Matrix12 = 0.59
        $cm.Matrix20 = 0.11; $cm.Matrix21 = 0.11; $cm.Matrix22 = 0.11
        $cm.Matrix33 = 1; $cm.Matrix44 = 1
        $ia = New-Object System.Drawing.Imaging.ImageAttributes
        $ia.SetColorMatrix($cm)
        $ia.SetThreshold(0.55)
        $g.DrawImage($morceau, $dest, 0, 0, $morceau.Width, $morceau.Height, [System.Drawing.GraphicsUnit]::Pixel, $ia)
        $ia.Dispose()
    } else {
        $g.DrawImage($morceau, $dest, 0, 0, $morceau.Width, $morceau.Height, [System.Drawing.GraphicsUnit]::Pixel)
    }
    $g.Dispose()
    return $grand
}

# Ce qu'on s'attend à trouver dans certains champs : tant que ce n'est pas lu, on continue d'essayer
$MotifsAttendus = @{
    date_heure = '[0-9Oo]{1,2}\s*[:h.;,]\s*[0-9Oo]{2}(?![0-9/])'
}

function Read-Zone([System.Drawing.Bitmap]$bmp, $z, [string]$cle = '') {
    if (-not $z) { return '' }
    $cadre = New-Object System.Drawing.Rectangle 0, 0, $bmp.Width, $bmp.Height
    $r = [System.Drawing.Rectangle]::Intersect((New-Object System.Drawing.Rectangle ([int]$z.x), ([int]$z.y), ([int]$z.w), ([int]$z.h)), $cadre)
    if ($r.Width -lt 4 -or $r.Height -lt 4) { return '' }
    $attendu = if ($cle -and $MotifsAttendus.ContainsKey($cle)) { $MotifsAttendus[$cle] } else { '' }
    $essais = @(@(3, $false), @(3, $true), @(2, $false), @(4, $true), @(5, $false))
    $meilleur = ''
    $morceau = $bmp.Clone($r, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    try {
        foreach ($essai in $essais) {
            $img = New-ImageOcr $morceau $essai[0] $essai[1]
            try { $t = Invoke-OcrBitmap $img } finally { $img.Dispose() }
            if (-not $t) { continue }
            $t = $t.Trim()
            if (-not $attendu) { return $t }
            if ($t -match $attendu) { return $t }
            if ($t.Length -gt $meilleur.Length) { $meilleur = $t }
        }
    } finally { $morceau.Dispose() }

    # Dernier recours : lire seulement la partie droite du champ (ex. l'heure, après la date)
    if ($attendu) {
        foreach ($part in @(0.45, 0.55, 0.35)) {
            $x0 = $r.X + [int]($r.Width * $part)
            $droite = New-Object System.Drawing.Rectangle $x0, $r.Y, ($r.Right - $x0), $r.Height
            $m2 = $bmp.Clone($droite, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
            try {
                foreach ($essai in $essais) {
                    $img = New-ImageOcr $m2 $essai[0] $essai[1]
                    try { $t = Invoke-OcrBitmap $img } finally { $img.Dispose() }
                    if ($t -and $t.Trim() -match $attendu) { return ($meilleur + ' ' + $t.Trim()).Trim() }
                }
            } finally { $m2.Dispose() }
        }
    }
    return $meilleur
}

# Affiche ce que l'OCR a lu, champ par champ (à l'écran uniquement, rien n'est enregistré)
function Show-LectureBrute($lu) {
    $lignes = foreach ($c in $ChampsZones) {
        $v = $lu[$c.cle]
        if (-not $v) { $v = '(vide ou non utilisé ici)' }
        "$($c.cle) :  $v"
    }
    [void][System.Windows.Forms.MessageBox]::Show(($lignes -join "`n"), 'Lecture brute de l''écran', 'OK', 'Information')
}

function Read-Zones {
    if (-not (Test-Path $FichierZones)) {
        $ancien = Join-Path $DossierDonnees 'zones.json'
        if (Test-Path $ancien) { return Get-Content $ancien -Raw -Encoding UTF8 | ConvertFrom-Json }
        return $null
    }
    return Get-Content $FichierZones -Raw -Encoding UTF8 | ConvertFrom-Json
}

function Show-Message([string]$texte, [string]$titre = 'Courrier MT', [string]$icone = 'Information') {
    [void][System.Windows.Forms.MessageBox]::Show($texte, $titre, 'OK', $icone)
}

# ---------- Style d'écriture du médecin (blocs communs à tous les courriers) ----------
$FichierStyle = Join-Path $DossierDonnees 'style.json'

function Read-Json([string]$chemin) { return Get-Content $chemin -Raw -Encoding UTF8 | ConvertFrom-Json }
function Save-Json([string]$chemin, $objet) {
    $d = Split-Path $chemin
    if (-not (Test-Path $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
    [IO.File]::WriteAllText($chemin, ($objet | ConvertTo-Json -Depth 8), (New-Object Text.UTF8Encoding $false))
}
function Test-Propriete($o, [string]$nom) { return ($null -ne $o) -and ($o.PSObject.Properties.Name -contains $nom) }

# Texte brut du bloc choisi par le médecin (proposition n° i, ou sa phrase « à ma façon »)
function Get-TexteBloc($blocs, $style, [string]$cle) {
    $b = @($blocs | Where-Object { $_.cle -eq $cle })[0]
    if (-not $b) { return '' }
    $choix = $null
    if ((Test-Propriete $style 'choix') -and (Test-Propriete $style.choix $cle)) { $choix = $style.choix.$cle }
    if ("$choix" -eq 'perso' -and (Test-Propriete $style 'perso') -and (Test-Propriete $style.perso $cle)) { return [string]$style.perso.$cle }
    $i = 0
    if ("$choix" -match '^\d+$') { $i = [int]"$choix" }
    if ($i -ge @($b.options).Count) { $i = 0 }
    return [string]@($b.options)[$i]
}

function ConvertTo-Majuscule([string]$s) { if ($s) { return $s.Substring(0, 1).ToUpper() + $s.Substring(1) } return $s }

# Remplit un bloc : champs {nom}, {age}…, tutoiement {te}/{ton}/{toi}, accords {il}/{le}/{e},
# et dans les phrases libres : il/elle, le/la, te/vous, ton/votre, (e). Même logique que la page de réglage.
# $accords = $false pour l'appel et la formule finale : « Cher(e) confrère » parle du confrère, pas du salarié.
function Format-Style([string]$texte, [hashtable]$champs, [bool]$tu, [bool]$fem, [bool]$accords = $true) {
    if (-not $texte) { return '' }
    $script:FsV = @{
        te = $(if ($tu) { 'te' } else { 'vous' }); ton = $(if ($tu) { 'ton' } else { 'votre' }); toi = $(if ($tu) { 'toi' } else { 'vous' })
        il = $(if ($fem) { 'elle' } else { 'il' }); le = $(if ($fem) { 'la' } else { 'le' }); e = $(if ($fem) { 'e' } else { '' })
    }
    foreach ($k in $champs.Keys) { $script:FsV[$k.ToLower()] = [string]$champs[$k] }
    $r = [regex]::Replace($texte, '\{(\w+)\}', {
        param($m)
        $k = $m.Groups[1].Value
        if (-not $script:FsV.ContainsKey($k.ToLower())) { return $m.Value }
        $s = [string]$script:FsV[$k.ToLower()]
        if ($k[0] -cmatch '[A-Z]') { $s = ConvertTo-Majuscule $s }
        return $s
    })
    foreach ($paire in @(@('il/elle', 'il'), @('le/la', 'le'), @('te/vous', 'te'), @('ton/votre', 'ton'))) {
        $script:FsCle = $paire[1]
        $r = [regex]::Replace($r, '(?<!\p{L})' + [regex]::Escape($paire[0]) + '(?!\p{L})', {
            param($m)
            $s = $script:FsV[$script:FsCle]
            if ($m.Value[0] -cmatch '[A-Z]') { $s = ConvertTo-Majuscule $s }
            return $s
        }, 'IgnoreCase')
    }
    if ($accords) { $r = $r.Replace('(e)', $script:FsV['e']) }
    $r = [regex]::Replace($r, '(?<!\p{L})(te|le|la) (?=[aeiouyéèêàh])', { param($m) $m.Groups[1].Value.Substring(0, 1) + "'" }, 'IgnoreCase')
    return ($r -replace '\s{2,}', ' ').Trim()
}

# ---------- Courriers types : communs (motifs\) et personnels (local\motifs\) ----------
# Un courrier personnel du même nom qu'un courrier commun le remplace sur ce poste ; le commun reste intact.
$DossierMotifsPerso = Join-Path $DossierLocal 'motifs'
function Get-Motifs {
    $l = [ordered]@{}
    foreach ($f in @(Get-ChildItem $DossierMotifs -Filter *.txt -ErrorAction SilentlyContinue | Sort-Object Name)) {
        $l[$f.BaseName] = [pscustomobject]@{ BaseName = $f.BaseName; FullName = $f.FullName; Source = 'commun' }
    }
    foreach ($f in @(Get-ChildItem $DossierMotifsPerso -Filter *.txt -ErrorAction SilentlyContinue | Sort-Object Name)) {
        $src = if ($l.Contains($f.BaseName)) { 'modifie' } else { 'perso' }
        $l[$f.BaseName] = [pscustomobject]@{ BaseName = $f.BaseName; FullName = $f.FullName; Source = $src }
    }
    return @($l.Values | Sort-Object BaseName)
}

# Accords écrits en clair dans un courrier : il/elle, le/la, te/vous, ton/votre, (e)
function Format-Accords([string]$texte, [bool]$tu, [bool]$fem) {
    $v = @{ 'il/elle' = $(if ($fem) { 'elle' } else { 'il' }); 'le/la' = $(if ($fem) { 'la' } else { 'le' })
            'te/vous' = $(if ($tu) { 'te' } else { 'vous' }); 'ton/votre' = $(if ($tu) { 'ton' } else { 'votre' }) }
    foreach ($k in $v.Keys) {
        $script:FaVal = $v[$k]
        $texte = [regex]::Replace($texte, '(?<!\p{L})' + [regex]::Escape($k) + '(?!\p{L})', {
            param($m) if ($m.Value[0] -cmatch '[A-Z]') { ConvertTo-Majuscule $script:FaVal } else { $script:FaVal } }, 'IgnoreCase')
    }
    return $texte.Replace('(e)', $(if ($fem) { 'e' } else { '' }))
}

# ---------- Recueil : ce que le médecin cherche pour un motif (cases et champs de Ctrl+Alt+M) ----------
# Dans un courrier type, tout ce qui suit la ligne « --- Recueil --- » décrit la fenêtre de saisie :
#   # Titre du groupe
#   [ ] Ronflements                                   case : cochée = présent ; non cochée = absent (« pas de … ») si demandé
#   [ ] Signe de Tinel = Tinel positif | Tinel négatif   case avec ses phrases « présent | absent »
#   Score d'Epworth : ___ /24                         champ à remplir (« score d'Epworth à 14/24 »)
#   Côté : ( ) droit | gauche | bilatéral             liste de choix (« côté droit »)
# « = phrase avec {} » après un champ ou une liste donne sa phrase ({} = la valeur saisie).
# Dans le texte, {RECUEIL} reçoit les phrases (sans étiquette, elles s'ajoutent à la fin du 1er paragraphe).
function Split-Motif([string]$texte) {
    $t = $texte -replace "`r", ''
    $m = [regex]::Match($t, '(?im)^[ \t]*-{3,}[ \t]*recueil\b.*$')
    if (-not $m.Success) { return @{ corps = $t; recueil = '' } }
    return @{ corps = $t.Substring(0, $m.Index); recueil = $t.Substring($m.Index + $m.Length) }
}
function Read-Recueil([string]$rec) {
    $groupes = New-Object System.Collections.ArrayList
    $g = $null
    foreach ($ligne in ($rec -split "`n")) {
        $l = $ligne.Trim()
        if (-not $l -or $l.StartsWith('//')) { continue }
        if ($l -match '^#+\s*(.*)$') {
            $g = [pscustomobject]@{ titre = $Matches[1].Trim(); items = (New-Object System.Collections.ArrayList) }
            [void]$groupes.Add($g); continue
        }
        if (-not $g) { $g = [pscustomobject]@{ titre = ''; items = (New-Object System.Collections.ArrayList) }; [void]$groupes.Add($g) }
        $modele = ''
        if ($l -match '^(.+?)\s+=\s+(.+)$') { $l = $Matches[1].Trim(); $modele = $Matches[2].Trim() }
        if ($l -match '^(.+?)\s*:\s*\(\s*\)\s*(.+)$') {
            $opts = @($Matches[2] -split '\|' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
            [void]$g.items.Add([pscustomobject]@{ type = 'choix'; libelle = $Matches[1].Trim(); options = $opts; modele = $modele })
        } elseif ($l -match '^(.+?)\s*:?\s*_{3,}\s*(.*)$') {
            [void]$g.items.Add([pscustomobject]@{ type = 'champ'; libelle = $Matches[1].Trim(); unite = $Matches[2].Trim(); modele = $modele })
        } else {
            $lib = ($l -replace '^\[\s*[xX ]?\s*\]\s*', '').Trim()
            $oui = ''; $non = ''
            if ($modele) { $p = $modele -split '\|', 2; $oui = $p[0].Trim(); if ($p.Count -gt 1) { $non = $p[1].Trim() } }
            if ($lib) { [void]$g.items.Add([pscustomobject]@{ type = 'case'; libelle = $lib; oui = $oui; non = $non }) }
        }
    }
    return @($groupes | Where-Object { $_.items.Count -gt 0 })
}
# Première lettre en minuscule, sauf sigle (TSH, EMG…)
function ConvertTo-Minuscule([string]$s) {
    if ($s.Length -gt 1 -and $s.Substring(0, 2) -cmatch '^[A-ZÀ-Ý][a-zà-ÿ'' ]') { return $s.Substring(0, 1).ToLower() + $s.Substring(1) }
    if ($s.Length -eq 1) { return $s.ToLower() }
    return $s
}
function Get-De([string]$s) { if ($s -match '^(?i)[aeiouyéèêëàâîïôûh]') { return "d'$s" } return "de $s" }
# $reponses : pour chaque item (dans l'ordre), 'oui' / 'non' / '' pour une case, la valeur saisie pour un champ ou une liste
function Format-Groupe($g, [object[]]$reponses) {
    $pos = @(); $nonsPerso = @(); $neg = @()
    for ($i = 0; $i -lt $g.items.Count; $i++) {
        $it = $g.items[$i]; $v = ([string]$reponses[$i]).Trim()
        if (-not $v) { continue }
        switch ($it.type) {
            'case' {
                if ($v -eq 'oui') { $pos += $(if ($it.oui) { $it.oui } else { ConvertTo-Minuscule $it.libelle }) }
                elseif ($v -eq 'non') { if ($it.non) { $nonsPerso += $it.non } else { $neg += (ConvertTo-Minuscule $it.libelle) } }
            }
            'champ' {
                if ($it.modele) { $pos += $it.modele.Replace('{}', $v) }
                else {
                    $u = $it.unite; if ($u -and -not $u.StartsWith('/')) { $u = " $u" }
                    $pos += "$(ConvertTo-Minuscule $it.libelle) à $v$u"
                }
            }
            'choix' { $pos += $(if ($it.modele) { $it.modele.Replace('{}', $v) } else { "$(ConvertTo-Minuscule $it.libelle) $v" }) }
        }
    }
    if (-not $pos.Count -and -not $nonsPerso.Count -and -not $neg.Count) { return '' }
    # Avec un élément présent : « a, b et c, sans d ni e » ; sinon : « pas de d, d'e ni de f »
    $texte = ''
    if ($pos.Count) {
        $texte = Join-Liste ($pos + $nonsPerso)
        if ($neg.Count) {
            $sans = if ($neg.Count -eq 1) { $neg[0] } else { (($neg[0..($neg.Count - 2)]) -join ', ') + ' ni ' + $neg[-1] }
            $texte += ", sans $sans"
        }
    } else {
        $parts = @($nonsPerso)
        if ($neg.Count) {
            $de = @($neg | ForEach-Object { Get-De $_ })
            $parts += 'pas ' + $(if ($de.Count -eq 1) { $de[0] } else { (($de[0..($de.Count - 2)]) -join ', ') + ' ni ' + $de[-1] })
        }
        $texte = $parts -join ', '
    }
    if ($g.titre) { return "$($g.titre) : $texte." }
    return "$(ConvertTo-Majuscule $texte)."
}

# ---------- Bon d'examens complémentaires (Ctrl+Alt+O, et rubrique « Bon d'examens » de Ctrl+Alt+M) ----------
$FichierExamens = if (Test-Path (Join-Path $DossierLocal 'examens.txt')) { Join-Path $DossierLocal 'examens.txt' } else { Join-Path $DossierDonnees 'examens.txt' }
$FichierBon = Join-Path $DossierLocal 'bon_examens.json'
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
# Numéro proposé : le dernier saisi + 1 (vide s'il n'y en a jamais eu)
function Get-NumeroBon {
    if (Test-Path $FichierBon) { try { $d = Read-Json $FichierBon; if ("$($d.dernier)" -match '^\d+$') { return [string]([int64]$d.dernier + 1) } } catch { } }
    return ''
}
