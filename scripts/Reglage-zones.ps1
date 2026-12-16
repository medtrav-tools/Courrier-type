# Réglage des zones de lecture : à faire une fois (ou si le logiciel change d'affichage).
# Ouvrez un dossier salarié sur l'onglet « Détail de l'acte > Examen », puis lancez ce script.

. (Join-Path $PSScriptRoot 'commun.ps1')

try {
    $fen = Find-FenetreLogiciel
    if (-not $fen) {
        $rep = [System.Windows.Forms.MessageBox]::Show("Je ne trouve pas la fenêtre du logiciel automatiquement.`n`nCliquez sur OK, puis cliquez tout de suite dans la fenêtre du logiciel (dossier salarié ouvert, plein écran).`nLa capture se fera 4 secondes après.", 'Réglage des zones', 'OKCancel', 'Information')
        if ($rep -ne 'OK') { exit }
        Start-Sleep -Seconds 4
        $fen = Get-FenetreActive
        if (-not $fen) { Show-Message "Aucune fenêtre de logiciel détectée au premier plan. Relancez le réglage et cliquez bien dans la fenêtre du logiciel." 'Réglage des zones' 'Warning'; exit }
    }
    $cap = Get-CaptureFenetre $fen.Handle

    $etapes = $ChampsZones
    $zones = [ordered]@{}
    $zones['_fenetre'] = [ordered]@{ classe = $fen.Classe }
    $script:i = 0
    $script:debut = $null
    $script:courant = $null

    $form = New-Object System.Windows.Forms.Form
    $form.FormBorderStyle = 'None'
    $form.StartPosition = 'Manual'
    $form.Location = New-Object System.Drawing.Point $cap.Gauche, $cap.Haut
    $form.Size = New-Object System.Drawing.Size $cap.Largeur, $cap.Hauteur
    $form.TopMost = $true
    $form.KeyPreview = $true

    $pb = New-Object System.Windows.Forms.PictureBox
    $pb.Dock = 'Fill'
    $pb.Image = $cap.Image
    $pb.SizeMode = 'Normal'
    $pb.Cursor = [System.Windows.Forms.Cursors]::Cross
    $form.Controls.Add($pb)

    $panneau = New-Object System.Windows.Forms.Panel
    $panneau.Size = New-Object System.Drawing.Size 640, 120
    $panneau.BackColor = [System.Drawing.Color]::FromArgb(255, 255, 240, 180)
    $panneau.BorderStyle = 'FixedSingle'
    $panneau.Location = New-Object System.Drawing.Point ([int](($cap.Largeur - 640) / 2)), ([int]($cap.Hauteur - 170))
    $pb.Controls.Add($panneau)

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point 12, 10
    $lbl.Size = New-Object System.Drawing.Size 615, 60
    $lbl.Font = New-Object System.Drawing.Font 'Segoe UI', 11
    $panneau.Controls.Add($lbl)

    $btnPasser = New-Object System.Windows.Forms.Button
    $btnPasser.Text = 'Passer ce champ'; $btnPasser.Size = New-Object System.Drawing.Size 140, 30
    $btnPasser.Location = New-Object System.Drawing.Point 12, 78
    $panneau.Controls.Add($btnPasser)

    $btnRetour = New-Object System.Windows.Forms.Button
    $btnRetour.Text = 'Étape précédente'; $btnRetour.Size = New-Object System.Drawing.Size 140, 30
    $btnRetour.Location = New-Object System.Drawing.Point 162, 78
    $panneau.Controls.Add($btnRetour)

    $btnAnnuler = New-Object System.Windows.Forms.Button
    $btnAnnuler.Text = 'Annuler (Échap)'; $btnAnnuler.Size = New-Object System.Drawing.Size 140, 30
    $btnAnnuler.Location = New-Object System.Drawing.Point 486, 78
    $panneau.Controls.Add($btnAnnuler)

    function Update-Consigne {
        $e = $etapes[$script:i]
        $opt = if ($e.obligatoire) { '' } else { '  (facultatif)' }
        $lbl.Text = "Étape $($script:i + 1)/$($etapes.Count) : tracez un rectangle autour de la VALEUR`n« $($e.libelle) »$opt"
        $btnPasser.Enabled = -not $e.obligatoire
        $btnRetour.Enabled = $script:i -gt 0
        $pb.Invalidate()
    }

    function Complete-Etape {
        $script:i++
        if ($script:i -ge $etapes.Count) { $form.DialogResult = 'OK'; $form.Close() } else { Update-Consigne }
    }

    $pb.Add_MouseDown({ param($s, $e) if ($e.Button -eq 'Left') { $script:debut = $e.Location; $script:courant = $null } })
    $pb.Add_MouseMove({ param($s, $e)
        if ($script:debut) {
            $x = [Math]::Min($script:debut.X, $e.X); $y = [Math]::Min($script:debut.Y, $e.Y)
            $script:courant = New-Object System.Drawing.Rectangle $x, $y, ([Math]::Abs($e.X - $script:debut.X)), ([Math]::Abs($e.Y - $script:debut.Y))
            $pb.Invalidate()
        } })
    $pb.Add_MouseUp({ param($s, $e)
        if ($script:debut -and $script:courant -and $script:courant.Width -gt 5 -and $script:courant.Height -gt 5) {
            $c = $script:courant
            $zones[$etapes[$script:i].cle] = [ordered]@{ x = $c.X; y = $c.Y; w = $c.Width; h = $c.Height }
            $script:debut = $null; $script:courant = $null
            Complete-Etape
        } else { $script:debut = $null; $script:courant = $null; $pb.Invalidate() } })
    $pb.Add_Paint({ param($s, $e)
        $stylo = New-Object System.Drawing.Pen ([System.Drawing.Color]::LimeGreen), 2
        $police = New-Object System.Drawing.Font 'Segoe UI', 8
        foreach ($k in @($zones.Keys | Where-Object { $_ -ne '_fenetre' })) {
            $z = $zones[$k]
            $e.Graphics.DrawRectangle($stylo, $z.x, $z.y, $z.w, $z.h)
            $e.Graphics.DrawString($k, $police, [System.Drawing.Brushes]::Green, $z.x, ($z.y - 13))
        }
        if ($script:courant) {
            $rouge = New-Object System.Drawing.Pen ([System.Drawing.Color]::Red), 2
            $e.Graphics.DrawRectangle($rouge, $script:courant)
        } })

    $btnPasser.Add_Click({ Complete-Etape })
    $btnRetour.Add_Click({
        if ($script:i -gt 0) { $script:i--; $cle = $etapes[$script:i].cle; if ($zones.Contains($cle)) { $zones.Remove($cle) }; Update-Consigne } })
    $btnAnnuler.Add_Click({ $form.DialogResult = 'Cancel'; $form.Close() })
    $form.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Escape') { $form.DialogResult = 'Cancel'; $form.Close() } })

    Update-Consigne
    $resultat = $form.ShowDialog()

    if ($resultat -ne 'OK') { $cap.Image.Dispose(); exit }

    $dz = Split-Path $FichierZones; if (-not (Test-Path $dz)) { New-Item -ItemType Directory -Path $dz -Force | Out-Null }
    $json = $zones | ConvertTo-Json -Depth 4
    [System.IO.File]::WriteAllText($FichierZones, $json, (New-Object System.Text.UTF8Encoding $false))

    # Test de lecture immédiat (affiché à l'écran, rien n'est enregistré)
    $lignes = foreach ($e in $etapes) {
        $z = $zones[$e.cle]
        if ($z) { "$($e.libelle) :  " + (Read-Zone $cap.Image ([pscustomobject]$z) $e.cle) } else { "$($e.libelle) :  (non réglé)" }
    }
    $cap.Image.Dispose()
    Show-Message ("Zones enregistrées. Voici ce que le script lit :`n`n" + ($lignes -join "`n") +
        "`n`nSi une valeur est mal lue, relancez le réglage en traçant un rectangle un peu plus large autour de la valeur.") 'Réglage des zones'
}
catch {
    Show-Message ("Erreur pendant le réglage :`n" + $_.Exception.Message) 'Réglage des zones' 'Error'
}
