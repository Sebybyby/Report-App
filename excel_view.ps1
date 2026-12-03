# =============================================================================================
# Vue 3D des positions EMVCo generee PAR EXCEL a partir du classeur
# "EMVCO view antenna extrem positions.xlsm" (appele par excel_view.py).
#
# Entree : fichier JSON (parametre -Jobs) :
#   { "template": "...xlsm",
#     "jobs": [ { "png": "C:\\...\\pos_0.png", "verdicts": { "000": "PASS", "410": "FAIL", ... } }, ... ] }
# Pour chaque job : les points du graphique sont colores selon le verdict de leur position
# (vert = PASS, rouge = FAIL, orange = INC/autre, blanc = non teste), puis le graphique (avec la
# legende, "READER" et "Distance..." copies dedans) est exporte en image PNG.
#
# Le classeur est ouvert en LECTURE SEULE, macros DESACTIVEES, et n'est jamais enregistre.
# =============================================================================================
# Parametre -Jobs : chemin du fichier JSON produit par excel_view.py (obligatoire).
param([Parameter(Mandatory = $true)][string]$Jobs)

# 'Stop' : toute erreur non geree arrete le script (et declenche le bloc finally ci-dessous).
$ErrorActionPreference = 'Stop'
# -Encoding UTF8 obligatoire : le JSON contient des chemins avec accents eventuels. ConvertFrom-Json
# transforme le texte en objet ; $cfg.jobs est donc un tableau d'objets avec .png et .verdicts.
$cfg = Get-Content -Raw -Encoding UTF8 $Jobs | ConvertFrom-Json

# Couleurs Excel = entier BGR (R + 256*G + 65536*B)
# Piege : Excel attend l'ordre BGR (bleu en poids fort), pas RGB. Ex. rouge pur = BGR 255 0 0 -> 255.
function BGR($r, $g, $b) { return [int]($r + 256 * $g + 65536 * $b) }
# Chaque entree = @(couleur de fond du marqueur, couleur du contour). Cles = verdict lu dans le JSON.
$COLORS = @{
    'PASS' = @((BGR 0 176 80), (BGR 0 120 50))       # vert (fond, bord)
    'FAIL' = @((BGR 255 0 0), (BGR 150 0 0))         # rouge
    'OTHER' = @((BGR 255 170 0), (BGR 160 100 0))    # orange : INC / ENV / NA
    'NONE' = @((BGR 255 255 255), (BGR 60 60 60))    # blanc : position non testee
}
# Nom de la feuille du classeur modele contenant le graphique 3D. Nom en dur : si le modele change, adapter ici.
$SHEET = 'CA121_Min_Power_Level'
# Lignes Excel des points du graphique (inclusives). Plage en dur : 62 points attendus.
$FIRST_ROW, $LAST_ROW = 28, 89       # lignes des points (col. B = position "z r phi", C/D/E = x/y/z)

# Excel via COM (automation). Attention : chaque New-Object -ComObject laisse un processus EXCEL.EXE
# qui doit etre libere dans le finally, sinon il reste en memoire.
$xl = New-Object -ComObject Excel.Application
try {
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.AutomationSecurity = 3                        # 3 = macros desactivees a l'ouverture (msoAutomationSecurityForceDisable)
    # Workbooks.Open(FileName, UpdateLinks, ReadOnly) : 0 = ne pas mettre a jour les liens externes,
    # $true = ouverture en lecture seule (le modele n'est jamais enregistre).
    $wb = $xl.Workbooks.Open($cfg.template, 0, $true)  # 0 = pas de mise a jour des liens, $true = lecture seule
    # Worksheets.Item / ChartObjects(1) : premier graphique de la feuille (indexation COM a partir de 1).
    $ws = $wb.Worksheets.Item($SHEET)
    $co = $ws.ChartObjects(1)
    $ch = $co.Chart

    # Serie des positions = serie "data" (x = K28:K89, y = L28:L89) qui porte des marqueurs et des
    # etiquettes (les autres series "data" ne servent qu'a tracer les traits verts).
    # Recherche par la formule de la serie ('$K$28') : fragile si le modele est modifie.
    $ser = $null
    foreach ($s in $ch.SeriesCollection()) {
        if ($s.Formula -like '*$K$28*' -and $s.HasDataLabels) { $ser = $s }
    }
    if ($ser -eq $null) { throw "Serie des positions introuvable dans le graphique" }

    # Position associee a chaque point : colonne B ("2 1 3" -> "213") ; lignes sans libelle situees
    # sur l'axe (x = y = 0) = centre du niveau z ("z00")
    # Cle de la table = numero du point dans la serie (1 = premiere ligne, ordre COM 1-based).
    # -replace '\s' retire les espaces ; -notmatch '^\d{3}$' detecte les libelles non conformes.
    # Piege : Value2 renvoie un nombre (0 compare avec -eq) ; Text renvoie le libelle affiche.
    $posOfPoint = @{}
    for ($r = $FIRST_ROW; $r -le $LAST_ROW; $r++) {
        $lab = ($ws.Cells.Item($r, 2).Text -replace '\s', '')
        if ($lab -notmatch '^\d{3}$') {
            $x = $ws.Cells.Item($r, 3).Value2; $y = $ws.Cells.Item($r, 4).Value2
            $z = ("" + $ws.Cells.Item($r, 5).Value2).Trim()
            if ($x -eq 0 -and $y -eq 0 -and $z -match '^\d$') { $lab = $z + '00' } else { $lab = $null }
        }
        $posOfPoint[$r - $FIRST_ROW + 1] = $lab
    }

    # Les dessins poses SUR la feuille (legende Fail/Past/No Test, "READER", fleche et texte "Distance...")
    # ne font pas partie du graphique : Chart.Export ne les verrait pas. On les copie donc une fois
    # A L'INTERIEUR du graphique, a la meme place. On exclut les curseurs / cases a cocher (type 8),
    # les boutons de macro ("reset view") et le graphique lui-meme.
    # (Remarque : on n'utilise pas CopyPicture sur le graphique, car Excel colle une image blanche des
    #  qu'un point a ete recolore.)
    $xl.ScreenUpdating = $true
    foreach ($sh in @($ws.Shapes)) {
        $macro = ''
        try { $macro = $sh.OnAction } catch { }
        if ($sh.Type -eq 8 -or $macro -or $sh.Name -eq $co.Name) { continue }
        $sh.Copy()
        Start-Sleep -Milliseconds 150
        $ch.Paste() | Out-Null
        $copy = $ch.Shapes.Item($ch.Shapes.Count)
        $copy.Left = $sh.Left - $co.Left
        $copy.Top = $sh.Top - $co.Top
    }

    # Une iteration = une image PNG. Les couleurs sont recalculees pour chaque job, donc le graphique
    # est recolore avant chaque export (le classeur n'est pas enregistre entre deux jobs).
    foreach ($job in $cfg.jobs) {
        # couleur de chaque point selon le verdict de sa position
        $n = $ser.Points().Count
        for ($i = 1; $i -le $n; $i++) {
            $pos = $posOfPoint[$i]
            if ($pos -eq $null) { continue }                     # point sans position (ex. axe) : non colore
            # Acces dynamique $job.verdicts.$pos : la cle est le code position ('000', '410'...).
            # Verdict absent du job -> NONE (blanc) ; verdict inconnu (INC, ENV, NA...) -> OTHER (orange).
            $v = $job.verdicts.$pos
            if ($v -eq $null) { $key = 'NONE' } elseif ($COLORS.ContainsKey($v)) { $key = $v } else { $key = 'OTHER' }
            $pt = $ser.Points($i)
            $pt.MarkerStyle = 8                                  # rond (xlMarkerStyleCircle = 8)
            $pt.MarkerSize = 13
            $pt.MarkerBackgroundColor = $COLORS[$key][0]
            $pt.MarkerForegroundColor = $COLORS[$key][1]
        }
        $ch.ChartArea.Format.Line.Visible = 0                    # pas de cadre autour de l'image
        # Chart.Export(fichier) : exporte le graphique en PNG (format deduit de l'extension).
        # Le ' | Out-Null' evite d'afficher le booleen retourne par la methode COM.
        $ch.Export($job.png) | Out-Null                          # graphique (+ dessins copies) -> PNG
        Write-Output ("OK " + $job.png)                          # ligne lue (ou ignoree) par le Python
    }
    # Fermeture sans sauvegarde ($false) : le modele reste intact. Non atteint si une erreur survient
    # plus haut ; le finally quitte Excel dans tous les cas.
    $wb.Close($false)
}
finally {
    # Quit puis liberation COM : sans ReleaseComObject, un EXCEL.EXE fantome peut rester actif.
    $xl.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
