# Colors the 3D chart of "EMVCO view antenna extrem positions.xlsm" by verdict and exports it as PNG.
# Called by excel_view.py. Input (-Jobs): JSON file
#   { "template": "...xlsm", "jobs": [ { "png": "C:\\...\\pos_0.png", "verdicts": { "000": "PASS", ... } } ] }
# The workbook is opened READ-ONLY with macros DISABLED and is never saved.
param([Parameter(Mandatory = $true)][string]$Jobs)

$ErrorActionPreference = 'Stop'
$cfg = Get-Content -Raw -Encoding UTF8 $Jobs | ConvertFrom-Json

# Excel colors are BGR integers (R + 256*G + 65536*B). Each entry = (marker fill, marker border).
function BGR($r, $g, $b) { return [int]($r + 256 * $g + 65536 * $b) }
$COLORS = @{
    'PASS' = @((BGR 0 176 80), (BGR 0 120 50))       # green
    'FAIL' = @((BGR 255 0 0), (BGR 150 0 0))         # red
    'OTHER' = @((BGR 255 170 0), (BGR 160 100 0))    # orange: INC / ENV / NA
    'NONE' = @((BGR 255 255 255), (BGR 60 60 60))    # white: not tested
}
$SHEET = 'CA121_Min_Power_Level'     # sheet holding the 3D chart
$FIRST_ROW, $LAST_ROW = 28, 89       # rows of the points (col. B = position "z r phi", C/D/E = x/y/z)

$xl = New-Object -ComObject Excel.Application
try {
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.AutomationSecurity = 3                         # macros disabled
    $wb = $xl.Workbooks.Open($cfg.template, 0, $true)  # no link update, read-only
    $ws = $wb.Worksheets.Item($SHEET)
    $co = $ws.ChartObjects(1)
    $ch = $co.Chart

    # The positions series is the one built on $K$28 that has data labels.
    $ser = $null
    foreach ($s in $ch.SeriesCollection()) {
        if ($s.Formula -like '*$K$28*' -and $s.HasDataLabels) { $ser = $s }
    }
    if ($ser -eq $null) { throw "Positions series not found in the chart" }

    # Position of each point: column B ("2 1 3" -> "213"); rows without label on the axis (x = y = 0) = "z00".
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

    # Shapes drawn ON the sheet (legend, "READER", "Distance" arrow) are not part of the chart, so
    # Chart.Export would miss them: copy them once INSIDE the chart. Skip controls (type 8), macro buttons
    # and the chart itself.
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

    # One PNG per job: color each point from the verdict of its position, then export.
    foreach ($job in $cfg.jobs) {
        $n = $ser.Points().Count
        for ($i = 1; $i -le $n; $i++) {
            $pos = $posOfPoint[$i]
            if ($pos -eq $null) { continue }
            $v = $job.verdicts.$pos
            if ($v -eq $null) { $key = 'NONE' } elseif ($COLORS.ContainsKey($v)) { $key = $v } else { $key = 'OTHER' }
            $pt = $ser.Points($i)
            $pt.MarkerStyle = 8                        # circle
            $pt.MarkerSize = 13
            $pt.MarkerBackgroundColor = $COLORS[$key][0]
            $pt.MarkerForegroundColor = $COLORS[$key][1]
        }
        $ch.ChartArea.Format.Line.Visible = 0          # no frame around the image
        $ch.Export($job.png) | Out-Null
        Write-Output ("OK " + $job.png)
    }
    $wb.Close($false)                                  # close without saving
}
finally {
    $xl.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
