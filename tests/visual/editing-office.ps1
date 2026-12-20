# 合成資料の本文・表をPowerPointで再編集し、保存して開き直した状態を採取する。
param([Parameter(Mandatory=$true)][string]$Directory)
$ErrorActionPreference = 'Stop'

function Read-Box($shape, [bool]$isCell = $false) {
    $range = $shape.TextFrame.TextRange
    $lines = @(for ($i = 1; $i -le $range.Lines().Count; $i++) {
        $line = $range.Lines($i, 1)
        $line.Text.TrimEnd()
    })
    # COMの座標はpt。Officeの浮動小数の丸めだけを許す。
    $epsilon = 0.05
    # 通常の図形はスライド座標、表セル内のTextRangeはセルの左上を原点に返す。
    $left = if ($isCell) { 0 } else { $shape.Left }
    $top = if ($isCell) { 0 } else { $shape.Top }
    $overflow = $range.BoundLeft -lt $left - $epsilon -or $range.BoundTop -lt $top - $epsilon -or
        $range.BoundLeft + $range.BoundWidth -gt $left + $shape.Width + $epsilon -or
        $range.BoundTop + $range.BoundHeight -gt $top + $shape.Height + $epsilon
    return @{ text=$range.Text; lines=$lines; overflow=$overflow }
}
function Read-Slide($presentation) {
    if ($presentation.Slides.Count -ne 1) { throw 'スライド枚数が一致しません' }
    $shapes = $presentation.Slides(1).Shapes
    $table = $shapes.Item('table').Table
    if ($table.Rows.Count -ne 2 -or $table.Columns.Count -ne 2) { throw '編集可能な2行2列の表が必要です' }
    $boxes = @{ heading=(Read-Box $shapes.Item('heading')); body=(Read-Box $shapes.Item('body')) }
    $rows = @(for ($r = 1; $r -le $table.Rows.Count; $r++) {
        for ($c = 1; $c -le $table.Columns.Count; $c++) {
            $boxes["table.r$($r - 1)c$($c - 1)"] = Read-Box $table.Cell($r, $c).Shape $true
        }
        [double]$table.Rows.Item($r).Height
    })
    return @{ boxes=$boxes; rowHeights=$rows }
}

$app = New-Object -ComObject PowerPoint.Application
$security = $app.AutomationSecurity
$presentation = $null
try {
    $app.AutomationSecurity = 3
    # The baseline records what measured it.
    $report = @{ powerpoint="$($app.Version) build $($app.Build), $([Environment]::OSVersion.VersionString)" }
    foreach ($state in @('before', 'after')) {
        $presentation = $app.Presentations.Open((Join-Path $Directory "$state.pptx"), -1, 0, 0)
        $report[$state] = Read-Slide $presentation
        $presentation.SaveCopyAs((Join-Path $Directory "$state.pdf"), 32)
        if ($state -eq 'after') {
            $shapes = $presentation.Slides(1).Shapes
            $body = $shapes.Item('body').TextFrame.TextRange
            $cell = $shapes.Item('table').Table.Cell(2, 2).Shape.TextFrame.TextRange
            [void]$body.Replace('資料', '文書')
            [void]$cell.Replace('確認', '点検')
            $report['edited'] = Read-Slide $presentation
            $presentation.SaveCopyAs((Join-Path $Directory 'office-edited.pptx'), 24)
        }
        $presentation.Close()
        $presentation = $null
    }
    $presentation = $app.Presentations.Open((Join-Path $Directory 'office-edited.pptx'), -1, 0, 0)
    $report['reopened'] = Read-Slide $presentation
    $report | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath (Join-Path $Directory 'office.json') -Encoding UTF8
} finally {
    try { if ($null -ne $presentation) { $presentation.Close() } }
    finally {
        $app.AutomationSecurity = $security
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    }
}
