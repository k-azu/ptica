# Open only the synthetic chart emitted by this test. Close only its embedded workbook.
param([Parameter(Mandatory=$true)][string]$Directory)
$ErrorActionPreference = 'Stop'

Set-Content -LiteralPath (Join-Path $Directory 'powershell.pid') -Value $PID -Encoding ASCII

function Check-Chart($presentation, [bool]$edit) {
    $shape = $presentation.Slides.Item(1).Shapes.Item(1)
    if (!$shape.HasChart) { throw 'Expected a native PowerPoint chart.' }
    $chart = $shape.Chart
    $data = $chart.ChartData
    if ($data.IsLinked) { throw 'Expected an embedded workbook.' }
    Write-Output "Opening the embedded workbook (edit=$edit)."
    $data.Activate()
    Write-Output "Reading the embedded sheet."
    $book = $data.Workbook
    try {
        $cell = $book.Worksheets.Item(1).Range('B2')
        $expected = if ($edit) { 10 } else { 37 }
        if ($cell.Value2 -ne $expected) { throw "Unexpected embedded cell B2: $($cell.Value2), expected $expected." }
        if ($edit) { $cell.Value2 = [double]37 }
        if ($cell.Value2 -ne 37) { throw 'The embedded worksheet did not accept the edit.' }
        Write-Output "Verified embedded cell B2 = 37."
    } finally {
        # PowerPoint owns this embedded workbook. Saving and closing its presentation
        # commits the OLE object. Workbook.Close can request a separate workbook file.
        if ($null -ne $cell) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cell) }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($book)
    }
    if ($edit) { return }
    Write-Output "Checking the saved chart series."
    $series = @($chart.SeriesCollection(1).Values)
    if ($series.Count -ne 3 -or $series[0] -ne 37 -or $series[1] -ne 20 -or $series[2] -ne 15) {
        throw "Expected edited PowerPoint series [37,20,15], got [$series]."
    }
}

function Open-TestPresentation($app, $path, $readOnly) {
    $security = $app.AutomationSecurity
    try {
        $app.AutomationSecurity = 3
        return $app.Presentations.Open($path, $readOnly, 0, -1)
    } finally {
        $app.AutomationSecurity = $security
    }
}

$temp = Join-Path $env:TEMP ('ptica-chart-' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $temp)
$app = $null
$presentation = $null
try {
    $app = New-Object -ComObject PowerPoint.Application
    $source = Join-Path $temp 'input.pptx'
    $saved = Join-Path $temp 'edited.pptx'
    Copy-Item -LiteralPath (Join-Path $Directory 'input.pptx') -Destination $source
    # Activating an embedded Excel workbook needs a presentation window.
    $presentation = Open-TestPresentation $app $source 0
    Check-Chart $presentation $true
    Write-Output "Saving the edited presentation."
    $presentation.SaveCopyAs($saved, 24)
    $presentation.Saved = -1
    $presentation.Close()
    $presentation = $null
    $presentation = Open-TestPresentation $app $saved -1
    Check-Chart $presentation $false
    Copy-Item -LiteralPath $saved -Destination (Join-Path $Directory 'edited.pptx')
} finally {
    try {
        if ($null -ne $presentation) { $presentation.Saved = -1; $presentation.Close() }
    } finally {
        if ($null -ne $app) {
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
        }
        Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue
    }
}
