# 指定したPPTXだけを開き、PowerPointの直接PNG・PDF・行位置を比較基準として保存する。既存のプレゼンテーションは閉じない。
# Windows PowerShell 5はBOMのないUTF-8を既定のANSIとして読み、日本語のコメントが次の行を飲み込む。BOM付きで保存する。
param([Parameter(Mandatory=$true)][string]$InputFile, [Parameter(Mandatory=$true)][string]$OutputDirectory, [int]$Width = 1280)
$ErrorActionPreference = 'Stop'
# WSLの呼び出し元はUTF-8で読む。既定のコードページのままだとメッセージが文字化けする。
[Console]::OutputEncoding = [Text.Encoding]::UTF8
if (Test-Path -LiteralPath $OutputDirectory) { throw '出力先には存在しないディレクトリを指定してください' }
[void](New-Item -ItemType Directory -Path $OutputDirectory)
# WSLからのタイムアウトではWindows側のPowerShellが残るため、呼び出し元が終了できるようにPIDを残す。
Set-Content -LiteralPath (Join-Path $OutputDirectory 'powershell.pid') -Value $PID -Encoding ASCII
# PowerPointがない環境を他の失敗と区別できるよう、終了コード3で返す（powerpoint.tsのPOWERPOINT_UNAVAILABLE）。
try { $app = New-Object -ComObject PowerPoint.Application }
catch { [Console]::Error.WriteLine('PowerPointをCOMで起動できません: ' + $_.Exception.Message); exit 3 }
$security = $app.AutomationSecurity
$presentation = $null
# PowerPointにはローカルのパスだけを渡す。WSLの共有パスへの保存は応答しなくなることがある。
$temporary = Join-Path $env:TEMP ('cupptx-powerpoint-' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $temporary)
try {
 $app.AutomationSecurity = 3
 $source = Join-Path $temporary 'input.pptx'
 Copy-Item -LiteralPath $InputFile -Destination $source
 $presentation = $app.Presentations.Open($source, -1, 0, 0)
 $scale = $Width / $presentation.PageSetup.SlideWidth
 # 比較側（JSのMath.round）と同じく0.5を切り上げる。既定の銀行丸めでは寸法の照合に失敗する。
 $height = [int][Math]::Round($presentation.PageSetup.SlideHeight * $scale, [MidpointRounding]::AwayFromZero)
 $slides = @()
 foreach ($slide in $presentation.Slides) {
  $file = 'slide-' + $slide.SlideIndex + '.png'
  $png = Join-Path $temporary $file
  $slide.Export($png, 'PNG', $Width, $height)
  Copy-Item -LiteralPath $png -Destination (Join-Path $OutputDirectory $file)
  $shapes = @()
  foreach ($shape in $slide.Shapes) {
   if ($shape.HasTextFrame -and $shape.TextFrame.HasText) {
    $range = $shape.TextFrame.TextRange
    $lines = @()
    for ($i = 1; $i -le $range.Lines().Count; $i++) {
     $line = $range.Lines($i, 1)
     $first = $line.Characters(1, 1)
     $lines += @{ text=$line.Text; x=$first.BoundLeft * $scale; y=$first.BoundTop * $scale; firstWidth=$first.BoundWidth * $scale; width=$line.BoundWidth * $scale; height=$line.BoundHeight * $scale }
    }
    $shapes += @{ name=$shape.Name; lines=$lines }
   }
  }
  $slides += @{ page=$slide.SlideIndex; file=$file; shapes=$shapes }
 }
 # 文字位置はPDFのベクター座標で測る。ExportAsFixedFormatはPowerShellから引数を渡せないため、PDF保存（32）を使う。
 # Slide.Exportは非表示のスライドも出力するが、PDF保存は非表示を省きPrintHiddenSlidesも見ない。
 # PNGとページを対応させるため、読み取り専用で開いた一時コピー上だけで非表示を解除する（元のPPTXは変えない）。
 foreach ($slide in $presentation.Slides) { $slide.SlideShowTransition.Hidden = 0 }
 $pdf = Join-Path $temporary 'slides.pdf'
 $presentation.SaveCopyAs($pdf, 32)
 Copy-Item -LiteralPath $pdf -Destination (Join-Path $OutputDirectory 'slides.pdf')
 @{
  kind='powerpoint-slide-export-png'
  pptxSha256=(Get-FileHash -LiteralPath $InputFile -Algorithm SHA256).Hash.ToLowerInvariant()
  powerpoint=$app.Version
  width=$Width
  height=$height
  pdf='slides.pdf'
  slides=$slides
 } | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath (Join-Path $OutputDirectory 'positions.json') -Encoding UTF8
 Write-Output ('PowerPointの出力: ' + $slides.Count + '枚')
} finally {
 try { if ($null -ne $presentation) { $presentation.Close(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($presentation) } }
 finally {
  $app.AutomationSecurity = $security
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
  Remove-Item -LiteralPath $temporary -Recurse -Force -ErrorAction SilentlyContinue
 }
}
