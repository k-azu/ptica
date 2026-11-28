param(
 [Parameter(Mandatory=$true)][string]$CasesFile,
 [Parameter(Mandatory=$true)][string]$OutputDirectory,
 [string]$BulletButtonName = '箇条書き',
 [string]$NumberButtonName = '段落番号'
)
$ErrorActionPreference = 'Stop'
if (-not (Test-Path -LiteralPath $CasesFile -PathType Leaf)) { throw '操作入力のJSONが見つかりません' }
$cases = Get-Content -LiteralPath $CasesFile -Raw -Encoding UTF8 | ConvertFrom-Json
# 新規の通常テキストボックスへ標準ボタンを適用する。PPTXの設定を読み込む比較とは区別する。
if (Test-Path -LiteralPath $OutputDirectory) { throw '出力先には存在しないディレクトリを指定してください' }
[void](New-Item -ItemType Directory -Path $OutputDirectory)
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
$app = New-Object -ComObject PowerPoint.Application
$security = $app.AutomationSecurity
$presentation = $null
$previous = $null
function Button($name) {
 $window = [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr][long]$app.HWND)
 $condition = New-Object System.Windows.Automation.AndCondition(
  (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, $name)),
  (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::SplitButton))
 )
 $button = $window.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $condition)
 if ($null -eq $button) { throw '標準の箇条書きボタンが見つかりません。リボンと言語の設定を確認してください' }
 $button.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
 Start-Sleep -Milliseconds 200
}
try {
 try { $previous = $app.ActiveWindow } catch {}
 $app.AutomationSecurity = 3
 $presentation = $app.Presentations.Add(-1)
 $presentation.PageSetup.SlideWidth = 960
 $presentation.PageSetup.SlideHeight = 540
 $results = @()
 $index = 0
 foreach ($case in $cases) {
  if ($index % 4 -eq 0) { $slide = $presentation.Slides.Add($presentation.Slides.Count + 1, 12) }
  $shape = $slide.Shapes.AddTextbox(1, 24, 12 + 130 * ($index % 4), 850, 120)
  $shape.Name = $case.id
  $shape.TextFrame.AutoSize = 0
  $range = $shape.TextFrame.TextRange
  $range.Text = 'Body'
  $range.Font.Name = $case.font
  $range.Font.NameFarEast = $case.font
  $range.Font.Size = [single]($case.size / 100)
  if ($null -ne $case.marginLeft) { $shape.TextFrame2.TextRange.ParagraphFormat.LeftIndent = [single]($case.marginLeft / 12700) }
  if ($null -ne $case.indent) { $shape.TextFrame2.TextRange.ParagraphFormat.FirstLineIndent = [single]($case.indent / 12700) }
  $presentation.Windows.Item(1).Activate()
  $presentation.Windows.Item(1).View.GotoSlide($slide.SlideIndex)
  $range.Select()
  if ($case.kind -eq 'number') { Button $NumberButtonName } else { Button $BulletButtonName }
  if ($case.char) { $range.ParagraphFormat.Bullet.Character = [int][char]$case.char }
  if ($case.bulletFont) { $range.ParagraphFormat.Bullet.Font.Name = $case.bulletFont }
  if ($case.numberThenChar) { Button $NumberButtonName; Button $BulletButtonName }
  for ($level = 0; $level -lt $case.level; $level++) { $app.CommandBars.ExecuteMso('IndentIncrease') }
  if ($case.remove) {
   if ($case.kind -eq 'number') { Button $NumberButtonName } else { Button $BulletButtonName }
  }
  $paragraph = $shape.TextFrame2.TextRange.ParagraphFormat
  $first = $range.Characters(1, 1)
  $results += @{
   id=$case.id; page=$slide.SlideIndex; level=($range.IndentLevel - 1)
   marginLeft=[int][Math]::Round($paragraph.LeftIndent * 12700)
   indent=[int][Math]::Round($paragraph.FirstLineIndent * 12700)
   bullet=($range.ParagraphFormat.Bullet.Visible -ne 0)
   x=$first.BoundLeft; y=$first.BoundTop; width=$first.BoundWidth; height=$first.BoundHeight
  }
  $index++
 }
 foreach ($slide in $presentation.Slides) { $slide.Export((Join-Path $OutputDirectory ('slide-' + $slide.SlideIndex + '.png')), 'PNG', 960, 540) }
 $presentation.SaveCopyAs((Join-Path $OutputDirectory 'native.pptx'), 24)
 @{
  kind='powerpoint-ui-bullet-defaults'; casesSha256=(Get-FileHash -LiteralPath $CasesFile -Algorithm SHA256).Hash.ToLowerInvariant()
  results=$results
 } | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $OutputDirectory 'positions.json') -Encoding UTF8
} finally {
 if ($null -ne $presentation) { $presentation.Saved=-1; $presentation.Close(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($presentation) }
 $app.AutomationSecurity = $security
 if ($null -ne $previous) { try { $previous.Activate() } catch {} }
 [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
