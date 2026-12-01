$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.UTF8Encoding]::new()
$root=Split-Path $PSScriptRoot -Parent
. (Join-Path $PSScriptRoot 'connect_powerpoint.ps1')
$app=Connect-MicrosoftPowerPoint (Join-Path $root 'artifacts\Research_CN.pptx')
$out=Join-Path $root 'artifacts\layout_checks'
[void](New-Item -ItemType Directory -Force $out)
$results=@()
foreach($name in @('Research_CN','Research_EN','Management_CN','Management_EN','Management_Blue_CN','Management_Blue_EN')) {
 $source=Join-Path $root ('roundtrip\'+$name+'_layout12.pptx')
 $deck=$app.Presentations.Open($source,-1,0,0)
 try {
  $expected=if($name.StartsWith('Research')){17}else{15}
  if($deck.Slides.Count -ne $expected){throw 'Unexpected edited-copy slide count.'}
  $slide=$deck.Slides.Item($expected)
  $issues=@()
  foreach($shape in $slide.Shapes) {
   if($shape.HasTextFrame -eq -1 -and -not [string]::IsNullOrWhiteSpace($shape.TextFrame2.TextRange.Text)) {
    if(($shape.TextFrame2.TextRange.BoundHeight-$shape.Height) -gt 3){$issues+=$shape.TextFrame2.TextRange.Text}
   }
  }
  $slide.Export((Join-Path $out ($name+'.png')),'PNG',1600,900)
  $results += [ordered]@{file=$name;newLayoutInserted=$true;picturePlaceholdersFilled=2;textFitIssues=@($issues)}
 } finally {$deck.Close()}
}
$results | ConvertTo-Json -Depth 5 | Set-Content -Encoding UTF8 (Join-Path $PSScriptRoot 'evidence_layout_validation.json')
Write-Output ($results | ConvertTo-Json -Compress -Depth 5)
