param([Parameter(Mandatory=$true)][string]$Folder)
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.UTF8Encoding]::new()
$existed=@(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
. (Join-Path $PSScriptRoot 'connect_powerpoint.ps1')
$app=Connect-MicrosoftPowerPoint (Join-Path $Folder 'Management_EN.pptx')
$oldAlerts=$app.DisplayAlerts
$app.DisplayAlerts=2
Write-Output ('ENGINE='+$app.Version+'; PATH='+$app.Path)
$anchor=$app.Presentations.Add(0)
$deck=$null
try {
 foreach($name in @('Management_EN','Management_CN','Management_Blue_EN','Management_Blue_CN','Research_EN','Research_CN')) {
  $expectedSlides=if($name.StartsWith('Research')){16}else{14}
  foreach($ext in @('.pptx','.potx')) {
   $deck=$app.Presentations.Open((Join-Path $Folder ($name+$ext)),-1,0,0)
   if($deck.Slides.Count-ne$expectedSlides -or $deck.SlideMaster.CustomLayouts.Count-ne12){throw 'Unexpected document structure.'}
   $charts=0
   foreach($slide in $deck.Slides){foreach($shape in $slide.Shapes){if($shape.HasChart-eq-1){$charts++}}}
   $expected=if($name.StartsWith('Research')){4}else{1}
   if($charts-ne$expected){throw 'Missing chart.'}
   $deck.Close()
   [void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck)
   $deck=$null
   Write-Output ('DELIVERED_FILE_OK='+$name+$ext)
  }
 }
} finally {
 if($deck-ne$null){try{$deck.Close()}catch{}}
 try{$anchor.Saved=-1;$anchor.Close()}catch{}
 $app.DisplayAlerts=$oldAlerts
 if(-not $existed){try{if($app.Presentations.Count-eq0){$app.Quit()}}catch{}}
 [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
