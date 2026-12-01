param([string]$Folder = (Join-Path (Split-Path $PSScriptRoot -Parent) 'artifacts'))
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new()
$results = @()
$fitIssues = @()
$scratch = Join-Path (Split-Path $PSScriptRoot -Parent) 'roundtrip'
[void](New-Item -ItemType Directory -Force $scratch)
$existed = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
. (Join-Path $PSScriptRoot 'connect_powerpoint.ps1')
$app=Connect-MicrosoftPowerPoint (Join-Path $Folder 'Management_EN.pptx')
$app.Visible=-1
$oldAlerts=$app.DisplayAlerts
$app.DisplayAlerts = 2
$anchor=$app.Presentations.Add(0)
try {
    foreach ($name in @('Management_EN','Management_CN','Management_Blue_EN','Management_Blue_CN','Research_EN','Research_CN')) {
        $expectedSlides=if($name.StartsWith('Research')){16}else{14}
        foreach ($extension in @('.pptx','.potx')) {
            $file = Join-Path $Folder ($name + $extension)
            Write-Output ('VERIFY=' + $file)
            $deck = $app.Presentations.Open($file, -1, 0, 0)
            if ($deck.Slides.Count -ne $expectedSlides) { throw ('Invalid slide count: ' + $file) }
            if ($deck.SlideMaster.CustomLayouts.Count -ne 12) { throw ('Invalid layout count: ' + $file) }
            $shapeCounts = @()
            $charts = 0
            $tables = 0
            foreach ($slide in $deck.Slides) {
                $shapeCounts += $slide.Shapes.Count
                foreach ($shape in $slide.Shapes) {
                    if ($shape.HasChart -eq -1) { $charts++ }
                    if ($shape.HasTable -eq -1) { $tables++ }
                    if ($extension -eq '.pptx' -and $shape.HasTextFrame -eq -1) {
                        $text=$shape.TextFrame2.TextRange
                        if (-not [string]::IsNullOrWhiteSpace($text.Text) -and ($text.BoundHeight-$shape.Height) -gt 3) {
                            $fitIssues += [ordered]@{file=$name;slide=$slide.SlideIndex;shape=$shape.Name;text=$text.Text;excessHeightPoints=($text.BoundHeight-$shape.Height)}
                        }
                    }
                }
            }
            $expectedCharts = if ($name.StartsWith('Research')) { 4 } else { 1 }
            if ($charts -ne $expectedCharts) { throw ('Editable chart count changed: ' + $file) }
            $copy = Join-Path $scratch ($name + $extension.Substring(1) + '_roundtrip.pptx')
            $deck.SaveCopyAs($copy,24)
            $deck.Close()
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck)
            $deck = $app.Presentations.Open($copy,-1,0,0)
            if ($deck.Slides.Count -ne $expectedSlides) { throw ('Roundtrip slide count changed: ' + $file) }
            for ($i = 1; $i -le $expectedSlides; $i++) {
                if ($deck.Slides.Item($i).Shapes.Count -ne $shapeCounts[$i-1]) { throw ('Shapes changed: ' + $file) }
            }
            if ($extension -eq '.potx') {
                for ($j = 1; $j -le 12; $j++) {
                    [void]$deck.Slides.AddSlide($deck.Slides.Count+1,$deck.SlideMaster.CustomLayouts.Item($j))
                }
                if ($deck.Slides.Count -ne ($expectedSlides+12)) { throw 'Native layout insertion failed.' }
            }
            $deck.Saved=-1
            $deck.Close()
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck)
            $result = [ordered]@{file=($name+$extension); powerpointVersion=$app.Version; applicationPath=$app.Path; opened=$true; savedAndReopened=$true; slides=$expectedSlides; layouts=12; charts=$charts; tables=$tables; shapeCounts=$shapeCounts; nativeLayoutInsertion=($extension -eq '.potx')}
            $results += $result
            Write-Output ($result | ConvertTo-Json -Compress -Depth 4)
        }
    }
    $results | ConvertTo-Json -Depth 5 | Set-Content -Encoding UTF8 (Join-Path $Folder 'powerpoint_validation.json')
    Copy-Item -LiteralPath (Join-Path $Folder 'powerpoint_validation.json') -Destination (Join-Path $PSScriptRoot 'powerpoint_validation.json')
    [ordered]@{issues=@($fitIssues)} | ConvertTo-Json -Depth 5 | Set-Content -Encoding UTF8 (Join-Path $PSScriptRoot 'text_fit_validation.json')
    Write-Output ('TEXT_FIT_CONCERNS='+$fitIssues.Count)
} finally {
    try {$anchor.Saved=-1;$anchor.Close()}catch{}
    $app.DisplayAlerts=$oldAlerts
    if (-not $existed) { try { if ($app.Presentations.Count -eq 0) { $app.Quit() } } catch {} }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
