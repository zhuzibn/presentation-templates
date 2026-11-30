param(
    [Parameter(Mandatory=$true)][string[]]$SourceFile,
    [Parameter(Mandatory=$true)][string]$OutputDirectory
)
# Run after the Python build. Output must be separate from the input folder.
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new()
$SourceFiles = @($SourceFile | ForEach-Object { (Resolve-Path -LiteralPath $_).Path })
[void](New-Item -ItemType Directory -Force $OutputDirectory)
$OutputDirectory = (Resolve-Path -LiteralPath $OutputDirectory).Path
if (@($SourceFiles | Where-Object { [IO.Path]::GetDirectoryName($_) -eq $OutputDirectory }).Count -gt 0) {
    throw 'Choose a separate output directory; do not overwrite an open source file.'
}
[void](New-Item -ItemType Directory -Force (Join-Path $OutputDirectory 'previews'))
$existed = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
. (Join-Path $PSScriptRoot 'connect_powerpoint.ps1')
$app = Connect-MicrosoftPowerPoint $SourceFiles[0]
Write-Output ('ENGINE='+$app.Version+'; PATH='+$app.Path)
$app.Visible = -1
$oldAlerts = $app.DisplayAlerts
$app.DisplayAlerts = 2
$anchor = $app.Presentations.Add(0)
$deck = $null
try {
  foreach ($SourceFile in $SourceFiles) {
    $name = [IO.Path]::GetFileNameWithoutExtension($SourceFile)
    $expectedSlides = if ($name.StartsWith('Research')) {16} else {14}
    $deck = $app.Presentations.Open($SourceFile,-1,0,0)
    if ($deck.Slides.Count -ne $expectedSlides -or $deck.SlideMaster.CustomLayouts.Count -ne 12) {
        throw 'Unexpected slide or layout count.'
    }
    $deck.SaveCopyAs((Join-Path $OutputDirectory ($name+'.pptx')),24)
    $deck.SaveCopyAs((Join-Path $OutputDirectory ($name+'.potx')),26)
    $deck.Close()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck)
    $deck = $app.Presentations.Open((Join-Path $OutputDirectory ($name+'.pptx')),-1,0,0)
    $deck.SaveCopyAs((Join-Path $OutputDirectory ('previews\'+$name+'.pdf')),32)
    $images = Join-Path $OutputDirectory ('render\'+$name)
    [void](New-Item -ItemType Directory -Force $images)
    for ($i=1; $i -le $expectedSlides; $i++) {
        $deck.Slides.Item($i).Export((Join-Path $images ('slide-{0:d2}.png' -f $i)),'PNG',1600,900)
    }
    $deck.Close()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck)
    $deck = $null
    foreach ($ext in @('.pptx','.potx')) {
        $deck = $app.Presentations.Open((Join-Path $OutputDirectory ($name+$ext)),-1,0,0)
        if ($deck.Slides.Count -ne $expectedSlides -or $deck.SlideMaster.CustomLayouts.Count -ne 12) {
            throw ('Reopening failed: '+$name+$ext)
        }
        $deck.Close()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck)
        $deck = $null
    }
    Write-Output ('Native PowerPoint export and reopen passed: '+$name)
  }
} finally {
    if ($deck -ne $null) { try { $deck.Close() } catch {} }
    try { $anchor.Saved=-1; $anchor.Close() } catch {}
    $app.DisplayAlerts = $oldAlerts
    if (-not $existed) { try { if ($app.Presentations.Count -eq 0) { $app.Quit() } } catch {} }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
