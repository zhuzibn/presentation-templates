param([switch]$ManagementOnly)
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$names=@('Research_Blue_CN','Research_Blue_EN','Management_Blue_CN')
if ($ManagementOnly) { $names=@($names | Where-Object { $_.StartsWith('Management') }) }
$files=$names | ForEach-Object { Join-Path $root ('intermediates\'+$_+'.pptx') }
& (Join-Path $PSScriptRoot 'export_powerpoint.ps1') -SourceFile $files -OutputDirectory (Join-Path $root 'artifacts')
