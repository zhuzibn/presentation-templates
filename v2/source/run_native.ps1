param([switch]$ManagementOnly)
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$names=@('Research_CN','Research_EN','Management_CN','Management_EN','Management_Blue_CN','Management_Blue_EN')
if ($ManagementOnly) { $names=@($names | Where-Object { $_.StartsWith('Management') }) }
$files=$names | ForEach-Object { Join-Path $root ('intermediates\'+$_+'.pptx') }
& (Join-Path $PSScriptRoot 'export_powerpoint.ps1') -SourceFile $files -OutputDirectory (Join-Path $root 'artifacts')
