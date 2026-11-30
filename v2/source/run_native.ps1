$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$files=@('Research_CN','Research_EN','Management_CN','Management_EN') | ForEach-Object { Join-Path $root ('intermediates\'+$_+'.pptx') }
& (Join-Path $PSScriptRoot 'export_powerpoint.ps1') -SourceFile $files -OutputDirectory (Join-Path $root 'artifacts')
