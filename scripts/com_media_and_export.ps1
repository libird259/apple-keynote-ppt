<#
.SYNOPSIS
  Backward-compatible wrapper delegating to `export_powerpoint.ps1`.
#>
param(
  [Parameter(Mandatory = $true)][string]$PptxPath,
  [string]$ExportPngDir = "",
  [string]$VideoPath = "",
  [int]$VideoSlide = 0,
  [string]$PosterPath = "",
  [bool]$FullScreen = $true,
  [bool]$AutoPlay = $false,
  [string]$ExportMp4Path = ""
)

$target = Join-Path $PSScriptRoot "export_powerpoint.ps1"
& $target `
  -PptxPath $PptxPath `
  -InPlace `
  -ExportPngDir $ExportPngDir `
  -VideoPath $VideoPath `
  -VideoSlide $VideoSlide `
  -PosterPath $PosterPath `
  -FullScreen $FullScreen `
  -AutoPlay $AutoPlay `
  -ExportMp4Path $ExportMp4Path
