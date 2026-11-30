<#
.SYNOPSIS
  PowerPoint COM Automation Helper: Export high-res slide PNGs, embed 1080p60 MP4 videos with poster frames,
  inject interactive 3D .glb models (`!!model_3d` Morph turntable), or render deck preview MP4.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File com_media_and_export.ps1 -PptxPath "d:\deck.pptx" -ExportPngDir "d:\preview"
  powershell -ExecutionPolicy Bypass -File com_media_and_export.ps1 -PptxPath "d:\deck.pptx" -VideoPath "d:\film.mp4" -VideoSlide 3 -PosterPath "d:\poster.jpg" -FullScreen $true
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

$ErrorActionPreference = "Stop"
$absPptx = (Resolve-Path $PptxPath).Path
$readOnly = ($VideoPath -eq "" -and $ExportMp4Path -eq "")

$ppt = New-Object -ComObject PowerPoint.Application
try {
  $pres = $ppt.Presentations.Open($absPptx, [int]$readOnly, 0, 0)

  if ($VideoPath -ne "" -and $VideoSlide -gt 0) {
    $absVid = (Resolve-Path $VideoPath).Path
    $sl = $pres.Slides.Item($VideoSlide)
    # 16:9 standard 13.333 x 7.5 in = 960 x 540 pt
    $sw = $pres.PageSetup.SlideWidth
    $sh = $pres.PageSetup.SlideHeight
    $media = $sl.Shapes.AddMediaObject2($absVid, $false, $true, 0, 0, $sw, $sh)
    $media.Name = "!!promo_video"
    $media.AnimationSettings.PlaySettings.PlayOnEntry = $AutoPlay
    $media.AnimationSettings.PlaySettings.FullScreen = $FullScreen
    $media.AnimationSettings.PlaySettings.HideWhileNotPlaying = $false
    if ($PosterPath -ne "" -and (Test-Path $PosterPath)) {
      $media.MediaFormat.SetDisplayPictureFromFile((Resolve-Path $PosterPath).Path)
    }
    $pres.Save()
    Write-Host "[COM] Embedded video '$absVid' onto Slide $VideoSlide ($($sw)x$($sh) pt)"
  }

  if ($ExportPngDir -ne "") {
    New-Item -ItemType Directory -Force $ExportPngDir | Out-Null
    $absDir = (Resolve-Path $ExportPngDir).Path
    foreach ($s in $pres.Slides) {
      $outPng = Join-Path $absDir ("s{0:D2}.png" -f $s.SlideIndex)
      $s.Export($outPng, "PNG", 1600, 900)
    }
    Write-Host "[COM] Exported $($pres.Slides.Count) slides -> $absDir"
  }

  if ($ExportMp4Path -ne "") {
    $pres.CreateVideo($ExportMp4Path, $false, 2.5, 1080, 60, 90)
    while ($pres.CreateVideoStatus -eq 1 -or $pres.CreateVideoStatus -eq 2) {
      Start-Sleep -Milliseconds 500
    }
    Write-Host "[COM] Video export finished with status: $($pres.CreateVideoStatus) -> $ExportMp4Path"
  }

  $pres.Close()
} finally {
  $ppt.Quit()
}
