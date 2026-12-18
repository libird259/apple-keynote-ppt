<#
.SYNOPSIS
  Safe, full-featured Windows PowerPoint COM automation for apple-keynote-ppt v2.0.0.
  Supports MP4 embedding, poster frames, autoplay/fullscreen, native 3D .glb injection & rotation,
  transition .wav SFX, high-res PNG export, MP4 video export with progress & timeout, and safe COM lifecycle.
#>
param(
  [Parameter(Mandatory = $true)][string]$PptxPath,
  [string]$OutputPptxPath = "",
  [switch]$InPlace,
  [string]$ConfigJson = "",
  [string]$ExportPngDir = "",
  [int]$PngWidth = 1600,
  [int]$PngHeight = 900,
  [string]$VideoPath = "",
  [int]$VideoSlide = 0,
  [string]$PosterPath = "",
  [bool]$FullScreen = $true,
  [bool]$AutoPlay = $false,
  [string]$ExportMp4Path = "",
  [double]$DefaultSlideDuration = 2.4,
  [int]$Mp4Resolution = 720,
  [int]$Mp4Fps = 30,
  [int]$Mp4Quality = 88,
  [int]$VideoTimeoutSec = 300,
  [switch]$UseTimings,
  [switch]$VerifySlideShow,
  [string]$ReportJson = ""
)

$ErrorActionPreference = "Stop"

function Resolve-FullPath([string]$p) {
  if ([string]::IsNullOrWhiteSpace($p)) { return "" }
  return [System.IO.Path]::GetFullPath($p)
}

$absInput = (Resolve-Path $PptxPath).Path
$absOutPptx = if (-not [string]::IsNullOrWhiteSpace($OutputPptxPath)) { Resolve-FullPath $OutputPptxPath } else { "" }

$cfg = $null
if (-not [string]::IsNullOrWhiteSpace($ConfigJson)) {
  if (-not (Test-Path $ConfigJson)) { throw "ConfigJson not found: $ConfigJson" }
  $cfg = Get-Content -Path $ConfigJson -Raw -Encoding UTF8 | ConvertFrom-Json
}

$needsMutation = ($VideoPath -ne "" -and $VideoSlide -gt 0) -or (
  $cfg -ne $null -and (
    ($cfg.videos -and $cfg.videos.Count -gt 0) -or
    ($cfg.models_3d -and $cfg.models_3d.Count -gt 0) -or
    ($cfg.sfx -and $cfg.sfx.Count -gt 0)
  )
)

# Attach to existing PowerPoint if open; otherwise launch fresh and track ownership
$existingProcs = @(Get-Process -Name "POWERPNT" -ErrorAction SilentlyContinue)
$startedByScript = $false
$ppt = $null
if ($existingProcs.Count -gt 0) {
  try {
    $ppt = [Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application")
  } catch {
    $ppt = New-Object -ComObject PowerPoint.Application
    # COM may return an existing application. Do not quit a user session.
    $startedByScript = $false
  }
} else {
  $ppt = New-Object -ComObject PowerPoint.Application
  $startedByScript = $true
}

$pres = $null
$openedTargetPath = $absInput
$report = [ordered]@{
  ok = $true
  input_pptx = $absInput
  output_pptx = $null
  started_new_powerpoint = $startedByScript
  preexisting_open_count = 0
  png_files = @()
  mp4_path = $null
  mp4_status = $null
  videos_embedded = @()
  models_3d_embedded = @()
  sfx_embedded = @()
  errors = @()
}

try {
  $report.preexisting_open_count = $ppt.Presentations.Count

  # If mutating without -InPlace and -OutputPptxPath was provided, copy input first so original stays untouched
  if ($needsMutation -and (-not $InPlace)) {
    if ([string]::IsNullOrWhiteSpace($absOutPptx)) {
      $dir = [System.IO.Path]::GetDirectoryName($absInput)
      $stem = [System.IO.Path]::GetFileNameWithoutExtension($absInput)
      $absOutPptx = Join-Path $dir ($stem + "_com_edited.pptx")
    }
    if ($absOutPptx -ne $absInput) {
      $outDir = [System.IO.Path]::GetDirectoryName($absOutPptx)
      if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Force $outDir | Out-Null }
      Copy-Item -Path $absInput -Destination $absOutPptx -Force
      $openedTargetPath = $absOutPptx
    }
  } elseif ($InPlace) {
    $absOutPptx = $absInput
  }

  $readOnlyFlag = if ($needsMutation) { 0 } else { -1 }
  # Open without stealing focus (WithWindow = 0)
  $pres = $ppt.Presentations.Open($openedTargetPath, $readOnlyFlag, 0, 0)

  # Helper: embed one video
  $embedVideo = {
    param($v)
    $sIdx = [int]$v.slide
    $vidPath = (Resolve-Path $v.path).Path
    $sl = $pres.Slides.Item($sIdx)
    $sw = $pres.PageSetup.SlideWidth
    $sh = $pres.PageSetup.SlideHeight
    $lx = if ($null -ne $v.left_pt) { [double]$v.left_pt } else { 0.0 }
    $ty = if ($null -ne $v.top_pt) { [double]$v.top_pt } else { 0.0 }
    $fs = if ($null -ne $v.full_screen) { [bool]$v.full_screen } else { $FullScreen }
    $ww = if ($null -ne $v.width_pt) { [double]$v.width_pt } else { [double]$sw }
    $hh = if ($null -ne $v.height_pt) { [double]$v.height_pt } else { [double]$sh }
    $media = $sl.Shapes.AddMediaObject2($vidPath, $false, $true, $lx, $ty, $ww, $hh)
    $media.Name = if ($v.name) { [string]$v.name } else { "!!promo_video" }
    $auto = if ($null -ne $v.auto_play) { [bool]$v.auto_play } else { $AutoPlay }
    $loop = if ($null -ne $v.loop) { [bool]$v.loop } else { $false }
    $media.AnimationSettings.PlaySettings.PlayOnEntry = $auto
    $media.AnimationSettings.PlaySettings.LoopUntilStopped = $loop
    $media.AnimationSettings.PlaySettings.HideWhileNotPlaying = $false
    if ($fs -and ($null -eq $v.width_pt) -and ($null -eq $v.height_pt)) {
      $media.Left = 0
      $media.Top = 0
      $media.Width = $sw
      $media.Height = $sh
    }
    if ($v.poster_path -and (Test-Path $v.poster_path)) {
      $media.MediaFormat.SetDisplayPictureFromFile((Resolve-Path $v.poster_path).Path)
    }
    $report.videos_embedded += @{ slide = $sIdx; path = $vidPath; name = $media.Name; auto_play = $auto; full_screen = $fs }
    Write-Host "[COM] Embedded video '$vidPath' onto Slide $sIdx"
  }

  if ($VideoPath -ne "" -and $VideoSlide -gt 0) {
    & $embedVideo @{ slide = $VideoSlide; path = $VideoPath; poster_path = $PosterPath; full_screen = $FullScreen; auto_play = $AutoPlay }
  }
  if ($cfg -ne $null -and $cfg.videos) {
    foreach ($v in $cfg.videos) { & $embedVideo $v }
  }

  # Embed native 3D .glb models with exact Model3D rotations
  if ($cfg -ne $null -and $cfg.models_3d) {
    foreach ($m in $cfg.models_3d) {
      $sIdx = [int]$m.slide
      $glb = (Resolve-Path $m.path).Path
      $sl = $pres.Slides.Item($sIdx)
      $lx = if ($null -ne $m.left_pt) { [double]$m.left_pt } else { 240.0 }
      $ty = if ($null -ne $m.top_pt) { [double]$m.top_pt } else { 80.0 }
      $ww = if ($null -ne $m.width_pt) { [double]$m.width_pt } else { 480.0 }
      $hh = if ($null -ne $m.height_pt) { [double]$m.height_pt } else { 380.0 }
      $sh3d = $sl.Shapes.Add3DModel($glb, $false, $true, $lx, $ty, $ww, $hh)
      $sh3d.Name = if ($m.name) { [string]$m.name } else { "!!model_3d" }
      $sh3d.Model3D.ResetModel($true)
      if ($null -ne $m.rx) { $sh3d.Model3D.RotationX = [double]$m.rx }
      if ($null -ne $m.ry) { $sh3d.Model3D.RotationY = [double]$m.ry }
      if ($null -ne $m.rz) { $sh3d.Model3D.RotationZ = [double]$m.rz }
      $report.models_3d_embedded += @{
        slide = $sIdx; path = $glb; name = $sh3d.Name;
        rx = $sh3d.Model3D.RotationX; ry = $sh3d.Model3D.RotationY; rz = $sh3d.Model3D.RotationZ
      }
      Write-Host "[COM] Embedded 3D GLB on Slide ${sIdx}: name=$($sh3d.Name) rot=($($sh3d.Model3D.RotationX), $($sh3d.Model3D.RotationY), $($sh3d.Model3D.RotationZ))"
    }
  }

  # Embed transition WAV SFX
  if ($cfg -ne $null -and $cfg.sfx) {
    foreach ($fx in $cfg.sfx) {
      $sIdx = [int]$fx.slide
      $wav = (Resolve-Path $fx.path).Path
      $sl = $pres.Slides.Item($sIdx)
      $sl.SlideShowTransition.SoundEffect.ImportFromFile($wav)
      $report.sfx_embedded += @{ slide = $sIdx; path = $wav }
      Write-Host "[COM] Embedded SFX on Slide ${sIdx}: $wav"
    }
  }

  if ($needsMutation) {
    $pres.Save()
    $report.output_pptx = $openedTargetPath
  }

  if ($ExportPngDir -ne "") {
    New-Item -ItemType Directory -Force $ExportPngDir | Out-Null
    $absPngDir = (Resolve-Path $ExportPngDir).Path
    foreach ($s in $pres.Slides) {
      $outPng = Join-Path $absPngDir ("s{0:D2}.png" -f $s.SlideIndex)
      $s.Export($outPng, "PNG", $PngWidth, $PngHeight)
      if (-not (Test-Path $outPng) -or (Get-Item $outPng).Length -le 0) {
        throw "PNG export produced missing or empty file: $outPng"
      }
      $report.png_files += $outPng
    }
    Write-Host "[COM] Exported $($pres.Slides.Count) PNGs -> $absPngDir"
  }

  if ($ExportMp4Path -ne "") {
    $absMp4 = Resolve-FullPath $ExportMp4Path
    $mp4Dir = [System.IO.Path]::GetDirectoryName($absMp4)
    if (-not (Test-Path $mp4Dir)) { New-Item -ItemType Directory -Force $mp4Dir | Out-Null }
    if (Test-Path $absMp4) { Remove-Item $absMp4 -Force }

    $savedTimings = @()
    if ($UseTimings) {
      foreach ($s in $pres.Slides) {
        $savedTimings += [pscustomobject]@{
          Slide = $s
          AdvOn = [bool]$s.SlideShowTransition.AdvanceOnTime
          AdvTime = [single]$s.SlideShowTransition.AdvanceTime
        }
        if (-not $s.SlideShowTransition.AdvanceOnTime) {
          $s.SlideShowTransition.AdvanceOnTime = $true
          $s.SlideShowTransition.AdvanceTime = [single]$DefaultSlideDuration
        }
      }
    }

    try {
      $pres.CreateVideo($absMp4, [bool]$UseTimings, $DefaultSlideDuration, $Mp4Resolution, $Mp4Fps, $Mp4Quality)
      $swWatch = [System.Diagnostics.Stopwatch]::StartNew()
      $lastLog = -5
      # CreateVideoStatus: 0=None, 1=InProgress, 2=Queued, 3=Done, 4=Failed
      while ($pres.CreateVideoStatus -eq 1 -or $pres.CreateVideoStatus -eq 2) {
        $elapsed = [int]$swWatch.Elapsed.TotalSeconds
        if ($elapsed -ge $VideoTimeoutSec) {
          throw "PowerPoint CreateVideo timed out after ${VideoTimeoutSec}s (status=$($pres.CreateVideoStatus))"
        }
        if ($elapsed -ge ($lastLog + 5)) {
          Write-Host "[COM] CreateVideo status=$($pres.CreateVideoStatus) elapsed=${elapsed}s"
          $lastLog = $elapsed
        }
        Start-Sleep -Milliseconds 500
      }
      $finalStatus = [int]$pres.CreateVideoStatus
      $report.mp4_status = $finalStatus
      $report.mp4_use_timings = [bool]$UseTimings
      if ($finalStatus -ne 3) {
        throw "PowerPoint CreateVideo failed with status=$finalStatus (expected 3=ppMediaTaskStatusDone)"
      }
      if (-not (Test-Path $absMp4) -or (Get-Item $absMp4).Length -le 0) {
        throw "PowerPoint CreateVideo reported done but MP4 file is missing or empty: $absMp4"
      }
      $report.mp4_path = $absMp4
      Write-Host "[COM] Video export succeeded (status=$finalStatus, use_timings=$UseTimings) -> $absMp4"
    } finally {
      foreach ($st in $savedTimings) {
        $st.Slide.SlideShowTransition.AdvanceOnTime = $st.AdvOn
        $st.Slide.SlideShowTransition.AdvanceTime = $st.AdvTime
      }
    }
  }

  if ($VerifySlideShow) {
    $slideTotal = $pres.Slides.Count
    $ssInfo = [ordered]@{
      slide_count = $slideTotal
      forward_visited = @()
      bridge_auto_advanced = @()
      reverse_ok = $false
      bridge_checks = @()
      goto_ok = $false
      rapid_click_ok = $false
      notes_accessible = $true
      errors = @()
    }
    $ssView = $null
    try {
      $pres.SlideShowSettings.ShowType = 2
      $ssWin = $pres.SlideShowSettings.Run()
      $ssView = $ssWin.View
      Start-Sleep -Milliseconds 350

      # A reused PowerPoint window can start on a previously selected slide.
      $ssInfo.initial_slide = $ssView.Slide.SlideIndex
      if ($ssInfo.initial_slide -ne 1 -and !$pres.Slides.Item(1).SlideShowTransition.AdvanceOnTime) {
        $ssView.GotoSlide(1)
        Start-Sleep -Milliseconds 250
      }
      $visited = New-Object System.Collections.Generic.List[int]
      $autoAdv = New-Object System.Collections.Generic.List[int]
      $maxSteps = ($slideTotal * 2) + 4
      $step = 0
      while ($step -lt $maxSteps) {
        $step++
        try {
          $cur = $ssView.Slide.SlideIndex
          $visited.Add($cur)
          try {
            $null = $ssView.Slide.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text
          } catch {
            # Not all slides have notes text placeholder populated
          }
          if ($cur -ge $slideTotal) { break }
          # Next during a Morph can finish its build rather than advance.
          # Test normal navigation after settling, separate from rapid input.
          if (-not $ssView.Slide.SlideShowTransition.AdvanceOnTime) {
            $settle = [int](1000 * [double]$ssView.Slide.SlideShowTransition.Duration) + 850
            Start-Sleep -Milliseconds ([Math]::Max(950, $settle))
          }
          $ssView.Next()
          Start-Sleep -Milliseconds 180
          $landed = $ssView.Slide.SlideIndex
          # Let a heavy Morph land before dispatching a second Next.
          for ($retry = 0; $retry -lt 8 -and $landed -eq $cur; $retry++) {
            Start-Sleep -Milliseconds 80
            $landed = $ssView.Slide.SlideIndex
          }
          if ($landed -gt $cur) {
            $advTime = [double]$ssView.Slide.SlideShowTransition.AdvanceTime
            $advOn = [bool]$ssView.Slide.SlideShowTransition.AdvanceOnTime
            if ($advOn -and $advTime -lt 0.35) {
              Start-Sleep -Milliseconds ([int]([Math]::Max(450, ($advTime * 1000) + 600)))
              $afterAuto = $ssView.Slide.SlideIndex
              if ($afterAuto -gt $landed) {
                if (-not $autoAdv.Contains($landed)) { $autoAdv.Add($landed) }
              }
            }
          }
        } catch {
          $ssInfo.errors += "forward_step_${step}: $($_.Exception.Message)"
          break
        }
      }
      $ssInfo.forward_visited = @($visited)
      $ssInfo.bridge_auto_advanced = @($autoAdv)

      if ($slideTotal -ge 2) {
        try {
          $ssInfo.reverse_ok = $true
          $checkStarts = @(1)
          foreach ($page in $pres.Slides) {
            $transition = $page.SlideShowTransition
            if ($page.SlideIndex -gt 1 -and $page.SlideIndex -lt $slideTotal -and
                $transition.AdvanceOnTime -and $transition.AdvanceTime -lt 0.35) {
              $checkStarts += ($page.SlideIndex - 1)
            }
          }
          if ($checkStarts.Count -gt 1) { $checkStarts = $checkStarts[1..($checkStarts.Count - 1)] }
          foreach ($start in $checkStarts) {
            $dest = $start + 1
            $tr = $pres.Slides.Item($dest).SlideShowTransition
            $isAuto = $tr.AdvanceOnTime -and $tr.AdvanceTime -lt 0.35
            if ($isAuto) {
              $dest++
              $ssView.GotoSlide($start)
              Start-Sleep -Milliseconds 2000
              $ssView.Next()
              Start-Sleep -Milliseconds 3200
              $forward = $ssView.Slide.SlideIndex
              if ($forward -eq $dest -and -not $autoAdv.Contains($start + 1)) { $autoAdv.Add($start + 1) }
            }
            $ssView.GotoSlide($dest)
            Start-Sleep -Milliseconds 2000
            $beforeRev = $ssView.Slide.SlideIndex
            $ssView.Previous()
            Start-Sleep -Milliseconds 2600
            $afterRev = $ssView.Slide.SlideIndex
            $ssInfo.reverse_ok = $ssInfo.reverse_ok -and ($beforeRev -eq $dest) -and ($afterRev -eq $start)
            if ($isAuto) {
              $ssInfo.bridge_checks += [pscustomobject]@{
                source = $start; bridge = $start + 1; target = $dest
                after_one_next = $forward; before_previous = $beforeRev; after_previous = $afterRev
              }
            }
          }
          $ssInfo.bridge_auto_advanced = @($autoAdv)
        } catch {
          $ssInfo.reverse_ok = $false
          $ssInfo.errors += "reverse: $($_.Exception.Message)"
        }
        try {
          $ssView.GotoSlide(1)
          Start-Sleep -Milliseconds 150
          $ssInfo.goto_ok = ($ssView.Slide.SlideIndex -eq 1)
        } catch {
          $ssInfo.errors += "goto: $($_.Exception.Message)"
        }
        try {
          # Two Next calls would exit a two-slide show. Test a rapid round trip instead.
          $ssView.Next()
          if ($slideTotal -eq 2) {
            Start-Sleep -Milliseconds 120
            $forwardPage = $ssView.Slide.SlideIndex
            $ssView.Previous()
            Start-Sleep -Milliseconds 700
            $backPage = $ssView.Slide.SlideIndex
            $ssInfo.rapid_round_trip = @(1, $forwardPage, $backPage)
            $ssInfo.rapid_click_ok = ($forwardPage -eq 2 -and $backPage -eq 1)
          } else {
            $ssView.Next()
            Start-Sleep -Milliseconds 200
            $ssInfo.rapid_destination = $ssView.Slide.SlideIndex
            $ssInfo.rapid_click_ok = ($ssInfo.rapid_destination -ge 2)
          }
        } catch {
          $ssInfo.errors += "rapid_click: $($_.Exception.Message)"
        }
      } else {
        $ssInfo.reverse_ok = $true
        $ssInfo.goto_ok = $true
        $ssInfo.rapid_click_ok = $true
      }
    } catch {
      $ssInfo.errors += "slideshow_run: $($_.Exception.Message)"
    } finally {
      if ($null -ne $ssView) {
        try { $ssView.Exit() } catch {}
      }
    }
    $report.slideshow_verification = $ssInfo
    Write-Host "[COM] SlideShow verify visited=$($ssInfo.forward_visited -join ',') rev=$($ssInfo.reverse_ok) goto=$($ssInfo.goto_ok) rapid=$($ssInfo.rapid_click_ok)"
  }
} catch {
  $report.ok = $false
  $report.errors += $_.Exception.Message
  throw
} finally {
  if ($pres -ne $null) {
    try { $pres.Close() } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null } catch {}
  }
  if ($ppt -ne $null) {
    try {
      # CRITICAL: Never quit an existing PowerPoint session or close other user presentations!
      if ($startedByScript -and $ppt.Presentations.Count -eq 0) {
        $ppt.Quit()
      }
    } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
  if (-not [string]::IsNullOrWhiteSpace($ReportJson)) {
    $repDir = [System.IO.Path]::GetDirectoryName((Resolve-FullPath $ReportJson))
    if (-not (Test-Path $repDir)) { New-Item -ItemType Directory -Force $repDir | Out-Null }
    $report | ConvertTo-Json -Depth 6 | Set-Content -Path $ReportJson -Encoding UTF8
  }
}
