# STRATA KINETIC — Spatial Rotation, Choreography, Surface & Motion QA

## 1. Design & Platform Research (Official Sources)

### Apple Spatial Design & Motion Principles
- **WWDC23 · Principles of spatial design (10072)** & **Apple HIG — Designing for visionOS / Spatial layout**:
  - Depth establishes visual hierarchy: foreground active surfaces, navigation sidebars, and floating controls separate along a shared Z-axis rather than scattering around independent pivots.
  - Ergonomic depth cues require **consistent occlusion, perspective scaling, contact shadows, and restrained motion** so eyes can track any corner or control without disorientation or double images.
- **Apple HIG — Motion & WWDC23/24 SwiftUI Animation (10151, 10158)**:
  - Purposeful, velocity-continuous asymmetric motion: prompt perspective onset, continuous middle travel, unhurried deceleration settle, and clean reverse choreography (retract elevated layers before returning to rest).
  - Dynamic materials and lighting react to viewing angle (`Directional Light`, subtle specular rim on polished edges, elevation-coupled soft shadows) without sacrificing text legibility.

### Microsoft PowerPoint 3D & Morph Specifications
- **Microsoft Support — Morph transition tips and tricks**:
  - Morph interpolates shared `!!`-named objects across slides when the underlying object identity and resource remain continuous (`byObject` option).
- **DrawingML `<a:scene3d>` / `<a:sp3d>` & COM `ThreeDFormat` (MS-ODRAWXML / PowerPoint VBA Reference)**:
  - `<a:scene3d>` defines `<a:camera prst="...">` + `<a:rot lat="..." lon="..." rev="..."/>` (in `1/60,000` degree units) and `<a:lightRig rig="..." dir="..."/>`.
  - `<a:sp3d>` defines bevels, extrusion, `prstMaterial`, and `z` offset (in EMUs).
- **Microsoft 3D Content Guidelines for Office (`.glb`)**:
  - Native 3D models use glTF 2.0 binary `.glb` embedded via `<am3d:model3d>` (`Add3DModel` in COM).
  - `KHR_materials_unlit` is officially supported to preserve exact UI/baked colors without over-brightening under Office's default 3-point light rig.

---

## 2. Local Empirical Findings (Windows PowerPoint 16.0 Build 20625)

All findings below were verified locally via real PowerPoint COM `CreateVideo` (1080p60) and `VerifySlideShow` playback:

1. **Root Cause of v3.2.0 Crossfade Ghosting**:
   - `v3.2.0` `Stage.live()` pre-rendered 5 differently angled PNGs (`!!strata_0..3::screen`) with different bitmaps and changing `<a:xfrm>` boxes, with zero `<a:scene3d>` metadata. PowerPoint Morph therefore raster-crossfaded between replaced bitmaps, producing dual contours, ghosted text, and double switches at 50% transition progress.
2. **Route A Pure-OOXML `<a:scene3d>` Single-Panel & Flush Multi-Layer (PASSED)**:
   - When consecutive slides reuse the **exact same PNG `sha1`**, **exact same `<a:xfrm>` `(x, y, cx, cy)`**, **`z=0` (no `<a:sp3d z>`)**, and identical `<a:camera prst="perspectiveFront" fov="2700000">` + `<a:lightRig rig="flat" dir="b"/>` + `<a:sp3d prstMaterial="flat"/>`, changing only `<a:rot lat="..." lon="..." rev="..."/>` produces **100% continuous, ghost-free 3D perspective rotation** forward and reverse (`text_sharpness_100_vs_0 = 1.024`, `ratio_lr = 1.2319` at 30° yaw).
   - Pure Python OOXML output matches PowerPoint COM authoring pixel-for-pixel.
3. **COM `ThreeDFormat` Ordering & Axis Mapping**:
   - Setting `PresetMaterial` after `SetPresetCamera` resets PowerPoint's camera to `legacyObliqueTopRight` (orthographic). Always set `PresetMaterial` and `PresetLighting` *before* `SetPresetCamera(48)` (`msoCameraPerspectiveFront`), or author directly in OOXML via `inject_scene3d()`.
   - `ThreeDFormat.RotationX = yaw` maps to DrawingML `lon = (-yaw) % 360 * 60000`; `ThreeDFormat.RotationY = pitch` maps to `lat = pitch % 360 * 60000`.
4. **PowerPoint `<p:pic>` Multi-Layer Z-Explode Limitation (CRITICAL)**:
   - Changing `<a:sp3d z="...">` across slides (e.g., `0 -> 45/80/115 pt`) OR changing `<a:xfrm>` scale `(cx, cy)` on a `<a:scene3d>` picture triggers PowerPoint's Morph engine to **raster-crossfade mid-transition**, reintroducing ghosting on separated layers.
   - Rotating all 4 pre-bled RGBA layers *flush* (`z=0`, identical `<a:xfrm>`) has zero ghosting, while **staggered multi-layer Z-explode in live PPTX requires `video_bridge` (Route C)**.
5. **Route B `.glb` 3D Model (`KHR_materials_unlit` vs Standard PBR)**:
   - Thin 16:9 `.glb` with `KHR_materials_unlit` rotates smoothly in 3D with a real side bevel and zero crossfade, preserving exact dark UI colors. Standard PBR (`roughness=0.92`) washes out dark UI backgrounds into grey under PowerPoint's bright default lighting. Note `Add3DModel` auto-shrinks the viewport unless resized after insert and requires Windows COM.
6. **v3.2.0 Motion QA Blind Spot**:
   - `frame_scan.double_edges()` only compares static pixel positions of `f0` and `f100`. When a bitmap swaps *and* moves simultaneously (as in v3.2.0), `double_edges()` scored `0.094` (passing `< 0.53`). `scripts/strata_qa.py` adds bounding-box-registered superposition & edge-contrast checks plus Tier 1 `MORPH_IMAGE_ASSET_SWAP`.

---

## 3. STRATA KINETIC Architecture & API

### Render Modes (`scripts/strata_native.py`)
- `native_3d`: Pure Python OOXML `<a:scene3d>` rotation Morph with shared image parts and fixed `z=0` (default for `Stage.live()` and Demo A; 100% editable and cross-platform).
- `native_glb`: Windows COM `Add3DModel` thin-slab `.glb` (`KHR_materials_unlit`); automatically downgrades to `native_3d` with an explicit reason when COM is unavailable.
- `video_bridge`: Route C click-triggered 1080p60 bridge clips with `0`-diff static editable start/hold/end slides (`cutIntent="static"`). Never mislabeled as native Morph; recorded explicitly in `strataMeta` (`read_strata_meta(prs)`).
- `continuous_video`: Full 1920×1080 @ 60fps continuous camera render (`strata.mp4` + single-slide `strata.pptx`).

### Unified Spatial Stage, Choreography & Lighting (`scripts/strata_stage.py`)
- `SpatialCamera`: Shared 3D pivot `(800, 450, 0)` and pinhole projection (`fov_deg=38`).
- `choreography` presets: `"pure_rotation"`, `"spatial_explode"` (4-phase forward: 0–15% immediate tilt → 15–65% primary rotation → 65–90% staggered Z-separation → 90–100% settle; reverse retracts layers first then returns flat), `"keynote_showcase"`.
- `surface_style` & `lighting`: `"matte_surface"` (default), `"layered_glass"` (opt-in), `"minimal"`. Setting `lighting=False` disables all diffuse/rim/sheen/shadow effects while keeping 3D geometry intact.

### 10-Check Motion QA (`scripts/strata_qa.py`)
`audit_spatial_transition()` verifies: `crossfade_detection`, `ghosting_detection`, `duplicate_edge_detection`, `hard_cut_detection`, `corner_trajectory_continuity`, `perspective_consistency`, `layer_registration`, `unexpected_opacity_change`, `black_frame_detection`, `start_end_frame_matching`, plus explicit `manual review` items.

### Known Limitations
- Windows PowerPoint Desktop `16.0 Build 20625` is the verified desktop renderer; macOS PowerPoint / Keynote / PowerPoint Online have not been tested in this environment.
- Native `<p:pic>` Morph cannot animate per-layer Z-separation without crossfade ghosting; use `mode="video_bridge"` or `continuous_video` when staggered Z-explode is required.
