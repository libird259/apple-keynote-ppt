# PRISM · 棱镜

Use for software launches, app tours and feature walkthroughs with a sequence of captured states. Start with the action the user takes and end with its visible result. Keep one focal object through each change. For screenshots containing private information, use redacted source captures.

## Build

For a mixed hardware and software presentation, set `product_type="hybrid"` and label each consecutive screenshot `content_kind="interface"`. Use `ui_region` on each capture to identify the same moving control when automatic selection is ambiguous. Leave product photos in their own roles. Inspect the exported midpoints for ghosting when the surrounding screen changes. The video audit checks for a dark flash within a stationary screen even if the rest of the page stays bright.

For a vertical scroll, supply consecutive, opaque captures at the same viewport size. The renderer checks registration and overlap, then moves a native crop on the same strip. Fixed toolbars stay separate. Changed counters, overlays or ambiguous registration can force a fallback. Inspect the originals against the exported endpoints, especially small text, and check the middle for a second copy of the scrolling content. Review `screen_double_contour` separately from `workspace_loss`.

From the skill root, run one of these commands. Windows PowerPoint is required for the optional export and live checks. Video QA needs PyAV or FFmpeg. The sample illustrates a fictional app with original graphics and uses Segoe UI or DejaVu Sans for the demo UI.

```powershell
python examples/prism/build_prism.py --out-dir build/prism --export --check-live
python -m scripts.prism_pipeline my-story/story.json --out-dir build/my-tour
python -m scripts.prism_pipeline my-story/story.json --out-dir build/my-tour --export --check-live
```

Put `story.json` beside the screenshots. Set aside blank space on the capture for any additional text and controls. Omit optional cues if already drawn in the capture. This example uses an empty lower right corner to host an editable button that opens into a sheet.

```json
{
  "goal": "Share a palette",
  "duration_sec": 10,
  "slides": [
    {"image": "gallery.png", "ui_tap": [0.38, 0.44]},
    {"image": "detail.png", "ui_panel": {"id":"share", "label":"Share", "box":[0.72,0.8,0.2,0.1]}},
    {"image": "detail.png", "ui_panel": {"id":"share", "label":"Share as", "rows":["Card","Text"], "box":[0.6,0.48,0.34,0.44]}}
  ]
}
```

## Choose a technique

- The default slide is `SlideInput(title="", content_kind="interface", assets=[path])`. The screenshot fills as much of the canvas as its aspect allows. A title or supporting copy creates a split layout for desktop or phone. Use `product_type="software"` with `DeckBuilder.from_brief` for the same behavior in Python.
- Coordinates are fractions of the original screenshot. Boxes are `[left, top, width, height]`, points are `[x, y]`. Do not include the slide margin.
- For a gallery, map or artwork, try automatic matching first. If the element is small, monochrome or repeated, set `ui_region` on each side. Hints narrow the search. Similar shape and appearance are still required. Ambiguous, flat or unmatched areas retain the ordinary transition. Read `plan.json` for source, target, error, and resolved transition. A stationary match may fade.
- For a plain toolbar, dialog or settings page, give the source and destination `ui_panel` the same ID. Rows turn the control into a menu. Use one short label and at most five short rows. Gradients, transparency and rounded corners are native PowerPoint shapes. There is no live backdrop refraction.
- For a short input, use `"ui_input":{"box":[0.2,0.5,0.6,0.1],"parts":["日落","之后，","天黑","之前"],"color":"FFFFFF"}`. Fragments stay editable. The automatic deck reveals them in sequence when dwell permits. The live and calm decks show the complete input. Use `ui_tap` to show a timed focus ring. Set `min_hold_sec` for reading time.
- Original screenshots remain raster content. Matching uses a bounded color-component search and pixel comparison, without OCR, DOM access or executing the app. A matched tile becomes its own image over a screen layer whose hidden area takes the adjacent color. Inspect patterned backgrounds and transparent edges. An existing whole-image relay takes priority. For dense, changing text use a panel or retain a fade.

## Dense software screens and moving glass

For a release demo, give one user action a visible result before moving to the next. The [Vela example](../examples/prism/build_vela.py) uses a fictional wallpaper editor, a bilingual sidebar, a saturation slider, a switch and a glass export menu. From the skill directory run the following.

```powershell
python examples/prism/build_vela.py --out-dir build/vela --export --check-live --fluid
```

This example needs Windows with Chinese OCR, Microsoft YaHei and PyAV with H.264 encoding. To use your own screenshots on other platforms, embed UI boxes or supply `ui_nodes`. Run `python -m scripts.prism_pipeline my-story/story.json` with the desired flags. Use a local, trusted output directory.

```json
{
  "duration_sec": 7,
  "slides": [
    {"image":"studio.png", "ui_nodes":[{"text":"Marine","box":[0.1,0.39,0.04,0.02]}],
     "ui_lens":{"target":"Marine","scope":[0,0,0.2,1],"jump":2}},
    {"image":"studio.png", "ui_lens":{"kind":"button","label":"Export","box":[0.7,0.7,0.2,0.1],"jump":3}},
    {"image":"studio.png", "ui_pace":0.95,
     "ui_lens":{"kind":"menu","label":"Export as","rows":["Card","Image"],"box":[0.55,0.3,0.35,0.5],"jump":2}}
  ]
}
```

### Locate a target

- `ui_lens` takes one normalized `box` or a text `target` per `interface` slide. For text, specify `scope` to limit the search to a pane. Repeated and missing matches fail with an error. Text matching normalizes whitespace, Unicode width and case. It matches complete adjacent words in a line. Verify exported coordinates in `plan.json`.
- For a known UI layout, pass `ui_nodes` as a list of text and box records on the slide. Without it, local Windows OCR processes the image, retrying a missed scoped target in a zoomed crop. It depends on the installed languages. Small characters, themed fonts and bilingual rows can be missed. When scoped OCR misses a short label, PRISM compares isolated text silhouettes against locally installed fonts. Only a unique close match is accepted. This recovered 晨雾 in the Windows sample. If the font is absent, the result is ambiguous or the contrast is low, provide layout nodes or a box. Use `padding` as horizontal/vertical fractions or left/top/right/bottom fractions to cover the surrounding control.
- `kind` supports `focus` (default), `slider`, `switch`, `button`, `menu` and `toast`. For a slider or switch, reserve a blank horizontal rail in the image and set `value` from 0 to 1. A normalized `readout` box on a slider adds an editable percentage in PowerPoint and a continuously updated percentage in Fluid. Use a short `label` for buttons, menus and toasts. A menu accepts up to five `rows`. Reuse the same `id` (default `primary`) across related controls. The lens takes precedence over photo extraction.
- `jump` links the whole control to a 1-based slide number in the manual and calm copies. The interactions demonstrate captured states. There is no external application or continuously draggable widget. Live COM checks exercise navigation. Validate any custom hyperlinks separately.
- `ui_pace` ranges from 0.5 to 2. Higher is faster. The gesture, movement distance, size ratio and reading weight shape the requested durations. The deck still obeys its total time budget and minimum holds. Inspect the final storyboard for resolved durations.

### Choose playback

PowerPoint stores native controls as separate visual layers, editable labels and internal links. It interpolates between fixed glass poses and a persistent background. When the underlying screenshots depict different geometry, PowerPoint may briefly overlay both states. Inspect the transition strips, especially warnings for double contours or background loss. The image relay tracker and the workspace check cover different cases.

`--fluid` additionally writes `fluid.mp4` at 1080p60, a single-slide embedded `fluid.pptx` and a timestamp-checked frame report. This option requires a full-screen 16:9 lens on each slide with no extra slide copy, taps, panels or input. Use the native versions for editable presentations. The renderer interpolates screen states and recalculates the lens from the current pixels, including edge refraction, tint, blur and directional highlights. It uses a damped response on switches and menus and a smooth acceleration profile on drags. The Fluid video is decoded separately from the native PowerPoint export. It does not acquire a human review status.

## STRATA KINETIC

Use this for a short spatial reveal of a page, workspace or product configurator. See [STRATA KINETIC](./strata_kinetic.md) for the full 3D camera, asymmetric choreography, surface/lighting controls, PowerPoint empirical boundaries, and 10-check Motion QA reference.

Provide a 16:9 PNG and a JSON file with one to eight disjoint foreground rectangles. Boxes are normalized. Height and offset are in 1600 × 900 design units. Place taller layers closer to the viewer. The optional backfill color covers the area exposed behind the lifted plane. Avoid complex underlying patterns or use a different capture. Never include personal information in the input.

```json
{
  "image": "editor.png",
  "duration_sec": 8,
  "layers": [
    {"box":[0.216,0.143,0.762,0.7],"role":"main_canvas","height":158,"offset":[35,-7]},
    {"box":[0.0175,0.138,0.1825,0.645],"role":"navigation_sidebar","height":264,"offset":[-9,-7]},
    {"box":[0.204,0.864,0.77,0.1],"role":"floating_controls","height":315,"offset":[-14,90]}
  ]
}
```

```powershell
python -m scripts.prism_depth depth.json --preview --out-dir build/check
python -m scripts.prism_depth depth.json --out-dir build/strata --live-mode native_3d --choreography spatial_explode
```

Use a fresh output directory. Inspect the three preview PNGs for clipped edges, occluded labels and empty seams. For the bundled demo use `python examples/prism/build_vela.py --fluid --depth`. The standalone camera takes 4–30 seconds of presentation time. Rendering requires PyAV with H.264 support.

- `strata-live.pptx` defaults to `native_3d` (pure-OOXML `<a:scene3d>` rotation Morph with shared image parts and fixed `z=0`, eliminating bitmap-swap crossfade ghosting). Pass `--live-mode video_bridge` when staggered multi-layer Z-separation is needed in a click-driven live deck (explicitly tagged `video_bridge` in `strataMeta`, never labeled as native Morph). Pass `--live-mode native_glb` on Windows COM for a thin-slab `KHR_materials_unlit` 3D model.
- `strata.mp4` and the single-slide `strata.pptx` use a continuous unified 3D camera (`SpatialStage`) with shared pivot, asymmetric easing, staggered depth, matte/edge/shadow lighting (ablatable via `--no-lighting`), and perspective projection. Run `scripts.strata_qa.audit_spatial_transition` separately on the decoded movie.
- The slider audit records decoded fill positions in `slider_progress`. Only an ordered moving boundary can clear the low-global-motion warning. Static cuts and uniform dissolves still require review.

## Inspect the result

Every run prints a directory name. Open `prism-live.pptx` for manual paging, `prism-calm.pptx` for reduced motion and `prism.pptx` for timed playback. Both manual copies are checked for timers and build sequences. The calm copy is checked for Morph. `--check-live` exercises the live copy in PowerPoint. `--export` produces PNGs, a PowerPoint MP4 and a three-tier report. Inspect the actual encoded frame rate.

- Read `qa/qa_report.md`, then inspect `qa/motion_strips` and play the MP4. `NEEDS_VISUAL_REVIEW` remains until reviewed. No export means partial verification.
- The video audit searches along the saved path for the moving image at 25%, 50% and 75% of the detected transition. It compares the interior to decoded reference poses. A large mismatch flags `PRISM_SUBJECT_DRIFT` for inspection. This heuristic can miss fast artifacts or misread occlusion. It does not score the design or validate text-only menus.
- Story, image and script hashes identify reusable builds. Output hashes are verified on cache hits. `--refresh` forces a new directory, useful after Office, font or environment changes. A cache hit reuses previous evidence. Keep the build directory trusted and local.

## Design sources

- [WWDC23 · Principles of spatial design](https://developer.apple.com/videos/play/wwdc2023/10072/) informed the lighting and depth cues. [Microsoft · Parallax](https://learn.microsoft.com/en-us/windows/apps/develop/motion/parallax) informed the relative movement of foreground and background.
- [WWDC24 · Create custom visual effects with SwiftUI](https://developer.apple.com/videos/play/wwdc2024/10151/) and [WWDC23 · Animate with springs](https://developer.apple.com/videos/play/wwdc2023/10158/) informed the continuous camera and control settling curves.

- [WWDC24 · Enhance your UI animations and transitions](https://developer.apple.com/videos/play/wwdc2024/10145/) informed the gallery-to-detail move.
- [WWDC25 · Meet Liquid Glass](https://developer.apple.com/videos/play/wwdc2025/219/) and [Build a SwiftUI app with the new design](https://developer.apple.com/videos/play/wwdc2025/323/) informed the control-to-sheet relationship.
- [WWDC23 · Wind your way through advanced animations in SwiftUI](https://developer.apple.com/videos/play/wwdc2023/10157/) informed the staged text cues. PowerPoint controls the actual interpolation.
- [Microsoft · Morph transition tips and tricks](https://support.microsoft.com/en-us/powerpoint/morph-transition-tips-and-tricks) documents object matching with double exclamation marks.
