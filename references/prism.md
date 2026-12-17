# PRISM · 棱镜

Use for software launches, app tours and feature walkthroughs with a sequence of captured states. Start with the action the user takes and end with its visible result. Keep one focal object through each change. For screenshots containing private information, use redacted source captures.

## Build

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

## Inspect the result

Every run prints a directory name. Open `prism-live.pptx` for manual paging, `prism-calm.pptx` for reduced motion and `prism.pptx` for timed playback. Both manual copies are checked for timers and build sequences. The calm copy is checked for Morph. `--check-live` exercises the live copy in PowerPoint. `--export` produces PNGs, a PowerPoint MP4 and a three-tier report. Inspect the actual encoded frame rate.

- Read `qa/qa_report.md`, then inspect `qa/motion_strips` and play the MP4. `NEEDS_VISUAL_REVIEW` remains until reviewed. No export means partial verification.
- The video audit searches along the saved path for the moving image at 25%, 50% and 75% of the detected transition. It compares the interior to decoded reference poses. A large mismatch flags `PRISM_SUBJECT_DRIFT` for inspection. This heuristic can miss fast artifacts or misread occlusion. It does not score the design or validate text-only menus.
- Story, image and script hashes identify reusable builds. Output hashes are verified on cache hits. `--refresh` forces a new directory, useful after Office, font or environment changes. A cache hit reuses previous evidence. Keep the build directory trusted and local.

## Design sources

- [WWDC24 · Enhance your UI animations and transitions](https://developer.apple.com/videos/play/wwdc2024/10145/) informed the gallery-to-detail move.
- [WWDC25 · Meet Liquid Glass](https://developer.apple.com/videos/play/wwdc2025/219/) and [Build a SwiftUI app with the new design](https://developer.apple.com/videos/play/wwdc2025/323/) informed the control-to-sheet relationship.
- [WWDC23 · Wind your way through advanced animations in SwiftUI](https://developer.apple.com/videos/play/wwdc2023/10157/) informed the staged text cues. PowerPoint controls the actual interpolation.
- [Microsoft · Morph transition tips and tricks](https://support.microsoft.com/en-us/powerpoint/morph-transition-tips-and-tricks) documents object matching with double exclamation marks.
