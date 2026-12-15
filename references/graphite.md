# Graphite motion guide

Use one coherent light setup for a product sequence. The sample uses a cool rim, a narrow warm reflection, swept impeller blades and a brushed machined shoulder. Choose a different material and palette when the product calls for it.

## Build and present

Run from the repository root. Every required asset ships with the skill. Blender is only used to regenerate the assets.

```bash
python examples/motion_showcase/build_graphite.py
python examples/motion_showcase/build_graphite.py --native-only
python examples/motion_showcase/build_graphite.py --reduced
```

Append `--export` on Windows with PowerPoint to render slides and MP4. Outputs are written to `build/graphite`.

| File | Playback |
|---|---|
| graphite.pptx | 7 slides. Five editable poses, a four-second 60 fps embedded camera shot, a closing title aligned to its final frame. Slide 6 advances automatically. |
| graphite_native.pptx | 6 slides. Editable pictures and text, native Morph and fades. No movie or automatic slide. Recommended for live speaking. |
| graphite_reduced.pptx | 6 slides. Short dissolves, no movie, zoom, or text builds. |

PowerPoint may skip or repeat movie frames when exporting. Check the embedded clip separately from the slide recording. The static structure review flags overlaps among transparent layers and the parts that enter from outside the frame. All three variants keep the review status. Only the first four transitions are continuous part handoffs. The edit into the macro film and the closing hold have distinct roles.

## Restore the original shot in a viewing copy

Run these commands with FFmpeg and FFprobe on PATH. The optional second step expects this exact seven-slide, silent Graphite example. It checks the shot location against the source, keeps the native slide frames, and replaces the embedded movie interval with all 240 source frames. A 62.5 fps export plays slightly longer at 60 fps. The PPTX keeps its original timing.

```bash
python examples/motion_showcase/build_graphite.py --export
python examples/motion_showcase/master_graphite.py build/graphite/graphite.mp4 build/graphite/master.mp4
```

The release calls this viewing copy `graphite.mp4`. The original shot is `arc60.mp4`. Check playback on the presentation computer. Its hardware decoder and PowerPoint version can affect timing.

## Use a product photo

```python
from scripts import DeckBuilder
from scripts.product_stage import GRAPHITE

deck = DeckBuilder(allow_bridge_slides=False)
deck.sequence(scenes=[
    {"actor": "unit", "artwork": GRAPHITE / "land.png"},
    {"actor": "unit", "effect": "infinite_push_in", "duration_ms": 1150},
    {"actor": "unit", "effect": "infinite_pull_out", "duration_ms": 930},
])
deck.save("camera.pptx")
```

Replace the demo path with a local PNG or JPEG. `deck.transition(effect="accordion_reveal", actor="unit", artwork=path)` uses ten editable crops of one embedded picture. Passing artwork without titles suppresses the gallery title and footer. Use the same actor ID across a matched pair. A new destination artwork overrides the previous image. Supply a new image after leaving the picture effects.

Supported picture effects are `infinite_push_in`, `infinite_pull_out`, `continuous_horizontal_pan`, `continuous_vertical_scroll`, `diagonal_camera_travel`, `multi_layer_parallax`, `portal_zoom`, `split_gate`, `accordion_reveal`, and `shape_mask_expansion`. The split gate reveals a stationary image behind two departing shutters. Audit treats that as a reveal, without awarding a continuous subject match.

## Use six registered renders

Call `product_pose(deck, slide, pose, actor="unit", plates=directory)` from `scripts.product_stage` for each of `hero`, `spread`, `impeller`, `heat_sink`, `return`. Pair it with `stage_transition(deck, slide, pose, text=[headline, caption])`. The text follows the main move in a short stagger. The plate names are `plate_foot.png`, `plate_board.png`, `plate_copper.png`, `plate_rotor.png`, `plate_grille.png` and `plate_dial.png`. Each must be a transparent 4:3 PNG under one orthographic camera with identical framing. Keep the empty margins. Custom geometries can use `scripts.assembly.add_assembly` with a dictionary of centre x, centre y and width in inches.

## Rebuild the demonstration assets

These are the settings used with Blender 4.5, Cycles and OptiX. Frames are numbered 000 through 239. Copy the six plates and plate_whole.png into `assets/graphite`, the first and last frames as `lead.png` and `land.png`, and the encoded video as `arc.mp4`. Keep all three movie assets from the same render.

```bash
python examples/motion_showcase/build_aerocore_3d.py --prepare-textures --out-dir build/studio
blender -b --factory-startup --python-exit-code 1 -P examples/motion_showcase/studio.py -- --mode plates --out build/studio --width 1920 --samples 56
blender -b --factory-startup --python-exit-code 1 -P examples/motion_showcase/studio.py -- --mode arc --out build/studio --width 1920 --samples 24
ffmpeg -framerate 60 -i build/studio/arc_%03d.png -frames:v 240 -vf "scale=out_color_matrix=bt709,format=yuv420p" -color_primaries bt709 -color_trc bt709 -colorspace bt709 -c:v libx264 -preset fast -crf 15 -movflags +faststart build/studio/arc.mp4
```
