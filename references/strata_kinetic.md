# STRATA KINETIC

## Choose the playback format

| Need | Mode | What stays editable |
| --- | --- | --- |
| Click through a turn and back | `native_3d`, `pure_rotation` | One panel picture with `single_panel=True`, otherwise flush picture layers |
| Five manual poses | `native_3d`, `spatial_explode` | Background and picture layers. Layers turn together at zero spacing. |
| Lift the sidebar and controls separately | `video_bridge` | One picture per hold on slides 1, 3 and 5. Slides 2 and 4 are timed movies. |
| Continuous spatial film | `strata.mp4` and `strata.pptx` | One embedded movie in the PPTX |
| Experimental textured model | `native_glb` | Windows desktop PowerPoint model. Check the result on the presentation machine. |

The screenshot's text and controls are pixels. Keep the original UI file for content edits. On the bridge deck, advance from slide 1 or 3 and allow the video to finish. Going backwards can replay a clip. Use the native deck when the presenter needs unrestricted navigation.

## Generate and check

Start with the [manifest and CLI](./prism.md#strata-kinetic). The default live mode is `native_3d`. Explicit CLI flags override the manifest. With `auto`, multi-layer reveals select video bridging. A full build also renders the continuous video, so install the video extra. For just the native file use the Python API.

```python
import json
from pathlib import Path
from PIL import Image
from scripts.prism_depth import Stage

manifest = Path("depth.json")
cfg = json.loads(manifest.read_text(encoding="utf-8"))
with Image.open(manifest.parent / cfg["image"]) as image:
    stage = Stage(image, cfg["layers"], choreography="pure_rotation")
assert stage.verify_zero_depth_registration()["exact_match"]
stage.live("rotation.pptx", single_panel=True)
```

Use `spatial_explode` for rotation followed by depth separation and retraction. Use `keynote_showcase` for an extended orbit. Moving controls require a `frame_provider(t, interaction)` returning a distinct image for each changed state. A static screenshot supplies no interaction. Preview large heights and offsets before rendering. Use `lighting=False` to inspect geometry alone or select `matte_surface`, `minimal` or `layered_glass` for the film.

## Why the turn works

In 3.2.0 each pose replaced the bitmap. The Windows PowerPoint export showed two switches and doubled text during the first transition. Keep the same image bytes, crop, bounds, lighting and material. Animate only the camera angles under `a:scene3d`. The shared picture canvas keeps every layer on the same pivot. In local experiments, changing picture depth or scaling the bounds during the turn could restore blending. Use the film for independent depth motion.

Windows PowerPoint desktop was tested for native and bridge playback. Other players may use a fallback transition. GLB authoring requires COM and may fall back to native pictures when COM is unavailable. Inspect `render_mode` in the return value. `continuous_video` labels the separate film and is not a live mode.

## Review rendered motion

Run `audit_spatial_transition(path, window=(first, last))` from `scripts.strata_qa` with inclusive decoded frame indices for each turn. Without a range it examines the first detected motion interval. For a bridge check both embedded movies and inspect entry and exit frames in the actual export.

- The audit samples seven poses, estimates foreground motion, tests blends and ghost edges, and checks brightness, cuts and perspective. Its bounding box is a proxy for corner motion. Inspect the actual edges at full size.
- Supply `reference_bg` for complex backgrounds, `reference_flat` for registration and both `start_ref` and `end_ref` for pose matching. Missing references are listed in `unverified_checks`. A pass covers only the checks run.
- Review the continuity report's optional `advisories` when four successive handoffs share one motion pattern or at least five timed handoffs span 80 ms or less. Preserve deliberate rhythmic repetition.

## Design references

Apple's [Principles of spatial design](https://developer.apple.com/videos/play/wwdc2023/10072/) informed the use of depth and occlusion. Microsoft's [Morph rotation example](https://support.microsoft.com/en-us/powerpoint/morph-transition-tips-and-tricks) informed the single-object turn. The bitmap, timing and layer choices above describe this implementation.
