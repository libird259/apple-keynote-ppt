# NOCTURNE · 夜航

Use this camera move for an upright, compact product with side detail and a
top surface worth showing. A flat screen or a front-facing label usually reads
better with a native [picture handoff](./art_direction.md). Do not substitute
the example model for user artwork.

## Pick a shot

Pass `mode="dolly"` to `render_studio_shot`. Omit `shot` for the existing
classic camera. The named shots share the same underlying trajectory.

| Shot | Best use | Portion of the move |
|---|---|---|
| `nocturne` · 夜航 | One continuous product introduction, from rim to title | 0–100% |
| `umbra` · 暗面 | Open on a low, raking view of the sidewall | 0–30% |
| `zenith` · 天顶 | Lift toward a control, dial or detail on top | 30–63% |
| `afterglow` · 余晖 | Ease back into a wide product view and leave room for a title | 63–100% |

Choose `copy_side="left"` or `"right"` for the final title. Use `"none"` for
a centered shot without a title. Independent excerpts rescale time to their own
frame counts. For continuous velocity use the full move, then trim once.
Avoid concatenating three clips with duplicated boundary poses.

## Render, review and insert

Use a separate directory per shot. A quick proof checks framing only.
Short proofs use a shorter shutter to keep the sparse samples readable.
Review normal-speed output before claiming smooth motion.

```python
from pathlib import Path
from scripts import DeckBuilder
from scripts.blender_renderer import render_studio_shot

model = Path("assets/orbit/product.glb")  # bundled demonstration model
options = dict(mode="dolly", shot="nocturne", engine="CYCLES",
               copy_side="left", lens_mm=55, fps=60)
render_studio_shot(model, "build/proof", width=640, height=360,
                   samples=6, motion_frames=13, **options)
render_studio_shot(model, "build/night", width=1920, height=1080,
                   samples=24, motion_frames=240, **options)
deck = DeckBuilder("Product introduction", bg="04070C")
movie, title = deck.studio_reveal("build/night", "夜航\nNOCTURNE", auto_advance=True)
deck.save("build/reveal.pptx")
```

- Keep the manifest, PNG sequence and H.264 MP4 together. FFmpeg creates the
  video. PyAV or FFmpeg with FFprobe reads the decoded frames. The helper checks
  frame count, cadence and three poses. Inspect the remaining frames visually.
- Only `nocturne` and `afterglow` finish with a title area. The slide uses the
  exact final PNG and one or two native editable title lines. Check contrast
  against the actual artwork. Dark stage reflections vary by model.
- Video starts on entry. The default leaves slide changes to the presenter and shows the editable title directly over the last pose without a build, so Previous can return directly to the movie.
  With `auto_advance=True` dwell comes from the manifest frame count and fps.
  Title dwell defaults to 2600 ms. With `DeckBuilder(reduced_motion=True)`,
  only the final still and static text are inserted. The return value is
  `(None, title_slide)` in that case.
- For the reproducible example, run
  `python examples/directed/build_nocturne.py --studio build/night`. On Windows,
  add `--export` for an Office recording. This is a manually composed example.
  Verify the actual movie boundary per [motion review](./motion_review.md).
  An estimated dwell time cannot identify a decoded frame on its own.
- Tall, asymmetrical and deeply recessed products may need a custom camera.
  Check the first view, screen reflection, title clearance and end pose before
  committing to a long render. A changed rig or option requires a fresh folder.

## Design references

Apple describes the use of moving camera rigs in the [Scary Fast production
notes](https://www.apple.com/newsroom/2023/10/behind-the-scenes-at-scary-fast-apples-keynote-event-shot-on-iphone/).
Our camera path and timing are original. The decision to keep the last product
pose visible through the title draws on the continuity principle in
[WWDC24’s zoom transition session](https://developer.apple.com/videos/play/wwdc2024/10145/).

The rig uses separate cool and warm reflections to describe the edges of metal.
The approach draws on [broncolor’s watch lighting study](https://broncolor.swiss/news/watch-it)
and Blender’s [area light controls](https://docs.blender.org/manual/en/4.4/render/lights/light_object.html).
For adjustments see Blender’s [camera guide](https://docs.blender.org/manual/en/latest/render/cameras.html)
and [shutter settings](https://docs.blender.org/manual/en/latest/render/cycles/render_settings/motion_blur.html).
For playback see [PowerPoint autoplay](https://support.microsoft.com/en-us/powerpoint/play-a-video-automatically-in-a-slide-show).
