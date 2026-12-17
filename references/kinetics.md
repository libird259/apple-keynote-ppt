# Editable motion and a studio insert

[Build the deck](../examples/directed/build_sona.py) · [Generate the model](../examples/directed/sona_model.py) · [Download Sona](https://github.com/libird259/apple-keynote-ppt/releases/tag/v3.0.0)

## Pick the shortest path

Use a title build to introduce one idea. Keep the title readable after its final letter settles. A dense chart needs time for reading.

```python
from scripts import DeckBuilder, PresentationBrief, SlideInput

brief = PresentationBrief("Sona Dial", duration_min=0.12, slides_input=[
    SlideInput("听见每一拍", text_motion="tracking"),
    SlideInput("轻轻一转\n对准节拍", text_motion="spring"),
    SlideInput("Sona Dial", must_be_static=True),
])
deck = DeckBuilder.from_brief(brief, auto_advance=True)
deck.save("titles.pptx")
```

`text_motion` is opt-in on title-only pages. Use `cascade` for lines of mixed text, `spring` for a single damped settle, or `tracking` for one line of up to 12 full-width letters or numbers. Mixed scripts, emoji and punctuation should remain intact in a line. The director suppresses builds on static or reduced-motion pages and when a timed hold is too short. Read the resolved choice in `deck.direction_plan.to_dict()["slides"]`.

For direct composition call `deck.kinetic_title(page, ["Sona", "Dial"], style="cascade", accent="FF933C")`. All text remains editable. The easing keys use a quintic minimum-jerk curve or a damped oscillator sampled at 25 positions. Office interpolates linearly between the keys.

## Follow a subject

Place the marker at its **final** left edge in inches. Supply previous positions and one duration per leg. Marks change color as the center of the playhead crosses them. They stay editable. Use a fresh slide with no existing builds.

```python
from scripts import DeckBuilder
from scripts.morph_engine import set_slide_dwell

d = DeckBuilder()
page = d.new_slide()
bars = [d.rect(page, x, 3, .06, 1.5, fill="939393") for x in range(2, 12)]
head = d.rect(page, 12, 2, .06, 3.5, fill="FF933C")
d.sweep(page, head, [1, 6.5], [900, 900], highlights=bars)
set_slide_dwell(page, 2200)
d.save("sweep.pptx")
```

For a background change, place the same `!!playhead` object at different x coordinates on three or more consecutive slides. Preserve dimensions, vertical position, rotation and appearance. Use `d.carry_across(pages, "playhead", [900, 900])`. Set the first page dwell separately or start it by click. The remaining pages advance automatically. Each join uses a shared cubic tangent and reversals settle to rest. Physical cuts can still pause in Office. Prefer `sweep` on a fixed background.

```console
python examples/directed/build_sona.py --out-dir build/native --export
python examples/directed/build_sona.py --relay --out-dir build/relay --export
python -m scripts.audit_sweep build/native/sona-native-office.mp4
```

Omit `--export` on machines without Windows desktop PowerPoint. The optional audit requires PyAV or FFmpeg. It tracks one tall, narrow marker by RGB at 480 px width. Use `--color FF933C --start 116 --stop 246` to isolate a particular pass. Bounds are zero-based with an exclusive end. Repeated positions or reversals in the middle 80% of travel return a nonzero exit. Small movements can quantize to one pixel. Inspect the source frames before attributing a pause to the slide. The three-page Sona comparison showed two repeated positions at the cut on our Office export.

## Photograph your own model

Use a static, upright model with its materials and textures embedded. The dolly frames the combined mesh bounds. Its path parameter accelerates over the first 24% and brakes over the final 24% with cosine ramps. Screen speed still varies with perspective. Inspect the initial macro, focus pull and final framing before a full run, especially for a tall or recessed subject. Use separate directories for tests and production. The original Sona demo is a fictional product. Its amber waveform is decorative.

Run from the repository root with Blender 4.5 on PATH or substitute its full executable path. Skip the model generator to supply your own GLB.

```console
blender --background --factory-startup --python-exit-code 1 --python examples/directed/sona_model.py -- build/dial.glb
```

```python
from scripts.blender_renderer import render_studio_shot

options = dict(mode="dolly", engine="CYCLES", lens_mm=75, fps=60)
render_studio_shot("build/dial.glb", "build/proof", width=640, height=360,
                   motion_frames=7, samples=4, **options)
shot = render_studio_shot("build/dial.glb", "build/studio", width=1920, height=1080,
                          motion_frames=240, samples=20, **options)
print(shot.motion_mp4)
```

Install FFmpeg for the MP4. Keep the PNGs for the poster and final page. To continue an interrupted self-contained GLB job repeat the same call with `resume=True`. The renderer checks a fingerprint of the GLB, worker, rig and options and verifies existing PNGs. Keep the same Blender build and hardware for matching output. Adjust `timeout_sec` for a slower host. The slide remains native except for the embedded video and closing photograph.

```console
python examples/directed/build_sona.py --studio build/studio --out-dir build/film --export
python examples/motion_showcase/master_graphite.py build/film/sona-office.mp4 build/film/sona.mp4 --insert build/studio/dolly.mp4
```

Use FFmpeg and FFprobe with a 1080p presentation and one matching silent 1080p60 insert. The master follows the Office timestamps, restores the original frames and copies the presentation audio. Ambiguous matches stop the export. Keep the raw recording for playback checks. See [motion review](./motion_review.md).
