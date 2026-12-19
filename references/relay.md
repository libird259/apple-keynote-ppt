# RELAY · v3.3.0

Choose the object the audience should follow. Give it one stable name and a meaningful local anchor. Track the feature inside the picture, including crop and tilt. These are design coordinates. The toolkit does not measure eye movements.

## Start with a brief

Use a single source image per slide and an optional title. The following uses a bundled board image. Run from the skill root.

```python
from scripts import DeckBuilder, PresentationBrief, SlideInput, verify_saved_relay_pptx

image = "assets/assembly/pcb_m1_chip.png"
stops = [(0.10, 0.28, 0.30, 0.40), (0.55, 0.28, 0.30, 0.40)]
brief = PresentationBrief("Board inspection", slides_input=[
    SlideInput("Inspect the board", assets=[image], relay_scan=box) for box in stops
])
deck = DeckBuilder.from_brief(brief)
deck.save("scan.pptx")
print(deck.direction_plan.storyboard[0].to_dict())
print(verify_saved_relay_pptx("scan.pptx")["transitions"])
```

- **Optical Scan** takes normalized `(left, top, width, height)` inside the image. Match the physical width and height for a circle. Use `add_optical_scan_slide` for explicit dim and bright layers or a rectangular window. Keep the layers registered. Check fixed landmarks throughout the move.
- **Native turn** uses `relay_turn=(yaw, pitch)` in degrees in place of `relay_scan`. Try `(0, 0)` and `(26, 8)` with the same picture. Keep its bounds fixed. This rotates a flat picture in perspective. For separated layers see [STRATA KINETIC](./strata_kinetic.md).
- **Canvas Glide** uses `add_canvas_glide_chapter` with 2–6 stops on one source. The default gate adds aspect-aware overscan for up to 4° of tilt. Set `at_rest=True` to level the image for reading. Check the corners yourself when providing a custom gate.
- **Type Relay** uses `apply_type_relay` on two slides. Morph text matching affects the entire destination slide. Use `byObject` for a reading such as 21.4 dBA. Only try `byChar` for short related words. Inspect repeated letters, CJK, line breaks, units and all other captions at the midpoint.
- **Secondary motion** can follow with `apply_relay_entrance`. Start with 12–24 px at 1080p and 0–60 ms delay. Test `scale_cue=0.98` only on larger cards. Keep sheen optional. A static halo can travel between slides and stays still during narration.

## Build and check

Install the matching examples archive to run the demo commands below. For a user
deck, start with the [unified QA runner](./quality_standards.md). It measures the
motion windows of native all-Morph decks during video inspection. Use the
standalone helpers for calibration or detailed diagnostics.

```powershell
python examples/motion_showcase/build_motion_showcase.py --relay --no-blender --no-com --out-dir build/relay
python examples/relay/build_relay_demos.py --no-blender --out-dir build/330-review/candidate --proof-dir build/330-review/proof
```

The first command writes four native decks using bundled images. The second requests Windows PowerPoint exports and slideshow checks when available. Add `--reduced-motion` for calm copies. Keep output folders separate. A missing COM report means playback remains unverified.

1. Run `verify_saved_relay_pptx` and inspect actual crops, source hashes, camera angles and rejected actors. Check that each measurement is editable and disappears from the source when it moves. Ghost labels baked into bitmaps need a visual or region-specific check.
2. Use `audit_continuity` with the showcase profile for the full 20 slides and the standard profile for short chapters. Review local repetition advisories separately. A moving glow alone cannot establish continuity.
3. Run `scripts.relay_qa.check_live_deck_click_discipline` on manual decks. Check the click sequence, reverse and jump in Slide Show. An immediate second input may finish the current move. A reverse command after 120 ms sometimes stayed on page 2 of a two-page sample.
4. Compare `measure_all_transitions_pts` with the actual PowerPoint export. The detector groups local and full-frame motion by timestamp. Missing or extra windows fail verification. Equal counts alone cannot establish slide identity. Inspect first, middle and final frames of every transition, especially subtle camera turns. Static PNGs cannot establish motion quality.
5. For extended tests with PyAV and desktop PowerPoint, run the [scan calibration](../examples/relay/run_p1_calibration.py), [optical experiments](../examples/relay/run_p2_experiments.py), the second command above and the [proof builder](../examples/relay/build_p4_proof_pack.py). An optional older baseline pair is used only for comparison. The synthetic rotation control tests the detector separately from PowerPoint playback.

## Scope

The sample decks were checked on Windows desktop PowerPoint. macOS, PowerPoint for the web, Apple Keynote and LibreOffice were not tested. Native pictures and text remain separate objects. A bitmap's internal UI is still a bitmap. Rack focus can leave a double contour and the mechanical iris can show seams. Both remain experimental and are excluded from default routing.
