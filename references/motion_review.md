# Playback, handoffs and review

## Rebuild the 23-slide Sona Dial launch

Download [sona-media.zip](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.0/sona-media.zip) alongside the checkout. The media pack contains the plates, a silent studio insert, a music bed and three listening cues. The example is a custom composition built with DeckBuilder. For an automatic sequence, see the [six-view regression](../tests/test_motion_v31.py).

```powershell
python -m pip install -e ".[video]"
Expand-Archive -LiteralPath sona-media.zip -DestinationPath build/sona-media
python examples/sona/build_sona.py --media-dir build/sona-media --out-dir build/sona
```

Open `Sona-Dial-Live.pptx` for manual navigation or `Sona-Dial.pptx` for automatic playback with music. The live edition keeps listening cues and speaker notes. Play from slide 1 with timings and animations enabled. The optional Windows export needs desktop PowerPoint, PowerShell, FFmpeg and FFprobe.

```powershell
python examples/sona/build_sona.py --media-dir build/sona-media --out-dir build/sona --export --verify
python examples/motion_showcase/master_graphite.py build/sona/office.mp4 build/sona/film.mp4 --insert build/sona-media/stage31/dolly.mp4
```

The master follows the recording timestamps on a 60 fps clock. It matches several poses from one distinctive, silent 1080p60 insert, copies the presentation audio, and checks decoded frames before replacing the output. Keep the raw recording. If the match is ambiguous, inspect the source and timestamps. The `first` and `end` values are zero-based, with `end` excluded. Check the incoming slide at that frame before supplying it to QA.

The optional [Blender source](../examples/sona/render_studio.py) uses the original procedural dial. Run in a fresh background process. The proof renders three poses. The other modes are `plates` for the separated layers and `frames` for the numbered PNG sequence. Use a fresh directory if the camera or lighting changes. The renderer reuses existing frame files. Keep a black backdrop when encoding the movie, then extract its decoded first and last frames as opaque PNGs.

```powershell
blender --factory-startup -b --python-exit-code 1 --python examples/sona/render_studio.py -- build/proof proof
```

## Audit a recording

The example below applies only to the [published timed deck](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.0/sona.pptx) and its [published film](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.0/sona.mp4).

```powershell
python -m scripts.qa_runner sona.pptx --mp4 sona.mp4 --out-dir review --continuity-profile standard --movie-boundary 6 1597
```

Add `--png-dir` with a matching PowerPoint slide export for static review. A missing tier gives a partial result. Read `qa_report.json` and inspect the strips even when the CLI exits successfully. A recorded handoff uses a one-based incoming slide and its zero-based first frame. The comparison checks the embedded tail, preceding frame and incoming frame at 320 × 180. Both the global RGB difference and the maximum local tile difference must stay within limits. A missing index, flat tail or missing PyAV leaves the handoff unverified. A matching still by itself cannot identify the right frame in a long static hold.

- Use `SlideInput(min_hold_sec=8.25)` to reserve a listening window. An impossible total raises an error. The legacy reading-time metric sums scheduled content holds, which can include audio. It is null if a content slide relies on a click. Use the recording for elapsed time.
- Preserve a shared actor across moving poses. A timer, missing transition or direct cut counts as a direct entry. For a deliberate cut, call `mark_cut_intent(slide, "user")`. Use `None` to remove the declaration.
- The trajectory check interpolates bounding boxes at common progress. It assumes shared easing. Translucent regions, rotations, occlusion order and custom delays require visual review. Ordered rows can separate. A thin `!!playhead::sample` may sweep aligned `!!sample000` bars. Independent labels still count.
- Motion review scans consecutive frames for a local loss and recovery, then decodes selected keyframes for strips and contour checks. Inspect the reported regions. A flash, dissolve or artistic double exposure can resemble a defect. Use `run_qa(..., export_clips=True)` for local clips.
- The strict showcase profile targets a long choreography demonstration. Use the standard profile for ordinary talks, short sequences and reduced motion. Review the live copy separately because an exported film cannot certify click behavior.

## Per-Boundary & Mixed-Deck Motion Audit

- `audit_structure` emits `boundary_audit` classifying every transition boundary (`morph_subject`, `morph_crop`, `morph_dual_picture`, `morph_text_only_over_image_change`, `morph_decor_only`, `fade_page`, `fade_reduced_motion`, `static_cut`) and flags `DECOR_ONLY_MORPH` when a Morph matches only thin decorative rules or chrome.
- On mixed decks (both Morph and Fade boundaries, no movies or bridges), `audit_motion` still measures per-boundary motion windows, midpoint foreground area, double contours, black frames, and single-frame jumps; `qa_runner` reports the `relay` specialist honestly as `PARTIAL` rather than claiming all-Morph `PASS`.
- Tail deceleration (`FINAL_POSITION_MICRO_SHIFT`, threshold `12.0`) is reported separately from isolated single-frame spikes/rebounds (`SINGLE_FRAME_JUMP_DETECTED`), with `tail_mad_trace`, `tail_pts_trace`, `tail_deceleration_smooth`, and `single_frame_jump_frames` preserved on every timeline entry.

