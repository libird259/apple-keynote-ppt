---
name: apple-keynote-ppt
description: >-
  Create, edit or audit editable PowerPoint (.pptx) presentations with Apple
  Keynote-style storytelling and continuous subject motion. Use for launches,
  software walkthroughs, pitches, technical talks, academic defenses or
  transition repairs. Preserve the user's template and requested motion level.
  适用于苹果发布会风格 PPT、软件演示、答辩、已有演示文稿的转场优化和质量检查。
license: MIT
metadata:
  version: "3.5.0"
  compatibility: "Codex, Claude Code, Antigravity; Python >= 3.10"
---

# Apple Keynote PPT

Keep text and data editable. Preserve supplied facts, units, images and citations.
Label demo data. Save to a new path and deliver only the requested editions.
Run Python from the skill root. If multiple copies exist, check `scripts.__file__`.

## Choose one starting point

| User intent | Start here | Next decision |
|---|---|---|
| New talk, report or launch | Build a `PresentationBrief` with one `SlideInput` per page. Use `DeckBuilder.from_brief(brief)`. | With only a topic, use `ArtDirector().design(brief)` for an outline. Obtain the facts before rendering. [Story and layout](./references/art_direction.md) |
| Software walkthrough | Set `product_type="software"` and use `content_kind="interface"` with one screenshot per state. | Name the shared region or panel, vary `ui_pace` by gesture and check the workspace stays legible. [UI guide](./references/prism.md) |
| Existing deck or partial edit | Open `DeckBuilder.from_existing(path)`. Modify only requested slides and set transitions on incoming slides. | Check both boundaries of the edited range. For a timed source, see the live conversion below. [Continuity](./references/motion_continuity.md) |
| Defense, research report or competition | Use `occasion="academic_defense"` for a defense or `product_type="research"` for a report. | Check the [heading handoffs and panel pans](./references/art_direction.md#report-motion). Set `reduced_motion=True` for quiet fades. |

For an audit alone, skip generation and go straight to verification.

For text-only talks, use the default brief. Keep real step markers in the input,
leave parallel items unnumbered and verify the visible hierarchy at thumbnail size.
For reports, keep quantities with their units and roles. Put values in `metrics`,
label/value pairs in `specs` and rows including the header in `table`. Separate
tables from images, chart series and animated titles. Split overcrowded tables.
Check each boundary in playback, including any fades and partial video coverage.

## Build and deliver

1. **Pick playback first.** A live talk needs free paging. Set
   `allow_bridge_slides=False` on the brief and keep `auto_advance=False`.
   For a timed source use `save_live_copy(source, output)` from
   `scripts.continuity_engine`. Check timers, extra clicks and media triggers.
   For a recording, save a separate `auto_advance=True` build and check dwell times.
2. **Plan the story.** Give each slide one takeaway and a clear focal point.
   Vary layouts, reserve the accent for the takeaway and allow reading time for data.
   Preserve original wording. When a passage cannot fit at 12 pt, split it at a
   meaningful boundary if the page count permits. Report unresolved overflow.
3. **Connect adjacent pages.** Follow one visible subject across each change.
   Reuse the same image path or the same metric label, value and unit. For
   distinct product photos, use an explicit `handoff` with both supplied assets.
   Avoid unplanned cuts. Use a quiet fade when there is no continuing subject.
   Never anchor continuity on decoration, page numbers or `!!title`.
   For multiple views of one scene, check whether a crop of the same source
   can show both views. For distinct scenes, stage the outgoing and incoming
   pictures separately. Moving a caption alone can leave both pictures fading.
   Review `tier1.transition_mix` and `REPEATED_PAGE_FADES` even when the video
   specialist skips mixed transitions. Keep intentional reduced motion.
   See [art_direction.md](references/art_direction.md) and [motion_review.md](references/motion_review.md) for semantic metric/entity relay, multi-candidate layout selection, native `SlideInput.table`, and mixed-deck QA.
4. **Render and reopen.** Only `from_brief` fills `deck.direction_plan`.
   Check each Morph beat has a `handoff_actor` and the saved shapes actually move.
   In manual builds use `deck.sequence(scenes=scenes, allow_demo_assets=False)`.
5. **Verify and hand over.** Deliver the PPTX with the audit or direction plan.
   State the playback mode, tested environment, skipped checks and unresolved risks.
   For live talks, test forward, back and jump navigation in desktop PowerPoint.

Minimal live build with a supplied product image

```python
from scripts import DeckBuilder, PresentationBrief, SlideInput

brief = PresentationBrief(
    goal="Product walkthrough", product_type="hardware", target_slides=2,
    allow_bridge_slides=False,
    slides_input=[
        SlideInput("Overview", content_kind="cover", assets=["hero.png"]),
        SlideInput("Detail", content_kind="detail", assets=["hero.png"]),
    ],
)
DeckBuilder.from_brief(brief).save("live.pptx")
```

## Verify the saved file

```bash
python -m scripts.qa_runner --check-env
python -m scripts.qa_runner live.pptx --out-dir qa --continuity-profile standard
```

- The probe detects installed tools. Confirm actual playback separately.
- Add `--png-dir slides --mp4 render.mp4` for matching exports. On Windows with
  desktop PowerPoint, `--export-com --verify-slideshow` generates exports and
  tests navigation. Use one numbered PNG per page starting at 1.
- **Edit-once replica sync:** Plain `.pptx` files cannot auto-run sync inside PowerPoint.
  After editing a source heading, table row, or chart value in PowerPoint, run
  `python -m scripts.qa_runner deck.pptx --auto-fix --out-dir synced_out`
  (or drag-and-drop onto `scripts/sync_deck.cmd` on Windows) to propagate changes
  to a new copy without touching the original. Use the reported output path.
  Exit code 2 during auto-fix means unresolved replicas remain. Check
  `qa_report.md` before presenting. Check repeated figures in normal prose
  separately. Re-export PNG/MP4 after syncing.
- Read `status`, `checks` and `qa_coverage` in `qa_report.json`. A clean exit
  alone cannot certify playback. Inspect changed layouts, unmatched poses,
  the midpoint and final transition for jumps, flicker, double edges or lost text.
  Mark missing render evidence as unverified. Re-export after edits.
- A movie handoff requires PyAV and `--movie-boundary SLIDE FRAME` using the incoming
  slide (1-based) and its first decoded frame (0-based). See
  [QA and evidence limits](./references/quality_standards.md) and
  [visual review](./references/motion_review.md).

## Consult only when needed

- For dense slides, use the [layout catalog](./references/layout_catalog.md)
  and [typography](./references/typography.md).
- For a launch sequence, see [choreography](./references/motion_choreography.md),
  [camera movement](./references/camera_language.md) and the
  [transition catalog](./references/transition_gallery.md).
- For scanning, shared canvas moves or moving type, see [subject handoffs](./references/relay.md).
  Prefer whole-object Morph when text matching disturbs adjacent labels.
  Keep experimental rack focus and iris effects out of production.
- For a face-on panel turning in space, see [native rotation](./references/strata_kinetic.md).
  For supplied models, see [Blender](./references/blender_workflow.md) and
  [rendered inserts](./references/kinetics.md). Keep raster contents and
  rendered video clearly distinguished from editable objects.
