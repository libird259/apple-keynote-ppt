---
name: apple-keynote-ppt
description: >-
  Build or upgrade editable PowerPoint (.pptx) presentations with
  Apple Keynote-style cinematic motion: continuous cross-slide subject
  choreography, 36 spatial Morph transitions, structured visual storytelling,
  and automated QA. Use for product launches, hardware or software showcases,
  pitch decks, academic defenses, and any deck needing fluid spatial motion.
  Also use to upgrade an existing deck's transitions or add continuity to a
  supplied PPTX. Supports Chinese and English content. Do not impose Apple-style
  motion onto plain corporate or academic templates unless the user asks for it.
  请求制作苹果发布会风格 PPT、流畅空间转场、产品展示或连续运镜时使用本技能。
license: MIT
metadata:
  version: "3.1.0"
  compatibility: "Codex, Claude Code, Antigravity; Python >= 3.10"
---

# apple-keynote-ppt v3.1.0 — Operational Guide

## Purpose

Produce editable `.pptx` files where visual subjects move continuously across
slides rather than rebuilding disconnected layouts per page. The core loop is:
plan the narrative, art-direct the storyboard, render slides with matched
subject IDs, verify geometry, and check quality.

---

## Task routing

Match the user's situation to a path before generating anything.

**A — Topic only, no content yet**  
Run `ArtDirector().design(brief)` with `slides_input=[]` to get a storyboard
proposal. Show the outline and ask for real content before rendering.
Read: [art_direction.md](./references/art_direction.md)

**B — Real content provided (text, images, data)**  
Use `DeckBuilder.from_brief(brief)` with a fully populated `slides_input`.
Add `auto_advance=True` for a separate timed copy.
Default intensity: `cinematic` for hardware, `balanced` for software/defense.
Read: [art_direction.md](./references/art_direction.md)

**C — Existing PPTX to upgrade**  
Open non-destructively with `DeckBuilder.from_existing(path)`. Write output to
a new path. Preserve all original text and pictures. Apply transitions to
destination slides only.
Read: [motion_continuity.md](./references/motion_continuity.md)

**D — Apple-launch-level product showcase**  
Use `MotionIntensity.CINEMATIC` or `SHOWCASE`. Plan the subject chain before
adding any slide. Register the product as a persistent actor across scenes with
`deck.sequence()` or explicit `deck.transition()` + `deck.handoff()` calls.
Check actual geometry in `deck.direction_plan` before saving.
Read: [art_direction.md](./references/art_direction.md),
[motion_choreography.md](./references/motion_choreography.md),
[camera_language.md](./references/camera_language.md)

**E — 3D model supplied (.glb, .blend, .obj, .fbx)**  
Use `scripts/blender_renderer.py` for Blender renders, or inject `.glb` via
`powerpoint_com.run_com_pipeline()` on Windows with desktop PowerPoint.
Both are optional — pure-Python generation continues without them.
Read: [blender_workflow.md](./references/blender_workflow.md),
[kinetics.md](./references/kinetics.md)

**F — Live talk (manual paging, free backtracking)**  
Set `allow_bridge_slides=False` on `DeckBuilder` **or** use
`scripts.continuity_engine.save_live_copy(source, output)` to strip bridge
slides from a finished showcase deck.

⚠️ **Known gap**: `save_live_copy` removes bridge slides but does **not** clear
`advTm` advance-timing attributes from regular content slides. A live copy from
an auto-advance source deck will still auto-advance through content slides.
To produce a fully manual deck, additionally clear every `advTm` value and set
`advClick="1"` on each remaining slide's `<p:transition>` node after calling
`save_live_copy`, or build the live deck separately with
`DeckBuilder.from_brief(brief, auto_advance=False)`.

**G — Auto-play, video recording, or promo film**  
Use `DeckBuilder.from_brief(brief, auto_advance=True)` for the timed copy.
For a video master with Blender inserts and a movie handoff, see
[kinetics.md](./references/kinetics.md) and
[motion_review.md](./references/motion_review.md).
Verify the movie handoff frame before delivery — `audit_continuity` requires
`movie_boundaries` with the actual first incoming render frame (not estimated
from slide timing).

**H — Academic defense, technical report, or low-motion talk**  
Set `occasion="academic_defense"` or `reduced_motion=True` in
`PresentationBrief`. Theme auto-selects `education`. Motion intensity falls to
`minimal` or `balanced`. All Morph transitions become short fades.
Read: [art_direction.md](./references/art_direction.md),
[copywriting.md](./references/copywriting.md)

**I — Partial edit (one section, single transition)**  
Open with `DeckBuilder.from_existing(path)` and apply only to the target
slides. Do not re-render untouched slides. Run `audit_continuity` on the
modified range only.

---

## Default execution flow (paths B and D)

1. **Establish the narrative arc.** Identify the one idea per slide the
   audience must retain. Confirm opening, escalation, reveal, and close before
   writing any copy. Do not fabricate product metrics or citations.

2. **Art-direct the storyboard.** Call `ArtDirector().design(brief)` or
   populate `PresentationBrief.slides_input` with real `SlideInput` entries.
   Inspect `plan.storyboard` to verify that subject handoffs are plausible
   before calling `from_brief`.

3. **Choose theme and intensity.**

   | Occasion | Theme | Intensity |
   |---|---|---|
   | Hardware launch | `pro_titanium` | `cinematic` |
   | Software launch | `liquid_glass` | `cinematic` |
   | Developer talk | `wwdc_developer` | `balanced` |
   | Academic defense | `education` | `balanced` or `minimal` |
   | Pitch | `keynote_light` | `balanced` |
   | Cinematic showcase | `keynote_dark` | `showcase` |

4. **Render.** `DeckBuilder.from_brief(brief)` runs art direction, layout
   selection, and transition encoding in one call. For a manual + timed pair:

   ```python
   from scripts import DeckBuilder, PresentationBrief, SlideInput, MotionIntensity

   brief = PresentationBrief(
       goal="Sona Dial — a studio monitor knob",
       occasion="product_launch",
       product_type="hardware",
       duration_min=4.0,
       target_slides=12,
       motion_intensity=MotionIntensity.CINEMATIC,
       slides_input=[
           SlideInput("Sona Dial", content_kind="cover", assets=["hero.png"]),
           SlideInput("听见每一拍", content_kind="mechanism"),
           # ... remaining slides
       ],
   )
   live = DeckBuilder.from_brief(brief, auto_advance=False)
   live.save("deck-live.pptx")
   timed = DeckBuilder.from_brief(brief, auto_advance=True)
   timed.save("deck-timed.pptx")
   ```

5. **Check the plan.** Read `deck.direction_plan.to_dict()` and confirm that
   transitions marked `morph` have a non-empty `handoff_actor`. A `morph` with
   no persisting subjects produces no visible motion.

6. **Verify and QA.** See the QA section below.

---

## Design principles (apply before writing layouts)

**Visual**
- Assign one primary hero per slide (a product render, a macro detail, a giant
  numeral, a screenshot, or a chart). Every other element is secondary.
- Vary the layout family across consecutive slides. Avoid repeating
  `feature_spotlight` (image left, copy right) more than twice in a row.
- Reserve accent color for the single focal takeaway. Do not apply it to labels,
  footers, or decorative shapes.
- Use genuine whitespace. Cards with rounded rectangles around everything and
  glows behind every image are visual noise, not polish.
- Keep the user's original images and copy unchanged. Mark all demo data.

**Narrative**
- Decide what the audience must remember before choosing layouts. The structure
  `open → build → reveal → explain → close` is a starting point, not a template.
- Dense data slides need reading time. Set `min_hold_sec` on slides with four or
  more spec rows or multiple chart series.
- Never invent benchmarks, citations, or product names.

**Motion**
- Plan the subject chain *before* rendering slides. If you cannot name the
  object that moves from slide A to slide B, that transition has no visual
  continuity and should be a fade.

- Auto-direction only preserves a Morph across two slides when the **identical
  asset path** or the **identical metric identity** (`metric_label` + displayed
  value + unit, all matching) appears on both slides. Everything else is treated
  as a new subject and downgraded to a fade. A deck whose slides share nothing
  will come out all-fades even at `cinematic` intensity — that is correct
  behavior, not a bug; chain the hero image path across consecutive poses to
  earn continuous motion. Charts must live on a dedicated slide (`series` only,
  no pictures) for their value actors to register.

- Text-only slides: distinct planned layouts (`process_flow`,
  `product_comparison`, `bento_grid`, …) largely render through the same
  stacked-copy path in `directed_slides.py`. Treat `plan.slides[i].layout` and
  `layout_diversity_score` as proposals, not proof of rendered variety. To vary
  visual texture for text-heavy sections, supply pictures, series, or use
  `deck.render_layout()` for hand-built pages.

  ⚠️ **Known gap**: The auto-director detects subject movement using bounding
  box position and size only. A picture that changes its **crop or zoom target**
  while staying at the same position and size is classified as stationary and
  downgraded to a 350 ms fade, which may show a double contour. When a camera
  move is delivered through crop change, use `deck.transition(effect=...,
  artwork=path)` explicitly or `picture_cover()` with an explicit `zoom` value
  rather than relying on auto-direction to detect it.

- Push, pull, explode, assemble, orbit — choose the transition that explains the
  spatial relationship, not the one with the best name. See
  [transition_gallery.md](./references/transition_gallery.md) for the 36
  options grouped by spatial meaning.
- Do not apply Morph to every slide. Data-heavy and text-heavy slides read
  better with a brief fade. The auto-director inserts `reading_pause` fades
  after two consecutive Morphs with no shared subject; there is no hard
  consecutive-Morph limit in v3.1.0.
- Never use `!!glow*`, `!!foot`, `!!num`, or `!!title` IDs as continuity
  anchors. The audit excludes all of these as decorative chrome.

---

## Key API

```python
from scripts import (
    DeckBuilder, PresentationBrief, SlideInput, MotionIntensity,
    ArtDirector, audit_continuity,
)
from scripts.continuity_engine import save_live_copy

# Content-driven build (main entry)
deck = DeckBuilder.from_brief(brief)
deck.save("out.pptx")

# Non-destructive upgrade of an existing deck
deck = DeckBuilder.from_existing("existing.pptx")

# 1-to-N handoff and N-to-1 assembly
_, sb, _ = deck.handoff(source_actor="product",
                        target_actors=["part_a", "part_b", "part_c"],
                        effect="radial_explode")
deck.transition(source=sb, effect="magnetic_assembly", actor="product")

# Storyboard proposal without rendering
plan = ArtDirector().design(brief)
print(plan.to_dict())

# Continuity audit
report = audit_continuity("out.pptx", profile="standard")  # or "showcase"
print(report["metrics"])

# Live copy (see known gap in path F above)
save_live_copy("timed.pptx", "live.pptx")
```

CLI QA runner:

```bash
python scripts/qa_runner.py path/to/deck.pptx --out-dir qa_out --auto-fix
```

---

## Quality assurance

Run each tier separately and report results honestly.

**Tier 1 — Structure** (always available, pure Python)
- Slide count matches user expectation.
- No duplicate `!!` names on the same slide.
- No dangling animation targets.
- Bridge-to-content page ratio is deliberate.

**Tier 2 — Visual composition** (always available)
- Each slide has a primary visual hero.
- No unintended text truncation, margin overflow, or shape overlap outside
  an intentional occluded-seed pattern.
- Adjacent slides share at least one `!!`-named actor when transition is Morph.

**Tier 3 — Dynamic / video** (requires PowerPoint COM or PyAV + ffmpeg)
- Transition midframes: no double contour, no flash, no sudden jump.
- Movie handoff: last video frame matches slide's first frame within MAE ≤ 2
  at 320 × 180 RGB. Requires `movie_boundaries` with actual frame indices.
- Auto-advance timing: `advTm` values sum to intended duration.

**QA verdicts**: `PASS` / `FAIL` / `PARTIAL` (PNG or MP4 check skipped) /
`SKIPPED` / `NEEDS_VISUAL_REVIEW`. Never report `PASS` when Tier 3 checks
are unavailable — report `PARTIAL` instead.

**`showcase` audit profile** requires all five: continuity rate ≥ 70%,
chain length ≥ 5 content slides, ≥ 8 distinct spatial patterns, at least one
4-actor choreography, zero trajectory collisions. Use `standard` for all other
decks.

⚠️ **Known gap**: The auto-audit checks bounding boxes and color diffs. It
does not independently detect: crop-only camera moves classified as stationary
(see motion section), audio sync drift, or visual artifacts that only appear in
the PowerPoint hardware compositor. A structural `PASS`, a rendered-frame
`PASS`, and a live slideshow test are three distinct checkpoints. Only a human
watching a live PowerPoint run on the target machine closes all three.

---

## Capability boundaries

The Sona Dial 23-page sample in `examples/sona/` and the AeroCore S1 showcase
in `examples/motion_showcase/` include hand-tuned orchestration built outside
the auto-director. `DeckBuilder.from_brief()` with real content produces
continuous, quality-checked decks; it does not reproduce every bespoke timing
detail of the flagship samples. Use the samples as reference for what manual
orchestration looks like; use `from_brief` as the starting point for new work.

**Platform differences**

| Capability | Pure Python (all platforms) | Windows + PowerPoint COM |
|---|---|---|
| Generate `.pptx` with all transitions | ✓ | ✓ |
| Tier 1 & 2 QA | ✓ | ✓ |
| Export PNG frames for Tier 3 | — | ✓ |
| Export MP4 with timing | — | ✓ |
| Inject `.glb` 3D models | — | ✓ |
| Live SlideShow verification | — | ✓ |

Blender is optional and only needed to generate new 3D render plates or a
studio video insert. All `.pptx` generation, themes, materials, and QA run
without it.

---

## Delivery rules

- Write output to a new path; never overwrite the user's source file.
- Mark all illustrative numbers and demo product names explicitly in speaker
  notes or on-slide captions.
- For a live talk: deliver `deck-live.pptx` (no bridge slides, no auto-timings).
- For a recording: deliver `deck-timed.pptx` with verified `advTm` values.
- Include `deck.direction_plan.to_dict()` or `audit_continuity` JSON in the
  handoff so the user can inspect what was planned and what passed.
- When Tier 3 checks were skipped, say so explicitly and state what was not
  verified.
