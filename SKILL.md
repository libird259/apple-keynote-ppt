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

Editable `.pptx` decks whose visual subjects move continuously across slides
instead of rebuilding disconnected layouts per page. Core loop: plan narrative,
art-direct the storyboard, render with matched subject IDs, verify geometry,
run QA, deliver honestly. Known platform limits are collected as **G1–G5** in
the last section; routes link to them by number.

## Task routing

Match the situation before generating anything.

- **A — Topic only, no content**: `ArtDirector().design(brief)` with empty
  `slides_input` for a storyboard proposal; obtain real content before
  rendering. If the eventual task is a product launch or showcase, also plan
  the subject chain now (Route D pre-work) so it is ready when assets arrive.
  → [art_direction.md](./references/art_direction.md)
- **B — Real text/images/data provided**: `DeckBuilder.from_brief(brief,
  auto_advance=False)` for the manual deck (default); add
  `auto_advance=True` for a separate timed copy.
  → [art_direction.md](./references/art_direction.md)
- **C — Existing PPTX to upgrade**: open non-destructively —
  `DeckBuilder.from_existing(path)` (accepts `reduced_motion=True`), or the
  full constructor `DeckBuilder(source_pptx=path, allow_bridge_slides=False)`
  when bridge slides must be excluded from a live-talk upgrade. Output to a
  new path; set transitions on the target slides via `deck.set_transition`.
  See **G1** if delivering a live copy.
  → [motion_continuity.md](./references/motion_continuity.md)
- **D — Launch-level showcase**: intensity `cinematic`/`showcase`; plan the
  subject chain before adding slides; drive it with `deck.sequence()` or
  `deck.transition()` + `deck.handoff()`; inspect `deck.direction_plan` before
  saving. → [art_direction.md](./references/art_direction.md) ·
  [motion_choreography.md](./references/motion_choreography.md) ·
  [camera_language.md](./references/camera_language.md)
- **E — 3D model supplied** (`.glb`/`.blend`/`.obj`/`.fbx`): render via
  `scripts/blender_renderer.py`, or inject `.glb` through
  `powerpoint_com.run_com_pipeline()` on Windows COM. Both optional.
  → [blender_workflow.md](./references/blender_workflow.md) ·
  [kinetics.md](./references/kinetics.md)
- **F — Live talk with free paging**: `allow_bridge_slides=False`, or
  `save_live_copy(source, output)` — see **G1** before promising a fully
  manual deck. → [motion_continuity.md](./references/motion_continuity.md)
- **G — Auto-play / recording / promo film**: `from_brief(...,
  auto_advance=True)`; movie handoffs need `movie_boundaries` with the real
  incoming render frame (**G3**). → [kinetics.md](./references/kinetics.md) ·
  [motion_review.md](./references/motion_review.md)
- **H — Defense / technical / low-motion**: `occasion="academic_defense"` or
  `reduced_motion=True` in the brief; theme auto-selects `education` and Morph
  degrades to short fades. → [copywriting.md](./references/copywriting.md)
- **I — Partial edit**: `from_existing(path)`; touch only the target slides;
  audit the modified range only.

## Default execution flow (routes B and D)

1. **Narrative arc first.** One memorable idea per slide; confirm opening,
   build, reveal, close before writing copy. Never fabricate metrics or
   citations.
2. **Storyboard.** `ArtDirector().design(brief)`, or real `SlideInput`
   entries in `PresentationBrief.slides_input`; check `plan.storyboard`
   handoffs before rendering. Identity rules that decide Morph vs fade:
   → [art_direction.md](./references/art_direction.md).
3. **Theme and intensity.**

   | Occasion | Theme | Intensity |
   |---|---|---|
   | Hardware launch | `pro_titanium` | `cinematic` |
   | Software launch | `liquid_glass` | `cinematic` |
   | Developer talk | `wwdc_developer` | `balanced` |
   | Academic defense | `education` | `balanced`/`minimal` |
   | Pitch | `keynote_light` | `balanced` |
   | Showcase | `keynote_dark` | `showcase` |

4. **Render** (manual + timed pair):

   ```python
   from scripts import DeckBuilder, PresentationBrief, SlideInput, MotionIntensity

   brief = PresentationBrief(
       goal="Sona Dial", occasion="product_launch", product_type="hardware",
       duration_min=4.0, target_slides=12,
       motion_intensity=MotionIntensity.CINEMATIC,
       slides_input=[SlideInput("Sona Dial", content_kind="cover",
                                assets=["hero.png"]), ...],
   )
   DeckBuilder.from_brief(brief).save("deck-live.pptx")
   DeckBuilder.from_brief(brief, auto_advance=True).save("deck-timed.pptx")
   ```

5. **Check the plan.** In `deck.direction_plan.to_dict()`, every `morph`
   beat needs a non-empty `handoff_actor`; empty means no visible motion.
6. **QA** per the section below.
7. **Deliver.** Write to a new path, never overwrite the source file. Mark
   demo numbers explicitly. Live talks get the no-bridge, no-timing deck
   (**G1**); recordings get verified `advTm` values. Hand over
   `direction_plan.to_dict()` or the audit JSON, and state plainly which
   Tier-3 checks were not run.

## Design principles

**Visual**
- One primary hero per slide; everything else is secondary.
- Vary layout families across consecutive slides; do not repeat one
  image-plus-copy split more than twice in a row.
- Accent color belongs to the single focal takeaway only.
- Real whitespace beats card borders and glows around everything.
- Keep the user's own images and copy unchanged.

**Narrative**
- Decide what the audience must retain before choosing layouts.
- Dense data slides need `min_hold_sec` reading time.
- Open → build → reveal → explain → close is a starting shape, not a template.

**Motion**
- Plan the subject chain before rendering; if no named object carries from
  slide A to B, that boundary is a fade, not a Morph.
- Identity and crop rules that govern auto-direction: **G2** and
  [art_direction.md](./references/art_direction.md).
- Pick the transition whose spatial meaning explains the pair (push, pull,
  explode, assemble, orbit). All 36 named transitions with categories,
  durations and fallbacks are catalogued in
  [transition_gallery.md](./references/transition_gallery.md).
- Not every slide needs Morph; reading and spec pages hold better with a
  brief fade, and the director inserts `reading_pause` fades automatically.
- Never use chrome names (`!!glow*`, `!!foot`, `!!num`, `!!title`) as
  continuity anchors; the audit excludes them.

## API quick entries

```python
from scripts import (DeckBuilder, PresentationBrief, SlideInput,
                     MotionIntensity, ArtDirector, audit_continuity)

deck = DeckBuilder.from_brief(brief)              # routes B/D/G/H
deck = DeckBuilder.from_existing("in.pptx")        # routes C/I
plan = ArtDirector().design(brief)                 # route A / step 2
_, sb, _ = deck.handoff(source_actor="product",    # route D chains
                        target_actors=["a", "b"], effect="radial_explode")
deck.transition(source=sb, effect="magnetic_assembly", actor="product")
report = audit_continuity("out.pptx", profile="standard")
from scripts.continuity_engine import save_live_copy   # route F (G1)
```

CLI QA: `python scripts/qa_runner.py deck.pptx --out-dir qa_out --auto-fix`

## Quality assurance

- **Tier 1 structure** (pure Python, always runs): slide count, duplicate
  `!!` names, dangling animation targets, deliberate bridge ratio.
- **Tier 2 static visual** (pure Python, always runs — produces labeled
  contact sheets if `--png-dir` is supplied; otherwise checks OOXML
  geometry): primary hero present, no unintended truncation, margin
  overflow or shape overlap; Morph neighbours share an actor.
- **Tier 3 dynamic** (PowerPoint COM or PyAV/ffmpeg): midframe strips free
  of double contour, flash or snap; movie handoff tail-to-frame match;
  `advTm` sums match the intended duration.
- Verdicts: `PASS` / `FAIL` / `PARTIAL` / `SKIPPED` / `NEEDS_VISUAL_REVIEW`.
  Never report `PASS` when Tier 3 was unavailable — report `PARTIAL` (**G3**).
- `showcase` profile additionally demands continuity ≥ 70%, chain ≥ 5,
  ≥ 8 distinct patterns, one ≥4-actor beat, zero collisions; `standard`
  otherwise.

**Pre-delivery checklist** — verify each item and label anything unverified:

1. Content accurate and complete against the user's material.
2. Slide count and playback mode match the request (live vs timed).
3. Every slide reads with one clear hero and safe margins.
4. Adjacent-slide subject continuity where Morph was promised.
5. Transition midframes free of double images, flicker, jumps.
6. Movie head/tail frames verified (with real frame indices).
7. Stated which QA tiers actually ran, and what remains human review.

## Known gaps

- **G1 — Resolved in code (v3.1.1).** `save_live_copy` now removes bridge
  slides, strips `advTm` from every remaining `<p:transition>` node (including
  `mc:Fallback`), and forces `advClick="1"`. Deliver the saved live copy
  directly; still verify playback mode when the source was a timed deck.
- **G2 — Partially resolved in code (v3.1.1).** Crop-window tighten
  (push-in) and constant-window pan between identical bounding boxes now
  count as visible motion for auto-direction and continuity audits. Crop
  windows expanding toward full frame remain classified as reveals, not
  camera moves; audit evidence is still geometric — Tier 3 remains the
  visual check.
- **G3 — Resolved in code (v3.1.1).** Every audit return dict now carries
  `verification_level` (`structural_xml` / `rendered_png_frames` /
  `rendered_mp4_video` / `unverified`). `run_qa` aggregates these into a
  `qa_coverage` block in the JSON/MD report, so callers can tell structural
  PASS from full-verification PASS. Audits remain geometric/pixel checks;
  audio-drift and compositor-only artifacts still require a human watching
  the deck.
- **G4 — Resolved in code (v3.1.1).** Each `_Stage` renderer dispatch branch
  now records its actual path (`stacked_copy`, `photo_full_bleed`,
  `photo_macro_detail`, `chart_bars`, etc.). `render_brief` back-fills
  `plan.rendered_layouts` and `plan.rendered_layout_diversity_score` from
  these labels; `to_dict()` exposes both. `layout_diversity_score` (planned)
  and `rendered_layout_diversity_score` (actual) are separate fields — the
  latter is the verifiable claim.
- **G5 — Resolved in code (v3.1.1).** `write_deck_meta` / `read_deck_meta`
  carry a `composition_mode` field. `from_brief` stamps `"from_brief"` after
  rendering; direct `DeckBuilder` construction leaves `"manual"`. Flagship
  samples (Sona Dial, AeroCore) are built manually and read back as
  `"manual"` — `audit_structure` and `qa_coverage` both surface the value,
  so automated results cannot be confused with hand-tuned examples.

## Capability boundaries

Pure Python (all platforms) generates every `.pptx`, transition, theme and
material, and runs Tier 1/2 QA. Windows desktop PowerPoint adds COM export
of PNG/MP4, `.glb` injection and live SlideShow verification. Blender is
optional and only produces new render plates or studio video inserts.
