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
  version: "3.3.0"
  compatibility: "Codex, Claude Code, Antigravity; Python >= 3.10"
---

# apple-keynote-ppt v3.3.0 — RELAY · 接力

## Purpose

Create editable PowerPoint decks, preserve supplied facts and plan where
the audience should look across each transition. Choose one content route
(A–C), then combine it with the required style and playback routes (D–I).
Start with the smallest working deck. Read the linked guides as needed.

On non-Windows hosts, supply slide PNGs and the matching recording for Tier 2
and Tier 3 checks. Mark missing evidence as unverified. Use Windows desktop
PowerPoint for COM export and live navigation tests.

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
  For software walkthroughs use [PRISM](./references/prism.md) with
  `product_type="software"`, one `content_kind="interface"` capture per state.
  Check the shared region at mid-transition. Use a matching `ui_panel` ID for
  button-to-sheet motion. For dense UI, use scoped `ui_lens` text anchors or
  supplied element boxes. Vary `ui_pace` by gesture. Inspect mid-motion workspace
  visibility. Use `--fluid` only for full-screen lens stories needing per-frame optics.
  For a spatial page reveal, use [STRATA KINETIC](./references/strata_kinetic.md)
  (`Stage.live` native `<a:scene3d>` rotation Morph, `video_bridge` staggered
  depth, or 1080p60 `SpatialStage`), preview the oblique poses, then render.
  For [RELAY](./references/relay.md), use `SlideInput.relay_scan` to inspect one
  image or `relay_turn` to rotate a fixed panel. Use Canvas Glide for a shared
  workspace. Keep values editable and use whole-object Morph if word matching
  pulls unrelated labels into the move. Check the midpoint and final transition.
  Generate live, calm and timed copies with
  `python -m scripts.prism_pipeline story.json`.
  → [art_direction.md](./references/art_direction.md)
- **C — Existing PPTX to upgrade**: open non-destructively —
  `DeckBuilder.from_existing(path)` (accepts `reduced_motion=True`), or the
  full constructor `DeckBuilder(source_pptx=path, allow_bridge_slides=False)`
  when bridge slides must be excluded from a live-talk upgrade. Output to a
  new path; set transitions on the target slides via `deck.set_transition`.
  For an existing timed file, convert a copy using route F.
  → [motion_continuity.md](./references/motion_continuity.md)
- **D — Launch-level showcase**: intensity `cinematic`/`showcase`; plan the
  subject chain before adding slides; drive it with `deck.sequence()` or
  `deck.transition()` + `deck.handoff()`; inspect the saved
  geometry. Only `from_brief` populates `deck.direction_plan`. → [art_direction.md](./references/art_direction.md) ·
  [motion_choreography.md](./references/motion_choreography.md) ·
  [camera_language.md](./references/camera_language.md)
- **E — 3D model supplied** (`.glb`/`.blend`/`.obj`/`.fbx`): render via
  `scripts/blender_renderer.py`. For a dark hardware reveal, use
  [NOCTURNE](./references/nocturne.md) and `deck.studio_reveal` to carry
  the final pose into an editable title. For interactive 3D inject `.glb` through
  `powerpoint_com.run_com_pipeline()` on Windows COM. Both optional.
  → [blender_workflow.md](./references/blender_workflow.md) ·
  [kinetics.md](./references/kinetics.md)
- **F — Live talk with free paging**: `allow_bridge_slides=False`, or
  `save_live_copy(source, output)` for an existing timed deck. Check the
  saved copy for timers and test backtracking. → [motion_continuity.md](./references/motion_continuity.md)
- **G — Auto-play / recording / promo film**: `from_brief(...,
  auto_advance=True)`; movie handoffs need `movie_boundaries` with the real
  incoming render frame. → [kinetics.md](./references/kinetics.md) ·
  [motion_review.md](./references/motion_review.md)
- **H — Defense / technical / low-motion**: `occasion="academic_defense"` or
  `reduced_motion=True` in the brief. Defense selects `education` unless
  overridden. Reduced motion separately suppresses Morph. → [copywriting.md](./references/copywriting.md)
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

4. **Render** only the requested playback editions. This example uses a supplied image.

   ```python
   from scripts import DeckBuilder, PresentationBrief, SlideInput, MotionIntensity

   brief = PresentationBrief(
       goal="Sona Dial", occasion="product_launch", product_type="hardware",
       duration_min=0.25, target_slides=2,
       motion_intensity=MotionIntensity.CINEMATIC,
       slides_input=[SlideInput("Sona Dial", content_kind="cover",
                                assets=["hero.png"]),
                     SlideInput("Detail", content_kind="detail", assets=["hero.png"])],
   )
   deck = DeckBuilder.from_brief(brief)
   deck.save("deck-live.pptx")
   DeckBuilder.from_brief(brief, auto_advance=True).save("deck-timed.pptx")
   ```

5. **Check the plan.** In `deck.direction_plan.to_dict()`, every `morph`
   beat needs a non-empty `handoff_actor`; empty means no visible motion.
6. **QA** per the section below.
7. **Deliver.** Write to a new path, never overwrite the source file. Mark
   demo numbers explicitly. Live talks get the no-bridge, no-timing deck
   after a navigation test. Recordings get verified `advTm` values. Hand over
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
  slide A to B, choose a quiet fade or an intentional still.
- Reuse the exact image path for a continuing object. A chart value needs
  the same label, displayed value and unit. Change focus or zoom for a crop
  move. Check the subject at the beginning, midpoint and end.
- For two different product photos use an explicit `handoff` slide with
  `assets=[product, detail]` between those shots. In cinematic or showcase
  mode a unique short point may become the next title verbatim, or return
  to a list. Keep the original wording. See the [16-slide example](./examples/directed/build_relay_demo.py).
- Keep assembly layers registered to one camera.
  → [art_direction.md](./references/art_direction.md) · [motion_review.md](./references/motion_review.md)
- Pick the transition whose spatial meaning explains the pair (push, pull,
  explode, assemble, orbit). All 36 named transitions with categories,
  durations and fallbacks are catalogued in
  [transition_gallery.md](./references/transition_gallery.md).
- Leave time for reading, media and demonstrations. Inspect dissolves
  between crops for two overlapping views of the same subject.
- Never use chrome names (`!!glow*`, `!!foot`, `!!num`, `!!title`) as
  continuity anchors; the audit excludes them.

## API by task

Run Python from the skill root. Check `scripts.__file__` if multiple copies exist.

| Route | Entry | When to use it |
|---|---|---|
| A | `from scripts import ArtDirector` → `ArtDirector().design(brief)` | Plan without generating slides |
| B, G, H | `DeckBuilder.from_brief(brief, auto_advance=True)` | Timed playback. Omit the flag for manual playback |
| C, I | `DeckBuilder.from_existing(path)` | Bind to the user's shapes, set incoming transitions, save a separate file |
| D | `deck.sequence(scenes=scenes, allow_demo_assets=False)` | Chain supplied images or existing slides. See [examples](./references/motion_continuity.md) |
| E | [Studio guide](./references/kinetics.md) | Match an original render with its first and last poses |
| F | `from scripts.continuity_engine import save_live_copy` → `save_live_copy(source, output)` | Remove bridges and slide timers. Test builds and media triggers independently |

## Quality assurance

```bash
python -m scripts.qa_runner deck.pptx --out-dir qa --continuity-profile standard
python -m scripts.qa_runner deck.pptx --png-dir slides --mp4 film.mp4 --out-dir rendered --continuity-profile standard
```

- Tier 1 reads structure, geometry and transition metadata. Check that the
  saved slides match the brief. The origin tag describes how the deck began.
- Tier 2 requires one readable PNG per slide, numbered from 1 in slide order.
  Missing input skips the tier. Incomplete or ambiguous sets fail verification.
- Tier 3 needs a matching video and PyAV or FFmpeg with FFprobe. Inspect
  the strips for doubling, flicker, abrupt cuts and readability. For a movie
  handoff add `--movie-boundary SLIDE FRAME` with the incoming slide (1-based)
  and its first decoded frame (0-based). This comparison needs PyAV.
- Read `qa_report.json` and `qa_coverage`. Check `duration_consistent` and
  `video_alignment.unmatched` before sign-off. A decoded movie can belong to
  a different deck. See [evidence checks](./references/quality_standards.md).
  Report missing tiers as unverified.
  An exit code alone cannot certify playback. Review flagged transitions
  before signing off. Match cue timing against the actual sound.
- Use `standard` for most talks. Reserve `showcase` for long demonstrations
  designed to meet its chain, variety and collision requirements.

**Pre-delivery checklist** — verify each item and label anything unverified:

1. Content accurate and complete against the user's material.
2. Slide count and playback mode match the request (live vs timed).
3. Every slide reads with one clear hero and safe margins.
4. Adjacent-slide subject continuity where Morph was promised.
5. Transition midframes free of double images, flicker, jumps.
6. Movie head/tail frames verified (with real frame indices).
7. Stated which QA tiers actually ran, and what remains human review.

## Evidence limits

- Read `layout_evidence` on the saved file. Changed or unmarked slide XML
  invalidates the deck-wide layout score. Inspect legibility separately.
- `composition_mode` can be `from_brief`, `manual` or `unknown`. Reopening
  preserves the origin. It cannot certify the absence of subsequent edits.
- The [Sona example](./examples/sona/build_sona.py) uses custom choreography.
  Verify client artwork independently. Pixel checks cannot replace playback
  review on the presenting computer.

## Capability boundaries

Pure Python (all platforms) generates every `.pptx`, transition, theme and
material, and runs Tier 1 plus Tier 2 with supplied PNGs. Windows desktop PowerPoint adds COM export
of PNG/MP4, `.glb` injection and live SlideShow verification. Blender is
optional and only produces new render plates or studio video inserts.
