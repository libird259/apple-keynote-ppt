---
name: apple-keynote-ppt
description: >-
  Build cinematic, editable PowerPoint (.pptx) presentations with Apple Keynote-inspired visual
  design, 36 spatial relay Morph transitions, continuous cross-slide actor choreography, 5-stage
  motion timelines, multi-theme typography, optional Blender 3D studio renders, PowerPoint COM
  export, and 3-tier automated visual/video QA. Activate when the user requests Apple Keynote or
  Magic-Move style slides, fluid spatial transitions, product launch keynotes, hardware or software
  showcases, defense or pitch decks needing structured motion, or upgrading an existing deck.
  Do not force Apple styling onto plain corporate or standard template decks unless requested.
license: MIT
metadata:
  version: "3.1.0"
  compatibility: "Codex, Claude Code, Antigravity; Python >= 3.10"
---

# Apple Keynote PPT (`apple-keynote-ppt` v3.1.0 — Motion Continuity)

Build **editable, presentation-ready `.pptx` decks** where visual subjects continuously move, split, merge, zoom, and hand off focus across scenes—backed by `ArtDirection`, 36 named spatial relay transitions, auto-advancing Bridge Slides, OOXML motion timelines, optional Blender 3D & PowerPoint COM rendering, and 3-tier automated QA.

---

## Activation & Restraint Rules

- **Respect User Scope & Slide Count**: Honor user-requested slide count, audience, language, and duration. When exact slide count is locked (`strict_slide_count=True`), never inject Bridge Slides or extra summary cards.
- **Motion Intensity (`MotionIntensity`)**: Select `minimal`, `balanced`, `cinematic`, or `showcase` (`reduced_motion=True` automatically enforces `minimal` and preserves explicit non-Morph fades).
- **No Unrequested Apple Branding & Strict Fact Grounding**: Never copy Apple trademarks/assets or invent metrics, benchmarks, or citations; mark demo data explicitly.
- **Non-Destructive Existing Decks**: Preserve the original `.pptx` file untouched by default and write upgraded output to a new path.

---

## Choose the playback path

- For a short title use `SlideInput(title, text_motion="cascade")`, `"spring"` for one small rebound or `"tracking"` for a short full-width CJK headline. Keep reading pages quiet. Use `deck.sweep` on a fixed background or `deck.carry_across` for separate physical poses. Verify the decoded midpoint before promising uninterrupted motion.
- For the user's own static model, use the [studio and timing guide](./references/kinetics.md) and [Sona example](./examples/directed/build_sona.py). Check a short low-resolution shot before the 240-frame Cycles run. Check that the final pose leaves space for editable type. Keep a native-only deck when embedded media would interfere with live navigation.

- For a new talk with real slide content, prefer `DeckBuilder.from_brief(brief)`. Populate `slides_input` with the actual text, notes, pictures and data. Use `auto_advance=True` for a separate timed copy. Inspect `deck.direction_plan` and verify the exported film. [Director guide](./references/art_direction.md) and [three worked examples](./examples/directed/build_directed.py).
- Keep the same asset path across consecutive poses. To move a measurement from a chart, use its exact row label as `metric_label` and keep the displayed value and unit identical. Mark a reading page `must_be_static=True`. If only a goal is known, use `ArtDirector.design` for a proposal and obtain the missing content before rendering.
- For user content call `deck.sequence(scenes=..., allow_demo_assets=False)`. Omit `effect` for a clean title or an existing slide. A scene can carry a PNG or JPEG through `artwork`. Clear it explicitly with `artwork=None`. If an effect requires gallery assets, choose a compatible picture move or preserve the user's slide. See the [content-only sequence example](./references/motion_continuity.md).
- Use the [launch scenes](./scripts/launch_scenes.py) as examples of physically anchored Morph. Keep a dial value attached to its display, preserve the same sample bars as a waveform moves, and keep captions outside a rotating object’s entire path. Replace example hardware, labels and readings with user content before delivery.
- For the seven-slide Graphite recording, compare the movie and PowerPoint export at the frame level. Follow [mastering instructions](./references/graphite.md) if the Office timebase causes repeated frames.
- Start with [Graphite](./references/graphite.md) for premium hardware, a moving studio reflection, registered part reveals or a supplied product photograph. Use [build_graphite.py](./examples/motion_showcase/build_graphite.py) as a working example. Default to the native-only edition for manual talks. Use the film edition when embedded video and automatic advance are appropriate. Use the reduced version for motion sensitivity.
- Use the user's PNG or JPEG through `deck.transition(artwork=path, effect="infinite_push_in")` or `deck.sequence()`. IDs 13–18, 20 and 34–36 support intact image media with editable crops. Keep one focal point legible as the next one enters. Inspect midpoints and the final resting pose in a rendered video.

- For a live talk with backtracking, set `allow_bridge_slides=False`. To make a separate live copy of an AKP showcase, call `scripts.continuity_engine.save_live_copy(source, output)`. In the recording variant, an automatic page can send Previous back to the same content.
- For product reveals, review [the six-slide example](./examples/motion_showcase/build_relay.py). Match actual parts in a shared camera view. Keep one part in sight through the zoom. Use original user assets for client work. Bundled AeroCore parts, dashboard values and GLB are examples.
- For an existing deck, preserve the supplied content. Bind to its shapes directly. The 36 presets generate demonstration layouts. Supply the effect on each destination scene and check actual geometry after saving.
- Report structure, rendered frames and slideshow navigation separately. Single-edge entries and exits do not establish a visible handoff. See [release validation](./docs/validation-2.1.1.md).

## Core Motion Continuity Directives

Whenever the user requests Keynote-style fluid animations, seamless handoffs, continuous spatial camera moves, Magic Move, or immersive product storytelling:

1. **Plan Cross-Slide Chains First**: Build a continuous storyboard (`ArtDirector` + `TransitionPlanner`) before generating slides.
2. **Track Persistent Subject Identity**: Register `!!` actor IDs (`ActorRegistry`) and spatial relationships so key objects stay connected across slides.
3. **Prioritize Intentional Subject Handoffs**: Pick from the 36 spatial relays (`hero_to_feature`, `radial_explode`, `device_to_fullscreen`, `ui_element_extraction`, etc.) matched to narrative meaning.
4. **Maintain Spatial Continuity**: Carry primary subjects forward cleanly instead of recreating unrelated shapes on every slide.
5. **Eliminate Unrelated Per-Slide Rebuilds**: Do not treat disconnected slide generation + `add_morph()` as spatial choreography.
6. **Avoid Uniform Motion Fatigue**: Never apply identical fly-in/fade presets to every slide.
7. **Reject Decorative Glow Inflation**: Never fake motion continuity by matching `!!glow*`, footers, page numbers, or static backgrounds across slides.
8. **Prefer Editable Native OOXML**: Drive PowerPoint Morph, `<p:timing>` easings, and `::` composite anchors first; isolate multi-beat gestures in auto-advancing Bridge Slides or explicitly labeled media when PowerPoint Morph cannot express them natively.
9. **Contrast Reading Dwell vs High-Impact Beats**: Grant technical specification and chart slides calm reading dwell (`balanced`), while deploying `cinematic` / `showcase` choreography for product reveals and teardowns.
10. **Render & Inspect Keyframes**: Always verify critical transitions in real PowerPoint renders (10-frame transition strips + SlideShow verification) when Windows Office is available.

---

## 6-Stage Production Workflow

### Stage 1: Narrative & Copywriting (`narrative_engine.py`)
Choose `product_launch`, `academic_defense`, or `technical_presentation`. Distill one core idea per slide, link claims to `FactLedger`, and author natural presenter notes.
- Load details on demand: [storytelling.md](./references/storytelling.md) · [copywriting.md](./references/copywriting.md)

### Stage 2: Art Direction & Theme Selection (`art_director.py`, `theme_engine.py`, `layout_catalog.py`)
Create an `ArtDirectionPlan` from actual `SlideInput` content: choose among 8 themes (`keynote_dark`, `keynote_light`, `pro_titanium`, `intelligence_gradient`, `wwdc_developer`, `liquid_glass`, `education`, `cinematic`), 20 layout archetypes, and reading-weighted dwell budgets.
- Load details on demand: [art_direction.md](./references/art_direction.md) · [typography.md](./references/typography.md) · [layout_catalog.md](./references/layout_catalog.md)

### Stage 3: Materials & Blender 3D Studio Renders (`material_engine.py`, `blender_renderer.py`)
Use `liquid_glass`, `atmospheric_glow`, `device_mockup`, `floating_product`, and optional Blender 4.x studio renders (`.blend`, `.glb`, `.gltf`, `.obj`, `.fbx`) with soft contact shadows and crisp cutouts.
- Load details on demand: [material_system.md](./references/material_system.md) · [blender_workflow.md](./references/blender_workflow.md)

### Stage 4: Motion Continuity, 36 Transitions & 5-Stage Timelines (`continuity_engine.py`, `choreography_engine.py`, `motion_timeline.py`)
Use `deck.transition(...)`, `deck.handoff(...)`, `deck.sequence(...)`, `MotionTimeline`, and optional `BridgeSlideManager` alongside `SmartTextMatcher` (preventing CJK title ghosting).
- Load details on demand: [motion_continuity.md](./references/motion_continuity.md) · [transition_gallery.md](./references/transition_gallery.md) · [motion_choreography.md](./references/motion_choreography.md) · [camera_language.md](./references/camera_language.md)

### Stage 5: Optional PowerPoint COM Export & SlideShow Verification (`export_powerpoint.ps1`, `powerpoint_com.py`)
On Windows with Microsoft PowerPoint, inject `.glb` 3D models, embed `.mp4` videos, attach `.wav` SFX, export PNGs/MP4 (`-UseTimings`), and verify live SlideShow forward/reverse/goto & Bridge auto-advance (`-VerifySlideShow`).

### Playback and review

- Reuse a stable subject ID and the same source image during a camera move. For repeated single-product views use cinematic framing. Reserve audio and reading time with `SlideInput(min_hold_sec=...)`. Keep the live copy manually advanced.
- Check direct entries with `--continuity-profile standard`. A timer alone provides no visual transition. Only mark an intentional static or user cut. For a movie handoff provide the recording and measured incoming frame. Review the before/after frames, plus any dropout or double-contour strips.
- Use the strict `showcase` audit only for long choreography demonstrations with at least eight distinct patterns, a five-page subject chain and a multi-actor sequence. Short talks use `standard`. See [motion review](./references/motion_review.md) for the 23-slide source, examples and limits.

### Stage 6: 3-Tier Automated QA & Continuity Audit (`qa_runner.py`, `transition_audit.py`)
```bash
python scripts/qa_runner.py path/to/deck.pptx --out-dir qa_out --auto-fix
python -c "from scripts import audit_continuity; print(audit_continuity('path/to/deck.pptx', profile='standard'))"
```
- **5-State Verdict**: `PASS`, `FAIL`, `PARTIAL` (when PNG/MP4 skipped), `SKIPPED`, `NEEDS_VISUAL_REVIEW`.
- **10-Frame Dynamic Inspection**: Extracts `0%, 10%, 25%, 40%, 50%, 60%, 75%, 90%, 100%, t_text` plus `motion_timeline.json` and 3-level CJK ghosting verification (`TITLE_GHOSTING_RISK` / `SUSPECTED` / `CONFIRMED`).
- Load details on demand: [quality_standards.md](./references/quality_standards.md)
