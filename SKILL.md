---
name: apple-keynote-ppt
description: >-
  Build cinematic, editable PowerPoint (.pptx) presentations with Apple Keynote-inspired visual
  design, deterministic spatial Morph transitions, intelligent motion choreography, multi-theme
  typography, optional Blender 3D studio renders, PowerPoint COM export, and 3-tier automated QA.
  Activate when the user requests Apple Keynote or Magic-Move style slides, product launch keynotes,
  hardware or software showcases, defense or pitch decks needing spatial motion, or upgrading an
  existing deck with Morph choreography and visual verification. Do not force Apple styling onto
  plain corporate or standard template decks unless requested.
license: MIT
metadata:
  version: "2.0.0"
  compatibility: "Codex, Claude Code, Antigravity; Python >= 3.10"
---

# Apple Keynote PPT (`apple-keynote-ppt` v2.0.0)

Build **editable, presentation-ready `.pptx` decks** with structured narrative planning, disciplined art direction, deterministic spatial Morph choreography, and 3-tier automated quality assurance (`python-pptx` + `lxml` OOXML + optional Blender 3D & Windows PowerPoint COM).

---

## Activation & Restraint Rules

- **Respect User Scope**: Honor user-requested slide count, audience, language, and duration. Do not force fixed slide counts, mandatory climax quotas, or repetitive Bento summary cards.
- **No Unrequested Apple Branding**: Never copy Apple logos, trademarks, or copyrighted product imagery. Use original or user-supplied assets.
- **Fact Grounding**: Never invent benchmark numbers, experimental results, product specifications, or citations not provided by the user. Clearly label any placeholder/demo figures as demo data.
- **Non-Destructive Existing Decks**: When editing or upgrading an existing `.pptx`, preserve the original file untouched by default and write to a new output path.
- **Reduced Motion Option**: Support `reduced_motion=True` (caps motion to subtle cross-fades and static legibility) when the user prefers low-motion delivery.

---

## 6-Stage Production Workflow

### Stage 1: Narrative & Copywriting (`narrative_engine.py`)
Choose the copy mode matching the occasion: `product_launch`, `academic_defense`, or `technical_presentation`. Distill one core idea per slide, link claims to real evidence in `FactLedger`, and generate natural presenter notes.
- Load details on demand: [storytelling.md](./references/storytelling.md) · [copywriting.md](./references/copywriting.md)

### Stage 2: Art Direction & Theme Selection (`art_director.py`, `theme_engine.py`, `layout_catalog.py`)
Generate an internal `ArtDirectionPlan` before building slides: select one of 8 built-in themes (`keynote_dark`, `keynote_light`, `pro_titanium`, `intelligence_gradient`, `wwdc_developer`, `liquid_glass`, `education`, `cinematic`) or a custom `ThemeSpec`, choose from 20 specialized layouts (`hero_product`, `macro_detail`, `giant_typography`, `giant_metric`, `exploded_view`, `cinematic_split`, `before_after`, `full_bleed`, `bento_grid`, `ambient_minimal`, `product_comparison`, `technical_specification`, `timeline`, `feature_spotlight`, `device_showcase`, `gallery`, `process_flow`, `data_visualization`, `closing_statement`, `section_divider`), and vary spatial density so slides never collapse into monotonous rounded-rectangle cards.
- Load details on demand: [art_direction.md](./references/art_direction.md) · [typography.md](./references/typography.md) · [layout_catalog.md](./references/layout_catalog.md)

### Stage 3: Materials, Mockups & Optional 3D Renders (`material_engine.py`, `blender_renderer.py`)
Apply physically grounded visual components (true multi-layer `liquid_glass` compositing with native fallback, circular radial `atmospheric_glow`, `device_mockup`, `floating_product`, `gradient_typography`, `rounded_image_mask`). If the user supplies a 3D model (`.blend`, `.glb`, `.gltf`, `.obj`, `.fbx`) and Blender is available, render studio hero, macro, exploded, or turntable shots non-destructively.
- Load details on demand: [material_system.md](./references/material_system.md) · [blender_workflow.md](./references/blender_workflow.md)

### Stage 4: Spatial Morph & Motion Choreography (`morph_engine.py`, `camera_engine.py`, `animation_engine.py`)
Assign `!!` persistent anchors across consecutive slides using `SceneGraph` and `SmartTextMatcher` (keeping unchanged titles continuous while preventing CJK Morph ghosting on differing titles). Use `::` composite naming (`!!phone::frame`, `!!phone::screen`) for multi-part objects, choose from 7 signature Morph archetypes + 15 spatial camera/motion moves, and apply `MotionDirector` (`6` motion levels from `STATIC_READ` to `HERO_LAUNCH`) with idempotent OOXML `<p:timing>` (`replace`, `merge`, `preserve`, or `clear_generated_animations`).
- Load details on demand: [motion_choreography.md](./references/motion_choreography.md) · [camera_language.md](./references/camera_language.md)

### Stage 5: Optional PowerPoint COM Media & Export (`export_powerpoint.ps1`, `powerpoint_com.py`)
On Windows with Microsoft PowerPoint installed, optionally inject native `.glb` 3D models (`Model3D.RotationX/Y/Z`), embed `.mp4` videos with poster frames, attach `.wav` transition foley, and export high-res PNGs or MP4 video with safe COM lifecycle handling (never closing unrelated user presentations).

### Stage 6: 3-Tier Automated QA & Visual Inspection (`qa_runner.py`)
Run the unified auditor immediately after generating `.pptx`:
```bash
python scripts/qa_runner.py path/to/deck.pptx --out-dir qa_out --auto-fix
```
- **Tier 1 (`audit_structure.py`)**: OOXML validity, namespace-accurate Morph inspection, idempotency, rotated OBB & `<p:grpSp>` geometry, composite-aware trajectory crossing, off-canvas bleed, font & image integrity.
- **Tier 2 (`audit_visual.py`)**: Rendered PNG checks (truncation, WCAG contrast, alignment, whitespace, contact sheets).
- **Tier 3 (`audit_motion.py`)**: Rendered MP4 analysis (`t00/t25/t50/t75/t100/t_text` extraction, CJK title ghosting, black frames, flicker, Morph continuity).
- Visually inspect generated contact sheets and key transition strips before final delivery.
- Load details on demand: [quality_standards.md](./references/quality_standards.md)
