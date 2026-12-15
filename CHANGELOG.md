# Changelog

All notable changes to `apple-keynote-ppt` are documented in this file.

## [2.0.0] - 2026-12-15

### Added
- **Art Direction System (`scripts/art_director.py`)**: Compiles a pre-build `ArtDirectionPlan` from presentation brief, audience, occasion, duration, and target slide count without hardcoded slide-count or Bento quotas.
- **20-Layout Catalog (`scripts/layout_catalog.py`, `assets/presets/layouts.json`)**: Executable renderers and design contracts for `hero_product`, `macro_detail`, `giant_typography`, `giant_metric`, `exploded_view`, `cinematic_split`, `before_after`, `full_bleed`, `bento_grid`, `ambient_minimal`, `product_comparison`, `technical_specification`, `timeline`, `feature_spotlight`, `device_showcase`, `gallery`, `process_flow`, `data_visualization`, `closing_statement`, and `section_divider`.
- **8-Theme Engine & Cross-Platform Fonts (`scripts/theme_engine.py`, `assets/themes/*.json`)**: Added `keynote_dark` (`dark`), `keynote_light` (`light`), `pro_titanium`, `intelligence_gradient`, `wwdc_developer`, `liquid_glass`, `education`, and `cinematic`, custom JSON registration, and Windows/macOS/Linux CJK+Latin+Mono fallback chains.
- **15 Visual Materials (`scripts/material_engine.py`, `assets/materials/catalog.json`)**: Added multi-layer Pillow/NumPy `liquid_glass` optical compositing (frosted blur, rim refraction, RGB edge dispersion, specular caustic, drop shadow) with pure-OOXML fallback, plus `device_mockup` (`phone`/`tablet`/`laptop`/`desktop`), `floating_product`, `mesh_gradient`, `noise_texture`, `gradient_typography`, and `rounded_image_mask`.
- **15 Spatial Camera Moves & Cross-Slide `SceneGraph` (`scripts/camera_engine.py`, `scripts/morph_engine.py`)**: Upgraded the 7 signature Morph archetypes and added 15 camera moves (`camera_push_in`, `camera_pull_out`, `parallax`, `match_cut`, `mask_reveal`, `continuous_canvas`, `focus_shift`, `object_orbit`, `depth_transition`, `product_assembly`, `product_disassembly`, `device_screen_zoom`, `seamless_gallery`, `layered_reveal`, `cinematic_typography`).
- **Motion Director & Reduced Motion (`scripts/animation_engine.py`)**: 6 `MotionLevel` tiers (`STATIC_READ` to `HERO_LAUNCH`), click/auto triggers, directional glides, custom accel/decel, and `reduced_motion=True` clamp.
- **Narrative & Copywriting Engine (`scripts/narrative_engine.py`)**: `product_launch`, `academic_defense`, and `technical_presentation` copy modes, `FactLedger` metric grounding audit, `ClaimEvidenceLink`, and speaker notes generation.
- **Optional Blender 3D Studio Renderer (`scripts/blender_renderer.py`)**: Non-destructive headless `.blend`/`.glb`/`.gltf`/`.obj`/`.fbx` normalization, 3-point studio lighting, `hero_float`, `multi_angle`, `macro`, `turntable`, and `exploded` renders.
- **3-Tier Automated QA (`scripts/audit_structure.py`, `scripts/audit_visual.py`, `scripts/audit_motion.py`, `scripts/qa_runner.py`)**: OOXML/OBB/group/composite trajectory checks, rendered PNG WCAG 2.1 contrast & contact sheets, MP4 transition frame analysis & strips, bounded auto-fix loop, and Markdown/JSON reports.
- **3 Official Demos & Codex Integration**: Added `agents/openai.yaml`, `pyproject.toml`, `tests/` (unit, negative, and 10-case regression suites), and `.github/workflows/ci.yml`.

### Fixed
- **Skill Frontmatter Compliance**: Removed invalid angle brackets from `SKILL.md` `description` so Codex `quick_validate.py` passes cleanly and avoided forcing Apple styling onto plain corporate requests.
- **API Consistency**: Implemented `DeckBuilder(theme=...)` with full type annotations, docstrings, input validation, exceptions (`scripts/exceptions.py`), and `apple_deck_kit.py` backward compatibility.
- **Composite Trajectory Audit**: Replaced naive `rsplit("_", 1)[0]` exclusion with explicit `::` composite pairing and spatially nested legacy pairs, so independent siblings (`!!mod_1`/`!!mod_2`, `!!card_1`/`!!card_2`, `!!bento_a`/`!!bento_b`) and collinear head-on paths are properly caught.
- **Namespace-Aware Morph XML Parser**: Replaced `"morph" in xml` substring matching with strict XML namespace parsing (`p159:morph`, `mc:AlternateContent`, `mc:Choice`, `mc:Fallback`, duration, option) without false positives from slide text.
- **Animation Idempotency & Input Protection**: Prevented duplicate transition/`<p:timing>` nodes on repeated calls, supported slides missing `p:clrMapOvr`, tracked generated `cTn` IDs via `<p:extLst>` for clean `merge`/`preserve`/`clear_generated_animations`, and protected source `.pptx` files from accidental overwrite.
- **CJK Title Ghosting**: Replaced unconditional `!!title` naming with `SmartTextMatcher`, preventing PowerPoint stroke ghosting when consecutive slide headlines differ.
- **PowerPoint COM Lifecycle & Exports (`scripts/export_powerpoint.ps1`, `scripts/powerpoint_com.py`)**: Added safe pre-existing `POWERPNT` attachment (never quitting unrelated user presentations), `.glb` 3D rotation injection, MP4/poster/autoplay/fullscreen embedding, `.wav` SFX, and monitored MP4 export with timeout and status verification.

## [1.0.0] - 2026-11-30

### Added
- Initial release of `apple-keynote-ppt` with `apple_deck_kit.py`, `audit_pptx.py`, `com_media_and_export.ps1`, and 7 spatial Morph archetypes.
