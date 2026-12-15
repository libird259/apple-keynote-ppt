# Apple Keynote PPT (`apple-keynote-ppt`)

[简体中文](./README.md) | English

[![Release](https://img.shields.io/github/v/release/libird259/apple-keynote-ppt?color=2997FF&label=Release)](https://github.com/libird259/apple-keynote-ppt/releases/latest)
[![CI](https://github.com/libird259/apple-keynote-ppt/actions/workflows/ci.yml/badge.svg)](https://github.com/libird259/apple-keynote-ppt/actions/workflows/ci.yml)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-30D158)](./LICENSE)

An AI agent skill for **OpenAI Codex**, **Claude Code**, and **Google Antigravity** that creates cinematic, **fully editable PowerPoint (`.pptx`) presentations** with structured Art Direction, deterministic spatial Morph choreography, multi-theme typography, and 3-tier automated quality assurance.

![Apple Keynote PPT Rendered Showcase Banner](./docs/previews/banner.png)

## Live Transition Preview

Captured directly from **Demo 1** exported to MP4 via **Microsoft PowerPoint COM** (combining headless Blender 4.5 studio renders and native `.glb` 3D turntable Morph transitions):

![PowerPoint Rendered Motion Preview](./docs/previews/motion_preview.gif)

---

## Key Capabilities

- **Art Direction & 20-Layout Catalog (`scripts/art_director.py`, `scripts/layout_catalog.py`)**: Compiles an internal `ArtDirectionPlan` tailored to goal, occasion, audience, slide count, and duration before generating shapes—avoiding monotonous rounded-card fatigue. Includes `hero_product`, `macro_detail`, `giant_typography`, `giant_metric`, `exploded_view`, `cinematic_split`, `before_after`, `full_bleed`, `bento_grid`, `ambient_minimal`, `product_comparison`, `technical_specification`, `timeline`, `feature_spotlight`, `device_showcase`, `gallery`, `process_flow`, `data_visualization`, `closing_statement`, and `section_divider`.
- **15 Spatial Camera Moves & Cross-Slide `SceneGraph` (`scripts/camera_engine.py`, `scripts/morph_engine.py`)**: Upgrades all 7 signature Morph archetypes and adds 15 spatial moves (`camera_push_in`, `camera_pull_out`, `parallax`, `match_cut`, `mask_reveal`, `continuous_canvas`, `focus_shift`, `object_orbit`, `depth_transition`, `product_assembly`, `product_disassembly`, `device_screen_zoom`, `seamless_gallery`, `layered_reveal`, `cinematic_typography`).
- **Anti-Ghosting Titles & Idempotent OOXML Animations (`scripts/morph_engine.py`, `scripts/animation_engine.py`)**: `SmartTextMatcher` preserves `!!title` continuity only when headlines match and isolates differing CJK/EN titles so PowerPoint never ghosts strokes mid-transition. Generated `<p:timing>` IDs are tracked in standard `<p:extLst>` manifests supporting `replace`, `merge`, `preserve`, and `clear_generated_animations`.
- **8 Built-In Themes & 15 Visual Materials (`scripts/theme_engine.py`, `scripts/material_engine.py`)**: Supports custom theme JSONs, cross-platform Windows/macOS/Linux font fallback chains without bundling unlicensed fonts, and true multi-layer composited `liquid_glass` (frosted blur, rim refraction, RGB dispersion, directional caustics) with pure-OOXML fallback.
- **Optional Blender 3D & Windows PowerPoint COM (`scripts/blender_renderer.py`, `scripts/export_powerpoint.ps1`)**: Non-destructively normalizes and renders `.blend`, `.glb`, `.gltf`, `.obj`, and `.fbx` models under 3-point studio lighting; injects native `.glb` 3D orbits, `.mp4` videos with poster frames, `.wav` transition foley, and exports PNG/MP4 safely without closing unrelated open presentations.
- **3-Tier Automated QA (`scripts/qa_runner.py`)**: Tier 1 (OOXML namespace verification, rotated OBB & `<p:grpSp>` bounds, composite-aware trajectory crossings), Tier 2 (WCAG 2.1 contrast on rendered PNGs & contact sheets), and Tier 3 (PyAV/FFmpeg transition frame extraction, ghosting & black-frame checks) with bounded auto-fix and JSON/Markdown reports.

---

## Real Output Gallery

> Every deck below is generated from Python scripts in `examples/` and rendered directly by **Microsoft PowerPoint desktop**. Illustrative benchmark numbers are explicitly labeled as **Demo Data**.

| Demo 1: Hardware Launch (`pro_titanium`) | Demo 2: Software Launch (`liquid_glass`) | Demo 3: Academic Defense (`education`) |
|---|---|---|
| [![Demo 1](./docs/previews/demo1_preview.png)](./examples/demo1_hardware_launch/README.md) | [![Demo 2](./docs/previews/demo2_preview.png)](./examples/demo2_software_launch/README.md) | [![Demo 3](./docs/previews/demo3_preview.png)](./examples/demo3_academic_defense/README.md) |
| Blender 3D studio renders + native `.glb` 3D orbit + occluded explode + Bento | Multi-layer optical Liquid Glass + device screen zoom + cross-device sync | CJK anti-ghosting titles + hairline spec table + charts & ablation matrix |
| [Script & PPTX](./examples/demo1_hardware_launch/) | [Script & PPTX](./examples/demo2_software_launch/) | [Script & PPTX](./examples/demo3_academic_defense/) |

Full rendered `.mp4` videos and `.pptx` deliverables are attached to [GitHub Release v2.0.0](https://github.com/libird259/apple-keynote-ppt/releases/tag/v2.0.0).

---

## Quick Install

### macOS / Linux (Bash)

```bash
# OpenAI Codex
git clone https://github.com/libird259/apple-keynote-ppt.git ~/.codex/skills/apple-keynote-ppt
# Or shared agent standard directory:
git clone https://github.com/libird259/apple-keynote-ppt.git ~/.agents/skills/apple-keynote-ppt

# Claude Code
git clone https://github.com/libird259/apple-keynote-ppt.git ~/.claude/skills/apple-keynote-ppt

# Google Antigravity
git clone https://github.com/libird259/apple-keynote-ppt.git ~/.gemini/config/skills/apple-keynote-ppt

# Install core Python dependencies
python3 -m pip install -e ~/.agents/skills/apple-keynote-ppt
```

### Windows (PowerShell)

```powershell
git clone https://github.com/libird259/apple-keynote-ppt.git "$HOME\.codex\skills\apple-keynote-ppt"
git clone https://github.com/libird259/apple-keynote-ppt.git "$HOME\.agents\skills\apple-keynote-ppt"
git clone https://github.com/libird259/apple-keynote-ppt.git "$HOME\.claude\skills\apple-keynote-ppt"
git clone https://github.com/libird259/apple-keynote-ppt.git "$HOME\.gemini\config\skills\apple-keynote-ppt"

python -m pip install -e "$HOME\.agents\skills\apple-keynote-ppt"
```

<details>
<summary>Manual ZIP Install, Update & Uninstall</summary>

- **Manual ZIP**: Download `apple-keynote-ppt-v2.0.0.zip` from [Releases](https://github.com/libird259/apple-keynote-ppt/releases/latest), verify against `SHA256SUMS.txt`, extract into your skill directory, and run `pip install -e .`.
- **Update**: Run `git pull --ff-only` inside the installed skill folder.
- **Uninstall**: Remove the `apple-keynote-ppt` directory.

</details>

---

## Quick Usage

```python
from scripts import CopyMode, DeckBuilder, MotionLevel

deck = DeckBuilder("AetherOne Demo", theme="pro_titanium", copy_mode=CopyMode.PRODUCT_LAUNCH)
deck.render_layout(
    "hero_product",
    {"eyebrow": "FLAGSHIP", "title": "Silence, machined.", "subtitle": "Laminar acoustic hub."},
)
s2 = deck.render_layout(
    "giant_metric",
    {"eyebrow": "DEMO DATA", "metric": "21.4 dBA", "title": "Quiet under sustained load."},
)
deck.add_morph(s2, dur=1050)
deck.add_builds(s2, level=MotionLevel.FOCAL_REVEAL)
deck.save("demo.pptx")
```

Run the 3-tier QA pipeline:

```bash
python scripts/qa_runner.py demo.pptx --out-dir qa_out --auto-fix
```

## Example Prompts

- **Hardware Launch**: `Use apple-keynote-ppt to build a 10-slide pro_titanium product launch deck with an exploded hardware view, native 3D orbit placeholders, and an Apple Bento summary, then run full QA.`
- **Academic Defense**: `Turn these experimental notes into a 10-slide light education-theme defense deck with static legible spec tables and zero CJK title ghosting.`
- **Existing Deck Upgrade**: `Upgrade existing_deck.pptx non-destructively with spatial Morph transitions and post-Morph micro-glide builds, preserving original animations and outputting a QA report.`

---

## 8 Built-In Themes (PowerPoint Rendered)

![8 Built-In Themes Preview](./docs/previews/themes_preview.png)

---

## CJK Title Anti-Ghosting Proof (Real MP4 Frames)

Forcing `!!title` across slides with different headlines causes PowerPoint Morph to blend overlapping CJK strokes mid-transition (`v1` top row). `SmartTextMatcher` (`v2` bottom row) preserves `!!title` only when consecutive titles match and uses slide-unique names when text changes:

![CJK Title Ghosting Before and After](./docs/previews/title_ghosting_ab.png)

---

## Platform Compatibility Matrix

| Capability | Windows | macOS | Linux | Notes |
|---|---|---|---|---|
| Core PPTX / Themes / Layouts / Materials | ✅ | ✅ | ✅ | Pure Python cross-platform |
| Tier 1 OOXML & Trajectory Audit | ✅ | ✅ | ✅ | No Office dependency |
| Tier 2 PNG Visual QA & Contact Sheets | ✅ | ✅ (with PNGs) | ✅ (with PNGs) | Auto-export requires Windows PowerPoint |
| Tier 3 MP4 Dynamic Motion QA | ✅ | ✅ (with MP4) | ✅ (with MP4) | Requires `av` (PyAV) or `ffmpeg` |
| Blender 3D Studio Rendering | ✅ (optional) | ✅ (optional) | ✅ (optional) | Gracefully skipped when absent |
| PowerPoint COM (.glb / MP4 / PNG export) | ✅ (optional) | ❌ | ❌ | Requires desktop PowerPoint on Windows |

---

## Repository Layout

```text
apple-keynote-ppt/
├── SKILL.md                    # Concise skill entrypoint & progressive disclosure index
├── agents/openai.yaml          # Codex UI & invocation metadata
├── pyproject.toml              # Package metadata, pytest & ruff config
├── assets/
│   ├── themes/                 # 8 built-in theme JSON definitions
│   ├── materials/catalog.json  # 15 material specs & fallbacks
│   └── presets/                # Layout & motion level presets
├── references/                 # 10 on-demand design & technical references
├── scripts/                    # Core engines, Blender studio, COM & 3-tier QA
├── examples/                   # 3 reproducible official demos
├── tests/                      # Unit, negative & 10-case regression suites
└── docs/                       # Architecture notes & rendered previews
```

See [architecture.md](./docs/architecture.md) for module dataflow details.

---

## Dependencies

- **Core (pure Python)**: Python `>= 3.10`, `python-pptx >= 1.0.0`, `lxml >= 5.0.0`, `Pillow >= 10.0.0`, `numpy >= 1.26.0`, `PyYAML >= 6.0`
- **Optional Video QA**: `av` (PyAV) or system `ffmpeg`
- **Optional 3D Renders**: Blender `3.6+` / `4.x`
- **Optional Windows Export & 3D COM**: Microsoft PowerPoint desktop on Windows

## FAQ

1. **Does it work without PowerPoint desktop or Blender?**
   Yes. Core `.pptx` generation, all 8 themes, 20 layouts, Liquid Glass compositing, and Tier 1 OOXML auditing run in pure Python on Windows, macOS, and Linux.
2. **Will plain corporate slide requests be forced into dark Apple styling?**
   No. `SKILL.md` explicitly avoids overriding standard corporate requests unless Keynote/Morph aesthetics are requested, and supports crisp light themes (`keynote_light`, `education`).
3. **Does editing an existing `.pptx` overwrite my file or close open PowerPoint windows?**
   No. `DeckBuilder.from_existing()` and `qa_runner.py --auto-fix` protect the source file by default, and `export_powerpoint.ps1` attaches cleanly without closing unrelated presentations.

## Known Limitations

- Native PowerPoint 3D `.glb` injection and automated PNG/MP4 COM export require Windows desktop PowerPoint.
- Certain Tier 2/Tier 3 checks (text truncation, CJK orphan chars, transition collisions) are heuristic and emit contact sheets and transition frame strips for visual verification.
- No unlicensed commercial fonts are bundled; OS fallback chains map safely across Windows, macOS, and Linux.

## Roadmap

- Native OOXML line/scatter/dual-axis chart templates inside `data_visualization`.
- Optional LibreOffice headless PDF/PNG export backend for Tier 2 previews on Linux/macOS.
- Interactive motion-timeline preview helper.

## Contributing & License

Contributions are welcome! See [CONTRIBUTING.md](./CONTRIBUTING.md) and [CHANGELOG.md](./CHANGELOG.md).
Licensed under the [MIT License](./LICENSE) (Copyright © 2026 libird259).
