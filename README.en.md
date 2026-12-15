# Apple Keynote PPT (`apple-keynote-ppt` v2.1.0)

[简体中文](./README.md) | English

[![Release](https://img.shields.io/github/v/release/libird259/apple-keynote-ppt?color=2997FF&label=Release)](https://github.com/libird259/apple-keynote-ppt/releases/latest)
[![CI](https://github.com/libird259/apple-keynote-ppt/actions/workflows/ci.yml/badge.svg)](https://github.com/libird259/apple-keynote-ppt/actions/workflows/ci.yml)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-30D158)](./LICENSE)

An AI agent skill for **OpenAI Codex**, **Claude Code**, and **Google Antigravity** focused on **Motion Continuity**—building **editable `.pptx` presentations** where visual subjects continuously move, split, assemble, zoom, and hand off focus across slides, verified by Blender 4.5 studio renders, Microsoft PowerPoint COM playback/video export, and 3-tier automated QA.

---

## Motion Continuity Highlight Reel (PowerPoint Rendered)

> 🎬 **Authentic Output Notice**: Both the preview below and `motion_continuity_highlight_reel.mp4` in [Release v2.1.0](https://github.com/libird259/apple-keynote-ppt/releases/tag/v2.1.0) are edited strictly from **Microsoft PowerPoint Office 16 COM (`CreateVideo -UseTimings`, 720p, 30 fps)** exports (combining Blender 4.5 Cycles OptiX renders and native `.glb` 3D embeds) with **zero fabricated post-production effects**.

![PowerPoint Rendered Motion Continuity Reel](./docs/previews/v21_highlight_reel.gif)

---

## Before / After: v2.0.0 vs v2.1.0 Subject Continuity

Independent XML auditing of v2.0.0 found only **4 of 25 transitions (16.0%)** paired non-decorative visual subjects across adjacent slides. v2.1.0 introduces cross-slide `ActorRegistry`, `ContinuityEngine`, `ChoreographyEngine`, and `TransitionPlanner`:

![v2.0.0 vs v2.1.0 Subject Motion Continuity Comparison](./docs/previews/continuity_ab_v21.png)

| Deck | v2.0.0 Continuity | v2.1.0 Continuity | Subject Matches | Longest Chain | Bridge Slides |
|---|---|---|---|---|---|
| **AeroCore S1 Showcase (New Flagship)** | — | **100.0% (20/20)** | **43** | **8 slides (`!!aerocore_hero`)** | 1 (auto-advance) |
| **Demo 1: Hardware Launch (AetherOne)** | 22.2% (2/9) | **100.0% (9/9)** | **19** | **7 slides** | 0 |
| **Demo 2: Software Launch (LumenFlow)** | 28.6% (2/7) | **100.0% (7/7)** | **13** | **5 slides** | 0 |
| **Demo 3: Academic Defense (Education)** | 0.0% (0/9) | **88.9% (8/9)** | **8** | **4 slides (balanced pace)** | 0 |

---

## Key Capabilities in v2.1.0

- **Motion Continuity Engine (`actor_registry.py`, `continuity_engine.py`, `transition_planner.py`)**: Plans cross-slide visual chains prior to rendering, tracks persistent actors, z-order relationships, and `1->N` / `N->1` handoffs via `deck.transition()`, `deck.handoff()`, `deck.sequence()`, and 4 `MotionIntensity` levels (`minimal`, `balanced`, `cinematic`, `showcase`).
- **36 Spatial Relay Transitions (`choreography_engine.py`, [transition_gallery.md](./references/transition_gallery.md))**: Executable generators, naming contracts, and fallbacks across 6 categories (Subject Handoff, Assembly, Camera Continuity, UI & Device, Data & Structure, Advanced Reveals).
- **5-Stage Timelines & OOXML Easings (`motion_timeline.py`)**: Supports `with_previous`, `after_previous`, `stagger`, `cascade`, `synchronized_finish`, and OOXML `accel`/`decel` + 3-keyframe overshoot `<p:animScale><p:tavLst>`.
- **Bridge Slide System (`BridgeSlideManager`, `LogicalPageMap`)**: Inserts `advClick="0" advTm="50"` intermediate states so multi-beat transitions run on a single click—verified in live PowerPoint SlideShow COM and strictly blocked when `strict_slide_count=True`.
- **13-Metric Anti-Gaming Continuity Audit (`transition_audit.py`)**: Excludes `!!glow*`, chrome, footers, page numbers, stationary items, and full-canvas static backdrops; checks trajectories with nested/convergent exemptions.
- **5-State QA & 10-Keyframe Motion Inspection (`qa_runner.py`, `audit_motion.py`)**: Separates `PASS`, `FAIL`, `PARTIAL` (never claims `PASS` when PNG/MP4 checks are skipped), `SKIPPED`, and `NEEDS_VISUAL_REVIEW`; extracts `0%..100%` + `t_text` keyframes with 3-level ghosting classification (`RISK` / `SUSPECTED` / `CONFIRMED`).

---

## Flagship Showcase & Official Demos

> All previews below are generated reproducibly by `examples/` scripts and rendered through **Microsoft PowerPoint desktop**. Illustrative numbers are clearly labeled as Demo Data.

| Flagship: AeroCore S1 (Blender Cycles OptiX) | Demo 1: Hardware Launch (`pro_titanium`) | Demo 2: Software Launch (`liquid_glass`) | Demo 3: Academic Defense (`education`) |
|---|---|---|---|
| [![AeroCore Showcase](./docs/previews/showcase_preview.png)](./examples/motion_showcase/build_motion_showcase.py) | [![Demo 1](./docs/previews/demo1_preview.png)](./examples/demo1_hardware_launch/README.md) | [![Demo 2](./docs/previews/demo2_preview.png)](./examples/demo2_software_launch/README.md) | [![Demo 3](./docs/previews/demo3_preview.png)](./examples/demo3_academic_defense/README.md) |
| 20 beats · 8-slide hero chain · M1 PCB & OLED macros · native `.glb` · Bridge auto-advance | 9/9 continuous pairs · native `.glb` 3D orbit · occluded explode · Bento | 7/7 continuous pairs · multi-layer optical Liquid Glass · desktop/phone handoff | 8/9 restrained pairs · hairline spec table · charts & ablation comparison |

Download full `.pptx` deliverables and rendered `.mp4` previews from [GitHub Release v2.1.0](https://github.com/libird259/apple-keynote-ppt/releases/tag/v2.1.0).

---

## 36-Transition Gallery & Native Compatibility

Explore all 36 standalone `.pptx` files under [`examples/transition_gallery/`](./examples/transition_gallery/) and full contracts in [transition_gallery.md](./references/transition_gallery.md):

<details>
<summary>Expand PowerPoint-rendered Before / After gallery for all 6 transition categories (01–36)</summary>

| A. Subject Handoff (01–06) | B. Assembly & Disassembly (07–12) |
|---|---|
| ![Category A](./docs/previews/transitions_cat_A.png) | ![Category B](./docs/previews/transitions_cat_B.png) |

| C. Camera Continuity (13–20) | D. UI & Device Handoff (21–26) |
|---|---|
| ![Category C](./docs/previews/transitions_cat_C.png) | ![Category D](./docs/previews/transitions_cat_D.png) |

| E. Data & Structure Relay (27–32) | F. Advanced Reveals (33–36) |
|---|---|
| ![Category E](./docs/previews/transitions_cat_E.png) | ![Category F](./docs/previews/transitions_cat_F.png) |

</details>

### PowerPoint Native Capabilities & Honest Fallbacks

| Effect Class | Mechanism | Editable | Honest Limitation / Fallback |
|---|---|---|---|
| **1-to-1 Move / Scale / Crop** | Native `<p159:morph>` | ✅ 100% | Native support for translation, resize, and image crop interpolation |
| **1-to-N Explode / N-to-1 Converge** | Native Morph + Occluded Seeds (`z_seed < z_core`) | ✅ 100% | PowerPoint Morph matches 1-to-1 IDs only; implemented cleanly via stacked occluded seeds & non-crossing vectors |
| **Multi-Stage Wipes / Sequences** | Bridge Slides (`advClick="0" advTm="50"`) | ✅ 100% | Auto-plays on single presenter click; falls back cleanly to 1-step when `strict_slide_count=True` |
| **3D Orbit / Portal Mask** | Windows COM `.glb` 3D / Blender PNG / Alpha Aperture PNG | ⚠️ 3D or PNG | Native `.glb` 3D rotation requires Windows PowerPoint; headless fallback uses Blender studio PNGs |
| **Staggers & Subtle Overshoot** | OOXML `<p:timing>` (`accel`/`decel`, `<p:tavLst>`) | ✅ 100% | PowerPoint Morph has no per-object delay or cubic-Bezier handles; staggers compile into `<p:timing>` or Bridge Slides |

---

## Motion Continuity Python API Example

```python
from scripts import DeckBuilder, MotionIntensity, audit_continuity

deck = DeckBuilder(
    "AeroCore Briefing",
    theme="keynote_dark",
    motion_intensity=MotionIntensity.CINEMATIC,
)

scenes = deck.sequence(
    scenes=[
        {"title": "Hero Reveal", "actor": "aerocore", "effect": "hero_to_feature"},
        {"title": "Zoom Inside", "actor": "aerocore", "effect": "infinite_push_in"},
        {"actor": "aerocore", "effect": "device_to_fullscreen", "is_bridge": True, "duration_ms": 420},
        {"title": "Fullscreen Telemetry", "actor": "aerocore", "effect": "device_to_fullscreen"},
    ],
    mode="continuous",
    advance="single_click",
)

_, sb, _ = deck.handoff(
    source_actor="aerocore",
    target_actors=["mic", "heatsink", "impeller", "thread"],
    effect="radial_explode",
    source_slide=scenes[-1],
    stagger_ms=65,
)
deck.transition(source=sb, effect="magnetic_assembly", actor="aerocore")
deck.save("continuity_demo.pptx")

print(audit_continuity("continuity_demo.pptx")["metrics"])
```

---

## Quick Install

### macOS / Linux (Bash)

```bash
git clone https://github.com/libird259/apple-keynote-ppt.git ~/.codex/skills/apple-keynote-ppt
# Shared / Claude Code / Antigravity paths:
# ~/.agents/skills/apple-keynote-ppt | ~/.claude/skills/apple-keynote-ppt | ~/.gemini/config/skills/apple-keynote-ppt
python3 -m pip install -e ~/.codex/skills/apple-keynote-ppt
```

### Windows (PowerShell)

```powershell
git clone https://github.com/libird259/apple-keynote-ppt.git "$HOME\.codex\skills\apple-keynote-ppt"
# Shared / Claude Code / Antigravity paths:
# "$HOME\.agents\skills\apple-keynote-ppt" | "$HOME\.claude\skills\apple-keynote-ppt" | "$HOME\.gemini\config\skills\apple-keynote-ppt"
python -m pip install -e "$HOME\.codex\skills\apple-keynote-ppt"
```

<details>
<summary>Manual ZIP Install, Update & Uninstall</summary>

- **Manual ZIP**: Download `apple-keynote-ppt-v2.1.0.zip` from [Release v2.1.0](https://github.com/libird259/apple-keynote-ppt/releases/tag/v2.1.0), verify `SHA256SUMS.txt`, extract into your skills directory, and run `pip install -e .`.
- **Update**: `git pull --ff-only`.
- **Uninstall**: Delete the `apple-keynote-ppt` directory.

</details>

---

## Architecture, Dependencies & License

- **Core (pure Python)**: Python `>= 3.10`, `python-pptx >= 1.0.0`, `lxml >= 5.0.0`, `Pillow >= 10.0.0`, `numpy >= 1.26.0`, `PyYAML >= 6.0`.
- **Optional**: `av` (PyAV) or `ffmpeg` (Tier 3 video QA), Blender `3.6+`/`4.5+` (3D product renders), Windows Microsoft PowerPoint (COM export, `-VerifySlideShow`, `.glb`/video embed).
- Contributions are welcome ([CONTRIBUTING.md](./CONTRIBUTING.md) · [CHANGELOG.md](./CHANGELOG.md)). Licensed under [MIT License](./LICENSE) (Copyright © 2026 libird259).
