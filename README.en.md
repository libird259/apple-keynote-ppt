# PRISM · Apple Keynote PPT

**Release 3.5.0** · [PRISM guide](./references/prism.md) · [Aura demo](./examples/prism/build_prism.py)

[Runtime ZIP](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.5.0/apple-keynote-ppt-v3.5.0-runtime.zip) · [Optional examples](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.5.0/apple-keynote-ppt-v3.5.0-examples.zip) · [Checksums](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.5.0/SHA256SUMS.txt)

**RELAY maintenance update** · Edit the visible source and save, then run `python -m scripts.qa_runner deck.pptx --auto-fix --out-dir synced` or drop the file on [sync_deck.cmd](./scripts/sync_deck.cmd) on Windows. Check the reported copy and any conflicts before presenting. This release also improves report choreography and scrolling screenshots. The AeroCore showcase below was recorded with v3.3.0.

**[RELAY · Follow a single number](./references/relay.md)** A card leaves the phone, moves beside the chart and hands the stage to the editable 21.4 dBA reading. The software example follows 14.2 ms from the scan window to the headline. All data is illustrative.

[![RELAY · AeroCore S1](./docs/previews/relay.gif)](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.3.0/relay-chapter.mp4)

[20-slide live](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.3.0/aerocore_s1_relay_live.pptx) · [Timed deck](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.3.0/aerocore_s1_relay_recorded.pptx) · [Six-slide chapter](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.3.0/aerocore_s1_6slide_relay_live.pptx) · [Full video](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.3.0/aerocore-relay.mp4) · [Software deck](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.3.0/software_relay_demo.pptx) · [Software video](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.3.0/software-relay.mp4)

The preview comes from Windows desktop PowerPoint. Wait for the move to settle before advancing. The live decks contain no timed slides or video bridges.

**[STRATA KINETIC](./references/strata_kinetic.md)** turns a single interface in perspective. In the five-slide manual deck, four picture layers rotate together using native 3D Morph. Choose the video bridge deck or film for staggered depth separation.

[![STRATA camera preview](./docs/previews/strata.gif)](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.2.1/strata.mp4)

[Pure rotation](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.2.1/rotation.pptx) · [Native rotation](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.2.1/strata-live.pptx) · [PowerPoint export](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.2.1/strata-powerpoint.mp4) · [Video bridge deck](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.2.1/strata-bridge.pptx) · [1080p60 film](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.2.1/strata.mp4) · [All downloads](https://github.com/libird259/apple-keynote-ppt/releases/tag/v3.2.1)

[Vela interaction demo](./examples/prism/build_vela.py) follows text targets, slider drags, switch feedback and a glass export menu. Native slides have editable captions and optional slide links. The Fluid movie recalculates backdrop refraction for every moving frame. The sample uses Windows Chinese OCR, Microsoft YaHei and PyAV.

```powershell
python examples/prism/build_vela.py --export --check-live --fluid --depth
```

Follow an image from gallery to detail and expand a button into an editable menu. Generate live, reduced-motion and timed presentations. Check the moving subject in decoded video.

```powershell
python examples/prism/build_prism.py --out-dir build/prism
python -m scripts.prism_pipeline build/prism/aura/story.json --export --check-live
```

The second command needs Windows PowerPoint and PyAV or FFmpeg. Use `--refresh` after changing fonts or Office versions. Aura is a fictional app.

[NOCTURNE camera guide](./references/nocturne.md) · [Hardware example](./examples/directed/build_nocturne.py)

Move from the rim to a dial, then pull back into editable title text. Choose left or right title space, manual paging or a reduced-motion still.

[简体中文](./README.md) | English

[![Release](https://img.shields.io/github/v/release/libird259/apple-keynote-ppt?color=2997FF&label=Release)](https://github.com/libird259/apple-keynote-ppt/releases/latest)
[![CI](https://github.com/libird259/apple-keynote-ppt/actions/workflows/ci.yml/badge.svg)](https://github.com/libird259/apple-keynote-ppt/actions/workflows/ci.yml)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-30D158)](./LICENSE)

Build editable product launches, demos and talks in PowerPoint with Codex, Claude Code or Antigravity.

[v3.1.1 automated camera demo](./examples/directed/build_camera_demo.py) · [16-slide live deck](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.1/fan-live.pptx) · [Timed deck](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.1/fan.pptx) · [PowerPoint recording](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.1/fan.mp4)

## Sona Dial · Finding two bars in a live recording

The waveform parts to reveal the metal rim. The camera pulls back, holds the dial in place, then pushes into its knurling. This continuous excerpt comes from a 23-slide concept launch.

[![From the recording to the dial](./docs/previews/sona-v31.gif)](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.0/sona.mp4)

[1080p60 film](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.0/sona.mp4) · [Side by side](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.0/comparison.mp4) · [Timed deck](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.0/sona.pptx) · [Live deck](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.0/sona-live.pptx) · [Media pack](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.0/sona-media.zip)

The show uses 21 Morph transitions and one verified movie handoff. The live deck includes notes and three listening cues. Use desktop PowerPoint with Morph support.

[Rebuild and review](./references/motion_review.md) · [Use your own GLB](./references/kinetics.md) · [Earlier native-only deck and model](https://github.com/libird259/apple-keynote-ppt/releases/tag/v3.0.0)

[Watch three directed examples](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.0.0/director.mp4) · [Download their decks and storyboards](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.0.0/director-examples.zip)

## Automatic direction

Use `DeckBuilder.from_brief(brief)` for a live deck or add `auto_advance=True` for timed playback. The director checks actual picture and value movement and reserves reading time for dense slides. See the [guide](./references/art_direction.md) and [three worked examples](./examples/directed/build_directed.py).

## 36 transitions · Selected moves

[![Watch the 1080p highlights](./docs/previews/launch.gif)](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/highlights.mp4)

[20-second cut](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/highlights.mp4) · [11 comparisons](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/before_after.mp4) · [60 fps Blender original](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/arc60.mp4) · [Full gallery](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/transition_gallery_36.zip)

24 presets use new component studies, editable waveforms, dials and charts. Open the video for full frame rate.

## Graphite · 60 fps master

[![AeroCore graphite edition](./docs/previews/graphite.gif)](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/graphite.mp4)

[1080p video](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/graphite.mp4) · [7-slide film edition](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/graphite.pptx) · [6-slide live edition](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/graphite_native.pptx) · [Reduced motion](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/graphite_reduced.pptx) · [Comparison](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/before_after.mp4) · [36 examples](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/transition_gallery_36.zip)

The master conforms PowerPoint animation to 60 fps and restores all 240 original Blender frames. Six editable parts move across the first five slides. Slide 6 embeds a four-second 60 fps Blender macro shot and advances automatically to a matching end frame. The live edition uses native Morph without a movie. A separate reduced-motion deck uses short dissolves.

[Use your own pictures](./references/graphite.md) with ten native picture transitions. Each crop can be readjusted in PowerPoint.

## v2.1.1 native 3D and extended showcase

[Six-slide demo](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.1.1/aerocore_relay_zh.mp4) · [PPTX](./examples/motion_showcase/aerocore_relay_zh.pptx)

The first four slides use six individually replaceable Blender renders from one camera. The final pair rotates a shared embedded GLB between native PowerPoint poses. Other viewers may display stills.

| Use | Files | Playback |
|---|---|---|
| Presenting live | [20 slides](./examples/motion_showcase/aerocore_s1_live.pptx) | No automatic bridge. Tested forward and back, 3 → 4 → 3 |
| Recording | [21 slides](./examples/motion_showcase/aerocore_s1_motion_showcase.pptx) · [Full video](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.1.1/aerocore_s1_motion_showcase.mp4) | One click advances 3 → 4 → 5. A single Previous returned to slide 5 in our test |

The full showcase has 19 visible handoffs in 19 content transitions and a longest uninterrupted run of five slides. Entries and exits alone do not qualify. These measurements describe geometry. The product and readings are illustrative. See [validation notes](./docs/validation-2.1.1.md).

## Key Capabilities in v3.5.0

**MOTIF** uses content and recent motion to stage numeric handoffs, columns, steps and picture changes in `from_brief`. The audit flags repeated page sweeps and uniform timing. The explicit catalog retains all 36 transitions. Automatic selection uses a compatible subset.

**FOLIO** distinguishes text covers, parallel items, ordered steps, comparisons and closing statements. Default briefs support text handoffs and stable image identity across slides. Check playback. Quiet modes and unsupported boundaries can still fade.

**CADENCE** matches shared quantities and terms and compares layout choices across adjacent slides. Use `metrics` for values with units, `specs` for label/value pairs and `table` for rows including a header. Tables stay editable. Split dense tables and keep images, chart series and animated titles on separate slides. A boundary can still fade when no reliable anchor exists. Partial video coverage is reported as `PARTIAL`.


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
| 20 beats · 5-slide longest run · M1 PCB & OLED macros · native `.glb` · Bridge auto-advance | 9/9 continuous pairs · native `.glb` 3D orbit · occluded explode · Bento | 7/7 continuous pairs · multi-layer optical Liquid Glass · desktop/phone handoff | 8/9 restrained pairs · hairline spec table · charts & ablation comparison |

Download full `.pptx` deliverables and rendered `.mp4` previews from [GitHub Release v2.1.1](https://github.com/libird259/apple-keynote-ppt/releases/tag/v2.1.1).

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
| **1-to-1 Move / Scale / Crop** | Native `<p159:morph>` | Editable | Native support for translation, resize, and image crop interpolation |
| **1-to-N Explode / N-to-1 Converge** | Native Morph + Occluded Seeds (`z_seed < z_core`) | Editable | PowerPoint Morph matches 1-to-1 IDs only; implemented cleanly via stacked occluded seeds & non-crossing vectors |
| **Multi-Stage Wipes / Sequences** | Bridge Slides (`advClick="0" advTm="50"`) | Editable | Auto-plays on single presenter click; falls back cleanly to 1-step when `strict_slide_count=True` |
| **3D Orbit / Portal Mask** | Windows COM `.glb` 3D / Blender PNG / Alpha Aperture PNG | ⚠️ 3D or PNG | Tested on Windows PowerPoint. Other viewers may show the embedded fallback pictures |
| **Staggers & Subtle Overshoot** | OOXML `<p:timing>` (`accel`/`decel`, `<p:tavLst>`) | Editable | PowerPoint Morph has no per-object delay or cubic-Bezier handles; staggers compile into `<p:timing>` or Bridge Slides |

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

**Split packages** — Extract `*-runtime.zip` into the skills directory. From `apple-keynote-ppt`, run `python -m pip install -e .` and `python -m scripts.qa_runner --check-env`. For example builds, offline previews or tests, extract the matching `*-examples.zip` into the same parent directory. The archives have no files in common.

Run `python .github/package_skill.py` from a Git checkout to produce both ZIPs and checksums under `build/dist/`. The runtime retains assets used by the built-in transitions. Links to optional examples in runtime documentation point to GitHub.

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

- **Manual ZIP**: Download `apple-keynote-ppt-v3.5.0-runtime.zip` from [Release v3.5.0](https://github.com/libird259/apple-keynote-ppt/releases/tag/v3.5.0), verify `SHA256SUMS.txt`, extract into your skills directory, and run `pip install -e .`.
- **Update**: `git pull --ff-only`.
- **Uninstall**: Delete the `apple-keynote-ppt` directory.

</details>

---

## Architecture, Dependencies & License

- **Core (pure Python)**: Python `>= 3.10`, `python-pptx >= 1.0.0`, `lxml >= 5.0.0`, `Pillow >= 10.0.0`, `numpy >= 1.26.0`, `PyYAML >= 6.0`.
- **Optional**: `av` (PyAV) or `ffmpeg` (Tier 3 video QA), Blender `3.6+`/`4.5+` (3D product renders), Windows Microsoft PowerPoint (COM export, `-VerifySlideShow`, `.glb`/video embed).
- Contributions are welcome ([CONTRIBUTING.md](./CONTRIBUTING.md) · [CHANGELOG.md](./CHANGELOG.md)). Licensed under [MIT License](./LICENSE) (Copyright © 2026 libird259).
