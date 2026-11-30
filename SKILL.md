---
name: apple-keynote-ppt
description: >-
  Build Apple-Keynote-grade PowerPoint (.pptx) presentations with silky Magic-Move spatial Morph
  transitions (`!!name` object matching), auto-grouped micro-glide entrance animations (`<p:timing>`),
  radial atmospheric glows, Apple Bento summary grids, native 3D `.glb` orbit morphs, transition SFX,
  and embedded 60fps videos. Compatible with both Antigravity and Codex. Activate whenever the user
  asks to create, redesign, or upgrade a PPT/slide deck with Apple-style design, smooth Morph
  transitions, defense slides, or launch keynote visuals.
---

# Apple Keynote Spatial-Morph PowerPoint Skill (`apple-keynote-ppt`)

Create **Apple Keynote-caliber `.pptx` decks** programmatically in Python (`python-pptx` + `lxml` OOXML + optional PowerPoint COM polish) that feel like live software motion rather than static bullet slides.

---

## Core Motion Architecture: Two-Layer Hybrid Choreography

A genuine Apple Keynote slide transition combines **two distinct animation layers** that never fight each other:

1. **Layer 1 — Deterministic `!!` Spatial Morph (`p159:morph option="byObject"`)**
   - Prefix persistent actors across Slide `N` and Slide `N+1` with **`!!`** (e.g., `!!esp_chip`, `!!hw_key`, `!!pill1`, `!!web_main_f`, `!!web_main_p`, `!!bento_a`).
   - PowerPoint's Morph solver force-matches identical `!!` shape names 1-to-1 regardless of position, scale, aspect ratio, corner radius, fill gradient, or rotation (`850–1200 ms`).
   - Keepchrome/ambient anchors (`!!glow1`, `!!eyebrow`, `!!title`, `!!foot`, `!!num`) named consistently so atmospheric light drifts smoothly from slide to slide instead of flashing.
2. **Layer 2 — Auto-Grouped Post-Morph Micro-Glide (`<p:timing>` `afterEffect`)**
   - Fresh text labels, data bars, and connector arrows on Slide `N+1` must **NOT** carry `!!` names (morphing unrelated paragraphs creates ugly text scrambling).
   - Instead, `add_builds(slide)` in [apple_deck_kit.py](./scripts/apple_deck_kit.py) automatically assigns every non-`!!` child shape to its enclosing card container (by bounding-box containment) or horizontal row, puts connector lines last, and injects a zero-click `afterEffect` entrance (`500 ms` fade + `620 ms` decelerated `0.026` upward micro-glide, staggered `40–120 ms` per card).
   - Result: **Cards fly & morph into position first, then crisp typography glides effortlessly into place inside them—with zero extra mouse clicks.**

Read the full spatial choreography recipes before designing slide layouts:
- 7 signature Morph archetypes, Apple Bento grid math, design tokens & speaker-pause rules: [morph_choreography_catalog.md](./references/morph_choreography_catalog.md)

---

## Mandatory 6-Step Deck Production Workflow

### Step 1: Narrative & Rhythm Planning (Don't Over-Stunt Every Slide!)
- Structure a 15–20 slide deck into **3–4 narrative acts** with **5–7 signature Spatial Morph climaxes** (`1050–1200 ms`) interspersed with calm, high-legibility content slides (`850 ms` gentle Morph).
- Embed `[⏸ 翻下页停1秒 · <动作提示>]` directly into `notes_slide` on every Setup slide so the live presenter pauses half a second after clicking to let judges admire the transition.
- **One Slide = One Big Idea**: Replace dense paragraphs with monumental gradient numerals (`84–210 pt`), clean comparison tables, state flows, and culminate in a **Signature Apple Bento Grid** (`AT A GLANCE`) right before the Thank-You slide.

### Step 2: Author Deck Using `apple_deck_kit.py`
Import or copy primitives from [apple_deck_kit.py](./scripts/apple_deck_kit.py):
- `DeckBuilder(theme="dark" | "light")`: Pre-configured `13.333" × 7.5"` (`16:9`) canvas with dual-script font locking (`a:latin` Segoe UI/SF + `a:ea` Microsoft YaHei/PingFang + `spc` tracking + inline `<a:gradFill>` text gradients).
- `glow(slide, cx, cy, r, hex_color, alpha, slot)`: True OOXML circular `<a:path path="circle">` radial light nebula (`rotWithShape="1"`, fading smoothly to `0%` alpha by `68%` radius so rectangular shape bounds are never visible).
- `rect()`, `round_pic()`, `phone()` (paired `!!tag_f` bezel + `!!tag_p` screenshot), `eyebrow()`, `title()`, `footer()`.
- `add_morph(slide, dur)` & `add_builds(slide)` applied at the end of deck generation.

### Step 3: Enforce the 4 Golden Rules of Seamless Morph Staging
1. **Zero Duplicate `!!` Names on the Same Slide**: Never put two shapes with the same `!!name` on one slide—PowerPoint falls back to heuristic matching and scrambles trajectories.
2. **Occluded Seeding (`z_seed < z_occluder` & `bbox_seed ⊆ bbox_occluder`)**: When hiding cards on Slide `N` so they "explode" out of a hero object on Slide `N+1`, create the hidden cards **before** (underneath) an opaque region of the hero object, strictly smaller than its opaque bounds. Never rely on `alpha=0` shapes sitting in open background.
3. **Clean Off-Canvas Staging**: When flying elements in from outside the frame, place their entire bounding box strictly outside `[0, 13.333] × [0, 7.5]` (e.g., `x <= -w - 0.3` or `x >= 13.6`, `y >= 7.8`).
4. **Non-Crossing Trajectories**: When morphing `K` items from a row/grid into a ring or new grid, assign `!!pill1..K` in **clockwise / monotonic spatial order** so motion paths never intersect in the center.

### Step 4: Run Automated Structural & Morph Audit (`audit_pptx.py`)
Run [audit_pptx.py](./scripts/audit_pptx.py) immediately after saving `.pptx`:
```powershell
python .agents/skills/apple-keynote-ppt/scripts/audit_pptx.py path/to/deck.pptx
```
Fix **100% of reported errors/warnings**:
- Duplicate `!!` names on a single slide,
- Partially visible off-canvas shapes bleeding across `[0, 13.333] × [0, 7.5]` edges,
- Crossing `!!` morph trajectories between Slide `N` and `N+1`,
- Unintended card overlaps or clipped text boxes.

### Step 5: Optional Native 3D `.glb`, Video `.mp4` & Cinema `.wav` Injection
When PowerPoint desktop is installed on Windows, use [com_media_and_export.ps1](./scripts/com_media_and_export.ps1) (note: PowerPoint COM automation may require running outside the sandbox if COM access is restricted):
- **Embed 1080p60 Promo Video**: `AddMediaObject2` with crisp poster frame, `PlayOnEntry = $true` (or click-to-play full-bleed), and `PlayFullScreen`.
- **Interactive PBR 3D Hardware Orbit**: `Add3DModel("model.glb")` named `!!model_3d` across consecutive Morph slides with distinct `Model3D.RotationX / RotationY / RotationZ`—PowerPoint interpolates true 3D turntable orbits smoothly in real time!
- **Subtle Transition Foley**: `SlideShowTransition.SoundEffect.ImportFromFile("whoosh.wav")`.

### Step 6: Mandatory Visual Slide Inspection Loop
1. Export all slides to `1600×900` PNGs via [com_media_and_export.ps1](./scripts/com_media_and_export.ps1) and assemble contact sheets via `audit_pptx.py --contact-sheet`.
2. Inspect the contact sheets **and key hero/Bento slides at 1:1** using `read_file` to verify alignment, contrast, CJK line breaks, image aspect ratios, and visual hierarchy before delivering to the user.
