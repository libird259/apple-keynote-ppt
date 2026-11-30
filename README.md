# `apple-keynote-ppt` — Apple Keynote Spatial-Morph PowerPoint Skill

An Agent Skill (compatible with **Antigravity**, **OpenAI Codex**, and **Claude Code**) for programmatically building **Apple Keynote Magic-Move `.pptx` decks** with silky spatial Morph transitions (`!!name` deterministic matching), zero-click auto-grouped micro-glide entrance animations, radial light glows, Apple Bento summary grids, native 3D `.glb` orbit morphs, and embedded 60fps videos.

---

## Key Capabilities

- **Two-Layer Hybrid Motion (`scripts/apple_deck_kit.py`)**:
  - **Layer 1**: Deterministic `!!name` `p159:morph` (`byObject`) object matching across consecutive slides (`850–1200 ms`).
  - **Layer 2**: Automatic spatial bounding-box container grouping + post-Morph zero-click `<p:timing>` micro-glide entrance animations (`500 ms` fade + `620 ms` decelerated upward glide).
- **7 Signature Spatial Morph Archetypes (`references/morph_choreography_catalog.md`)**:
  - Occluded hero seed → radial architecture explode
  - Column architecture → `3×2` grid reflow + off-canvas staging
  - Linear state row → non-crossing orbital ring + hidden core bloom
  - Concentric wake ripple + deck-peel dual-phone reveal
  - Off-canvas counter-glide + `-5° → 0°` tilted leveling
  - `2×2` module cards → magnetic Apple Bento summary grid (`AT A GLANCE`)
  - Optional showstopper hollow cutout fly-through & 10-slice accordion shatter
- **Automated Morph & Layout Auditor (`scripts/audit_pptx.py`)**: Detects duplicate `!!` anchor names, edge-bleeding off-canvas shapes, missing Morph XML, and crossing Morph trajectories in pure Python, plus generates review contact sheets.
- **PowerPoint COM Helper (`scripts/com_media_and_export.ps1`)**: Embeds 1080p60 MP4 promo films with poster frames, exports `1600×900` slide PNGs, or renders MP4 deck previews on Windows.

---

## Quick Install

Clone directly into your agent's skills folder:

```bash
# Antigravity / Shared Agent Standard
git clone https://github.com/libird259/-ppt.git ~/.agents/skills/apple-keynote-ppt

# OpenAI Codex
git clone https://github.com/libird259/-ppt.git ~/.codex/skills/apple-keynote-ppt

# Antigravity Global Config
git clone https://github.com/libird259/-ppt.git ~/.gemini/config/skills/apple-keynote-ppt
```

## Requirements

- Python 3.10+ with `python-pptx`, `lxml`, `Pillow`
- Optional (Windows): Microsoft PowerPoint desktop for COM PNG/video export & `.glb` 3D model injection

## License

MIT
