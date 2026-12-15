# Architecture Overview (`apple-keynote-ppt` v2.0.0)

```
PresentationBrief / User Content
        │
        ├──► narrative_engine.py   (CopyMode, FactLedger, ClaimEvidenceLink, grounding audit)
        ├──► art_director.py       (ArtDirectionPlan: theme, pacing, layout sequence)
        ├──► theme_engine.py       (8 built-in themes + custom ThemeSpec + OS font stacks)
        │
        ▼
  deck_builder.py (DeckBuilder)
        ├──► layout_catalog.py     (20 layouts + anti-card-fatigue open stages)
        ├──► material_engine.py    (15 components; multi-layer Liquid Glass + OOXML fallback)
        ├──► morph_engine.py       (SceneGraph, SmartTextMatcher, namespace OOXML Morph)
        ├──► camera_engine.py      (15 spatial moves + 7 upgraded Morph archetypes)
        ├──► animation_engine.py   (MotionDirector, 6 MotionLevels, idempotent <p:timing>)
        │
        ├──► [Optional] blender_renderer.py (Studio 3-point RGBA / turntable / exploded)
        └──► [Optional] powerpoint_com.py + export_powerpoint.ps1 (GLB / MP4 / WAV / PNG)
                                  │
                                  ▼
                         qa_runner.py
          ├── Tier 1: audit_structure.py (OOXML, OBB/Group, Morph trajectories)
          ├── Tier 2: audit_visual.py    (WCAG contrast, CJK wrap, contact sheets)
          └── Tier 3: audit_motion.py    (MP4 frame extraction, ghosting, flicker)
```

## Key Invariants
1. **Non-Destructive Input Protection**: `DeckBuilder.from_existing()` and `qa_runner.py --auto-fix` never overwrite the original `.pptx` unless explicitly requested.
2. **Idempotent OOXML**: Repeated `add_morph()`, `add_fade_black()`, and `add_builds()` calls clean up prior tool-generated nodes tracked in `<p:extLst>` without duplicating XML or erasing pre-existing user animations.
3. **Honest Fallbacks**: Blender and Windows PowerPoint COM are strictly optional; core `.pptx` generation, 2D/optical materials, and Tier 1 QA run cross-platform in pure Python.
