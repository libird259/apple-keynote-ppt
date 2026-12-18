# 36 Spatial Relay Transitions Catalog (`apple-keynote-ppt` v3.2.1)

See [Graphite](./graphite.md) to use a custom photograph with IDs 13–18, 20 and 34–36.

Every transition ID below is implemented in `scripts/choreography_engine.py`, exported via `assets/presets/transitions_36.json`, verified in `tests/test_transitions_36.py`, and demonstrated in `examples/transition_gallery/`.

| # | Transition ID | Category | Implementation Mode | Bridge Slide | Typical Duration |
|---|---|---|---|---|---|
| 01 | `hero_to_feature` | A. Subject Handoff | Native Morph + Occluded Seeds | No | 1050 ms |
| 02 | `feature_to_detail` | A. Subject Handoff | Native Morph | No | 1050 ms |
| 03 | `detail_to_overview` | A. Subject Handoff | Native Morph + Off-canvas Stage | No | 1050 ms |
| 04 | `object_to_object` | A. Subject Handoff | Native Morph (Shared Carrier) | No | 950 ms |
| 05 | `object_to_typography` | A. Subject Handoff | Native Morph + Timeline | No | 1000 ms |
| 06 | `typography_to_object` | A. Subject Handoff | Native Morph + Occluded Subject | No | 1050 ms |
| 07 | `radial_explode` | B. Assembly | Native Morph + Occluded Seeds | No | 1150 ms |
| 08 | `magnetic_assembly` | B. Assembly | Native Morph Convergence | No | 1100 ms |
| 09 | `layer_separation` | B. Assembly | Six registered pictures | No | 1100 ms |
| 10 | `stack_peel` | B. Assembly | Native Morph | No | 1050 ms |
| 11 | `stack_collapse` | B. Assembly | Native Morph | No | 1000 ms |
| 12 | `bento_magnetic_merge` | B. Assembly | Native Morph (Quad-Aligned) | No | 1150 ms |
| 13 | `infinite_push_in` | C. Camera Continuity | Native Morph (Crop/Scale) | No | 1150 ms |
| 14 | `infinite_pull_out` | C. Camera Continuity | Native Morph (Crop/Scale) | No | 1150 ms |
| 15 | `continuous_horizontal_pan` | C. Camera Continuity | Native Morph (Virtual Panorama) | No | 1050 ms |
| 16 | `continuous_vertical_scroll` | C. Camera Continuity | Native Morph (Vertical Scroll) | No | 1050 ms |
| 17 | `diagonal_camera_travel` | C. Camera Continuity | Native Morph | No | 1050 ms |
| 18 | `multi_layer_parallax` | C. Camera Continuity | Native Morph (Two picture depths) | No | 1050 ms |
| 19 | `orbit_camera` | C. Camera Continuity | Native paired GLB poses plus PNG fallback | No | 1150 ms |
| 20 | `portal_zoom` | C. Camera Continuity | Native picture geometry | No | 1200 ms |
| 21 | `device_to_fullscreen` | D. UI & Device | Native Morph | No | 1100 ms |
| 22 | `fullscreen_to_device` | D. UI & Device | Native Morph | No | 1100 ms |
| 23 | `cross_device_handoff` | D. UI & Device | Native Morph (Shared UI Carrier) | No | 1100 ms |
| 24 | `ui_element_extraction` | D. UI & Device | Native Morph + Occluded Child | No | 1050 ms |
| 25 | `ui_element_reintegration` | D. UI & Device | Native Morph | No | 1050 ms |
| 26 | `wake_ripple` | D. UI & Device | Native Morph (Radial Wave Ring) | No | 1150 ms |
| 27 | `number_to_chart` | E. Data & Structure | Native Morph | No | 1050 ms |
| 28 | `chart_to_metric` | E. Data & Structure | Native Morph | No | 1050 ms |
| 29 | `list_to_orbit` | E. Data & Structure | Native Morph (Cartesian->Radial) | No | 1150 ms |
| 30 | `grid_to_architecture` | E. Data & Structure | Native Morph + Delayed Connectors | No | 1050 ms |
| 31 | `timeline_to_feature` | E. Data & Structure | Native Morph | No | 1050 ms |
| 32 | `architecture_to_product` | E. Data & Structure | Four modules into a physical product | No | 1100 ms |
| 33 | `foreground_wipe` | F. Advanced Reveal | Bridge-Assisted Morph (`advTm=50`) | Yes* | 750 ms |
| 34 | `split_gate` | F. Advanced Reveal | Native picture halves | No | 1100 ms |
| 35 | `accordion_reveal` | F. Advanced Reveal | Native picture crops | No | 1100 ms |
| 36 | `shape_mask_expansion` | F. Advanced Reveal | Native Morph Scale Expansion | No | 1050 ms |

> \* `foreground_wipe` inserts an auto-advancing Bridge Slide when `allow_bridge_slides=True and not strict_slide_count`, falling back cleanly to a single-step full-pass wipe when slide count is locked.

## Lookup & Usage in Python

```python
from scripts import DeckBuilder, list_transitions, get_transition_spec

print(list_transitions())  # All 36 IDs
spec = get_transition_spec("radial_explode")
deck = DeckBuilder(theme="keynote_dark")
sa, sb, bridges = deck.transition(effect="radial_explode", actor="aerocore")
```
