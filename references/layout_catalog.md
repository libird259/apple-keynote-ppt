# 20-Layout Catalog (`scripts/layout_catalog.py`)

Render any layout via `deck.render_layout(name, content)`:
```python
from scripts import DeckBuilder

deck = DeckBuilder("Example", theme="keynote_dark")
deck.render_layout("hero_product", {"eyebrow": "FLAGSHIP", "title": "Precision airflow.", "subtitle": "Acoustic hub prototype."})
```

| # | Layout Key | Visual Ratio | Recommended Motion | Avoid |
|---|---|---|---|---|
| 1 | `hero_product` | 65% hero+space / 20% type / 15% glow | `HERO_LAUNCH` + `camera_push_in` | Boxing hero in a rounded card |
| 2 | `macro_detail` | 60% macro / 25% space / 15% callouts | `FOCAL_REVEAL` + `camera_push_in` | Low-res upscaled crops |
| 3 | `giant_typography` | 35% type / 65% space | `STANDARD_SWITCH` + `cinematic_typography` | Card borders around display text |
| 4 | `giant_metric` | 45% numeral / 40% space / 15% context | `FOCAL_REVEAL` + `match_cut` | 4+ competing giant metrics |
| 5 | `exploded_view` | 40% core / 40% nodes / 20% space | `HERO_LAUNCH` + `occluded_seed_explode` | Crossing connector lines |
| 6 | `cinematic_split` | 50% media / 30% copy / 20% margins | `STANDARD_SWITCH` + `parallax` | Dense 5-bullet walls on both halves |
| 7 | `before_after` | 45% before / 45% after / 10% gap | `FOCAL_REVEAL` + `focus_shift` | Unmatched measurement units |
| 8 | `full_bleed` | 85% media / 15% overlay scrim | `SUBTLE_ENTRANCE` + `mask_reveal` | Unscrimmed text on busy photos |
| 9 | `bento_grid` | 75% asymmetric grid / 25% margins | `SPATIAL_REFLOW` + `cards_to_bento_mosaic` | Using Bento on every slide |
| 10 | `ambient_minimal` | 25% type / 75% canvas | `SUBTLE_ENTRANCE` + `depth_transition` | Cluttered badges or sidebars |
| 11 | `product_comparison` | 70% columns / 30% margins | `STANDARD_SWITCH` + `continuous_canvas` | 8-column micro-font matrices |
| 12 | `technical_specification` | 65% hairline rows / 35% margins | `STATIC_READ` | Wrapping each row in heavy cards |
| 13 | `timeline` | 55% track / 45% margins | `STANDARD_SWITCH` + `continuous_canvas` | >6 milestones per row |
| 14 | `feature_spotlight` | 55% panel / 30% copy / 15% space | `FOCAL_REVEAL` + `focus_shift` | Mixing 3 unrelated features |
| 15 | `device_showcase` | 55% device / 30% copy / 15% space | `FOCAL_REVEAL` + `device_screen_zoom` | Stretched screenshot aspect ratios |
| 16 | `gallery` | 70% media frames / 30% margins | `STANDARD_SWITCH` + `seamless_gallery` | Mismatched frame aspect ratios |
| 17 | `process_flow` | 60% stages / 40% margins | `STANDARD_SWITCH` + `linear_to_orbital_ring` | Tangled diagonal arrows |
| 18 | `data_visualization` | 60% chart / 25% insight / 15% space | `SUBTLE_ENTRANCE` | Missing units or ungrounded claims |
| 19 | `closing_statement` | 30% type / 70% space | `SUBTLE_ENTRANCE` | Dumping summary tables on close |
| 20 | `section_divider` | 30% type / 70% space | `STANDARD_SWITCH` + `match_cut` | Body paragraphs on divider |

Machine-readable metadata for every layout is stored in `assets/presets/layouts.json`.
