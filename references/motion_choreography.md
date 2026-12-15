# Motion Choreography & Rhythm (`scripts/animation_engine.py`, `scripts/morph_engine.py`)

## 6 Motion Levels (`MotionLevel`)
| Level | Morph Dur | Fade / Glide | Best For |
|---|---|---|---|
| `static_read` | `650 ms` | None | Dense technical specs, reduced-motion reading |
| `subtle_entrance` | `780 ms` | `360 ms` / `420 ms` (`0.012`) | Data visualization, closing slides |
| `standard_switch` | `900 ms` | `460 ms` / `560 ms` (`0.020`) | Process flows, timelines, comparisons |
| `spatial_reflow` | `1050 ms` | `500 ms` / `620 ms` (`0.026`) | Bento mosaics, grid reflows |
| `focal_reveal` | `1120 ms` | `540 ms` / `680 ms` (`0.032`) | Device showcases, before/after contrasts |
| `hero_launch` | `1200 ms` | `580 ms` / `740 ms` (`0.036`) | Flagship product openers, exploded reveals |

Pass `DeckBuilder(reduced_motion=True)` to clamp entrance builds to subtle fade-only motion with zero spatial displacement.

## 7 Upgraded Spatial Morph Archetypes
1. `occluded_seed_explode`: Hide child cards strictly inside an opaque foreground silhouette (`z_seed < z_occluder`), then fan outward symmetrically.
2. `columns_to_grid_reflow`: Reflow column modules into a `3×2` grid while flying off-canvas slot 6 smoothly into place.
3. `linear_to_orbital_ring`: Map a linear row clockwise into an orbital ring using non-crossing slot assignment (`SceneGraph.assign_non_crossing_slots`).
4. `wake_ripple_deck_peel`: Expand a concentric ring halo while peeling a secondary device mockup out from behind.
5. `counter_glide_tilt_level`: Glide a `-5°` tilted hero display from off-canvas left to `0°` level while detail cards arrive from off-canvas right.
6. `cards_to_bento_mosaic`: Snap `2×2` module cards + off-canvas strips into an asymmetric Apple Bento mosaic.
7. `portal_flythrough_and_shatter`: Scale a hollow cutout portal `14×` or separate 10 `+0.012"` anti-seam slices (use sparingly).

## Idempotent OOXML Animation Management
- `add_morph(..., mode="replace"|"preserve")` and `add_builds(..., mode="replace"|"merge"|"preserve")` never insert duplicate XML nodes.
- Generated `cTn` IDs are tracked inside `<p:extLst><p:ext uri="{A9E4B17C-4D32-4C61-8A40-9F7A52C1B801}">` so `clear_generated_animations(slide)` removes only tool-generated animations and leaves existing user animations intact.
- Composite siblings use `::` naming (`!!phone::frame`, `!!phone::screen`) so independent numbered cards (`!!mod_1` vs `!!mod_2`, `!!bento_a` vs `!!bento_b`) are always audited for trajectory crossings.
