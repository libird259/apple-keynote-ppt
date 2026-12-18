# RELAY (v3.3.0 Candidate)

> Candidate extension over `v3.2.1 STRATA KINETIC`. Keep `SKILL.md` version at `3.2.1` until final release sign-off.

## Design principles

1. **Follow content, not container boxes**: assign explicit `lead_actor` and normalized `local_anchor` `(u, v)` resolved through crop, scale, rotation, and group transforms via `resolve_anchor_to_slide()`.
2. **One click, one move (Live decks)**: live presenter decks contain `0` bridge slides, `0` auto-advance `advTm` timers, `0` embedded video bridges, and `0` `clickEffect` entrance/exit blockers, preserving `reverse_ok=True` in desktop PowerPoint SlideShow.
3. **Never fabricate continuity**: `check_actor_identity()` rejects decorative prefixes (`!!glow`, `!!bg_`), missing/duplicate names, empty text boxes, and non-3D bitmap `sha1` swaps on stationary geometry.
4. **Local monotony checks**: `audit_continuity()` preserves all 13 legacy metrics while emitting non-blocking `LOCAL_FAMILY_CLUSTER` (e.g. 4+ consecutive `zoom` family beats) and `LOCAL_PACING_FLATNESS` (`>= 5` timed transitions within `<= 100 ms` spread, unmasked by long closing tails), plus separating `declared_timing_summary` from `measured_timing_summary`.

## Mainline RELAY capabilities (verified on Windows PowerPoint 16.0 Build 20625)

| Capability | Public Entrypoint | Verified Limits & Behavior |
| :--- | :--- | :--- |
| **Optical Scan** | `add_optical_scan_slide()`, `compute_scan_crop()`, `measure_optical_scan_drift()` | Dimmed base `::base` + aligned top crop `::scan_win` (`ellipse` default, `rect` fallback). Measured crosshair interior drift: `ellipse` `mean=0.729 px / max=1.414 px`; `rect` `mean=0.397 px / max=1.414 px` (`<= 2.0 px`, 100% coverage). |
| **Canvas Glide** | `add_canvas_glide_chapter()` | 2–6 shared-canvas crop stops with translucent scrims and optional `±4°` overscanned (`1.08x`) graphic tilt that levels to `0°` at reading stops. Pair separately with `inject_scene3d()` (`same sha1`, fixed bounds, `z=0`) for 3D perspective turns. |
| **Type Relay** | `analyze_type_relay()`, `apply_type_relay()` | Slide-wide `set_morph(option=...)` safety classifier inspecting **all** matched text shapes on both slides. Preserves decimals/units (`21.4 dBA`), product codes (`AeroCore S1`), combining marks, and line wraps (`byWord`/`byObject`); allows `byChar` only when safe slide-wide. |
| **Tactile & Optical Layer** | `apply_relay_entrance()`, `add_specular_sheen()`, `add_quiet_ambient_glow()` | Fixed `TimelineAction.scale_cue` to emit `<p:from>/<p:to x="100000">` (`0 px` jump in COM A/B). Secondary entrances use `12–24 px` @ 1080p and `0–60 ms` post-settle delay; sheen/glow disable cleanly without breaking motion or under `reduced_motion=True`. |

## Experimental prototypes (isolated — NOT in default routes)

- **Optical Rack Focus (`exp1_rack_focus`)**: swapping sharp and Gaussian-blurred PNGs across Morph causes mid-transition crossfade ghosting and grayed text contours. Rejected from default routes; use clean opacity/luminance step-down instead.
- **6-Blade Mechanical Iris (`exp2_mechanical_iris`)**: keeps tracked center dial unmasked (`reverse_ok=True`, `min_center_luma=40.3`), but rectangular blade overlaps produce visible seam geometry quirks during arbitrary angles. Remains isolated under `examples/relay/run_p2_experiments.py`.

## QA & Post-save verification

- `verify_saved_relay_pptx(path)` re-opens saved `.pptx` packages to verify real `sha1`, `<a:srcRect>`, `<a:scene3d>`, text runs, and `<p159:morph/@option>`.
- `measure_all_transitions_pts(pptx, mp4)` measures **every** decoded transition window independently (including the final slide) by actual PTS and MAD.
- `check_live_deck_click_discipline(pptx)` enforces 0 bridges, 0 timers, 0 video, and 0 `clickEffect` blockers on live decks.
- `check_duplicate_metric_residue(chart_png)` catches baked numeric residue left inside charts after editable metric lift.
- Untested platforms: macOS PowerPoint, Apple Keynote, PowerPoint Online, LibreOffice Impress.
