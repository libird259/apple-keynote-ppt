# Spatial Camera Language (`scripts/camera_engine.py`)

`CameraEngine` coordinates 15 named camera and spatial moves with honest implementation boundaries:

| Move | Implementation Mode | Native Editable? | Honesty / Fidelity Note |
|---|---|---|---|
| `camera_push_in` | `native_morph` | Yes | 2.5D scale-up + peripheral edge drift |
| `camera_pull_out` | `native_morph` | Yes | 2.5D scale-down revealing surrounding cards |
| `parallax` | `native_morph` | Yes | Differential `0.35×` / `1.0×` / `1.55×` translation across depth planes |
| `match_cut` | `native_morph` | Yes | Shared `!!` anchor bridging context cut |
| `mask_reveal` | `native_morph` | Yes | Geometric cutout expansion (feathered alpha wipes require pre-rendered MP4) |
| `continuous_canvas` | `native_morph` | Yes | Synchronized multi-object pan across canvas |
| `focus_shift` | `native_morph` | Yes | Scale, elevation, and glow swap (optical bokeh requires pre-blurred PNGs) |
| `object_orbit` | `native_3d_glb` | Yes (COM) | **True 3D rotation** via `.glb` (`Model3D.RotationX/Y/Z`) or Blender turntable MP4; never faked with 2D skew |
| `depth_transition` | `native_morph` | Yes | Layered foreground recede + occluded background advance |
| `product_assembly` | `native_morph` | Yes | Separated parts converging to unified chassis |
| `product_disassembly` | `native_morph` | Yes | Core chassis expanding radially into subsystem nodes |
| `device_screen_zoom` | `native_morph` | Yes | Composite `!!dev::frame` + `!!dev::screen` zoom to full stage |
| `seamless_gallery` | `native_morph` | Yes | Monotonic horizontal card strip glide |
| `layered_reveal` | `native_morph` | Yes | Stacked planes fanning horizontally across slide |
| `cinematic_typography` | `native_morph` | Yes | Scale/position Morph on identical text anchors (no stroke ghosting) |

```python
from scripts import CameraEngine

plan = CameraEngine().plan_move("device_screen_zoom", tag="app")
```
