# Material & Visual Component System (`scripts/material_engine.py`)

All 15 visual components are cataloged in `assets/materials/catalog.json` (`list_materials()`, `get_material_spec(name)`).

## Liquid Glass Architecture (`material="liquid_glass"`)
Rather than drawing a flat semi-transparent rectangle, `render_liquid_glass_png()` composites:
1. Sampled backdrop patch (or theme-harmonic mesh gradient).
2. Gaussian frosted blur (`blur_radius_px`).
3. Rim radial refraction displacement (`refraction_px`) + RGB edge chromatic dispersion (`dispersion_px`).
4. Top-left directional caustic & internal top specular sheen.
5. Soft feathered drop shadow + crisp dual-ring bevel highlight.

The glass plate (`!!id::glass`) is placed **behind** 100% native editable PowerPoint text. Pass `native_only=True` for pure OOXML gradient + alpha fallback shapes.

## Complete 15-Component Registry
- **Optical Surfaces**: `liquid_glass`, `frosted_glass`
- **Physical Surfaces**: `metallic_surface`, `titanium`, `iridescent_gradient`
- **Depth & Rim**: `soft_shadow`, `edge_highlight`
- **Backdrops & Lighting**: `mesh_gradient`, `noise_texture`, `atmospheric_glow`, `volumetric_light`
- **Typography, Devices & Masks**: `gradient_typography`, `device_mockup` (`phone`/`tablet`/`laptop`/`desktop`), `floating_product`, `rounded_image_mask`
