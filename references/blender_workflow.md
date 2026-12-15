# Optional Blender 3D Studio Workflow (`scripts/blender_renderer.py`)

Blender integration is **completely optional**. When Blender is unavailable (or `AKP_DISABLE_BLENDER=1`), all PPTX generation, themes, materials, and QA continue normally.

## Supported Inputs (Non-Destructive)
- `.blend`, `.glb`, `.gltf`, `.obj`, `.fbx`
- Invoked with `blender --background --factory-startup --python <worker.py>`.
- Original user files and materials are never modified or overwritten.

## Automated Studio Pipeline
1. **Normalize**: Compute world bounding box and scale uniformly to `2.0 m` centered at origin.
2. **3-Point Studio Rig**: Key light (warm), Fill light (cool), Rim light (edge separation).
3. **Auto-Framing Camera**: Aimed according to mode with `film_transparent = True` RGBA output.
4. **Render Modes**:
   - `hero_float`: Clean 3/4 floating studio hero PNG.
   - `multi_angle`: 4 consistent camera views (`front`, `three_quarter`, `side`, `top_angle`).
   - `macro`: 85 mm shallow depth-of-field detail shot.
   - `turntable`: 360° sequence (`turn_000.png..`) + optional FFmpeg `turntable.mp4`.
   - `exploded`: In-memory radial/vertical separation of sub-meshes for hardware breakdowns.

## Native PowerPoint 3D `.glb` Orbits
For real-time interactive 3D rotation inside PowerPoint desktop, inject `.glb` models across consecutive Morph slides via `powerpoint_com.run_com_pipeline(..., models_3d=[...])` with distinct `rx`, `ry`, `rz` angles.
