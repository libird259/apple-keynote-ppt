# Demo 1: AetherOne Hardware Product Launch

- **Theme**: `pro_titanium`
- **Choreography Highlights**: Occluded subsystem seed explode, Blender 4.5 3D studio renders (`hero_float`, `macro`, `exploded`), native PowerPoint `.glb` 3D orbit Morph across consecutive slides, companion mobile `device_showcase`, and Apple Bento summary grid.
- **Note**: All acoustic and thermal benchmark figures (`21.4 dBA`, `-4.8 °C`, etc.) are illustrative demo data.

![Demo 1 Preview](../../docs/previews/demo1_preview.png)

## Reproduce
```bash
# Pure-Python build (cross-platform)
python examples/demo1_hardware_launch/build_demo.py

# With Blender 3D studio renders + Windows PowerPoint COM (.glb orbit, .wav SFX, PNG/MP4 export)
python examples/demo1_hardware_launch/build_demo.py --with-blender --with-com
```
