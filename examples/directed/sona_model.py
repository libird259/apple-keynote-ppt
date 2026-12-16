"""Generate an original audio jog wheel with Blender. Run with --factory-startup -b."""

import math
import sys
from pathlib import Path

import bpy

bpy.ops.wm.read_factory_settings(use_empty=True)


def surface(name, rgb, metal, rough, light=0):
    material = bpy.data.materials.new(name)
    material.use_nodes = True
    shader = material.node_tree.nodes.get("Principled BSDF")
    shader.inputs["Base Color"].default_value = (*rgb, 1)
    shader.inputs["Metallic"].default_value = metal
    shader.inputs["Roughness"].default_value = rough
    if light:
        shader.inputs["Emission Color"].default_value = (*rgb, 1)
        shader.inputs["Emission Strength"].default_value = light
    return material


steel = surface("Satin titanium", (0.54, 0.51, 0.45), 0.94, 0.24)
bright = surface("Diamond cut edge", (0.8, 0.78, 0.73), 1, 0.13)
black = surface("Black ceramic", (0.022, 0.026, 0.031), 0.37, 0.26)
glass = surface("Smoked display", (0.005, 0.006, 0.008), 0.33, 0.145)
amber = surface("Vermilion", (0.98, 0.081, 0.009), 0.12, 0.26, 1.15)
ivory = surface("Warm white", (0.91, 0.91, 0.87), 0.25, 0.37, 0.56)
grey = surface("Etched scale", (0.19, 0.2, 0.22), 0.32, 0.4)


def disc(name, radius, z, h, bevel, mat):
    bpy.ops.mesh.primitive_cylinder_add(vertices=256, radius=radius, depth=h, location=(0, 0, z))
    ob = bpy.context.object
    ob.name = name
    ob.data.materials.append(mat)
    mod = ob.modifiers.new("Lapped edge", "BEVEL")
    mod.width = bevel
    mod.segments = 6
    ob.modifiers.new("Normals", "WEIGHTED_NORMAL")
    for face in ob.data.polygons:
        face.use_smooth = True
    return ob


def inset(angle, radius, z, size, mat, b=0.001):
    bpy.ops.mesh.primitive_cube_add(size=1, location=(radius * math.sin(angle), -radius * math.cos(angle), z))
    ob = bpy.context.object
    ob.dimensions = size
    bpy.ops.object.transform_apply(location=False, rotation=False, scale=True)
    ob.rotation_euler.z = angle
    ob.data.materials.append(mat)
    mod = ob.modifiers.new("Round", "BEVEL")
    mod.width = b
    mod.segments = 3
    ob.modifiers.new("Normals", "WEIGHTED_NORMAL")
    return ob


disc("Isolation foot", 0.892, -0.225, 0.052, 0.019, black)
disc("Base", 1, -0.15, 0.14, 0.045, steel)
disc("Shadow gap", 0.963, -0.07, 0.09, 0.019, black)
disc("Light guide", 0.967, -0.059, 0.008, 0.003, amber)
disc("Knurled sleeve", 0.979, 0.066, 0.209, 0.014, steel)
for i in range(172):
    inset(i * math.tau / 172, 0.978, 0.066, (0.024, 0.024, 0.19), steel, 0.009)
disc("Polished reveal", 0.989, 0.172, 0.035, 0.015, bright)
disc("Crown", 0.982, 0.193, 0.038, 0.016, steel)
disc("Dial", 0.908, 0.211, 0.008, 0.003, black)
disc("Glass", 0.673, 0.216, 0.013, 0.006, glass)
for i in range(96):
    strong = i % 4 == 0
    inset(
        i * math.tau / 96,
        0.805,
        0.216,
        (0.009 if strong else 0.005, 0.093 if strong else 0.039, 0.002),
        ivory if strong else grey,
    )
inset(2.4, 0.808, 0.219, (0.029, 0.16, 0.006), amber)
for i in range(57):
    x = (i - 28) * 0.018
    h = 0.018 + 0.33 * math.exp(-10 * x * x) * (0.15 + 0.85 * math.sin(25 * x + 0.4) ** 2) * (
        0.49 + 0.51 * math.cos(71 * x) ** 2
    )
    bar = inset(0, 0, 0.224, (0.009, h, 0.003), amber if i < 34 else ivory)
    bar.location.x = x


if __name__ == "__main__":
    out = Path(sys.argv[sys.argv.index("--") + 1]).resolve()
    out.parent.mkdir(exist_ok=True, parents=True)

    bpy.ops.object.select_all(action="SELECT")
    # Bake the bevels into one GLB mesh, keeping distinct material slots.
    bpy.ops.object.convert(target="MESH")
    bpy.ops.object.join()
    bpy.context.object.name = "Sona Dial"
    bpy.ops.export_scene.gltf(filepath=str(out), export_format="GLB")
