"""Render the matched Sona studio plates or a 240-frame dolly in background Blender."""

import math
import runpy
import sys
from pathlib import Path

import bpy
from mathutils import Vector

if not bpy.app.background:
    raise RuntimeError("Use a separate background Blender process with --factory-startup")
args = sys.argv[sys.argv.index("--") + 1 :]
if len(args) != 2 or args[1] not in ("frames", "plates", "proof"):
    raise ValueError("Expected -- output-directory frames|plates|proof")
A = Path(args[0]).resolve()
A.mkdir(parents=True, exist_ok=True)
model = Path(__file__).resolve().parents[1] / "directed" / "sona_model.py"
amber = runpy.run_path(str(model))["amber"]
C = bpy.context
S = C.scene
for item in S.objects:
    if item.name.startswith("Cube") and item.location.z > 0.221:
        item["group"] = "bars"
    elif item.location.z > 0.209:
        item["group"] = "display"
    elif item.location.z > 0.02:
        item["group"] = "wheel"
    elif item.location.z > -0.1:
        item["group"] = "ring"
    else:
        item["group"] = "base"
items = list(S.objects)
for grp in ["bars", "display", "wheel", "ring", "base"]:
    subset = [ob for ob in list(S.objects) if ob["group"] == grp]
    bpy.ops.object.select_all(action="DESELECT")
    for ob in subset:
        ob.select_set(True)
    bpy.context.view_layer.objects.active = subset[0]
    bpy.ops.object.convert(target="MESH")
    bpy.ops.object.join()
    C.object.name = grp
    bpy.ops.object.transform_apply(location=True, rotation=True, scale=True)
G = {o.name: o for o in S.objects}
print(list(G), flush=True)
S.render.engine = "CYCLES"
S.cycles.samples = 36
S.cycles.use_denoising = True
S.cycles.max_bounces = 5
S.cycles.use_adaptive_sampling = True
S.render.resolution_percentage = 100
S.render.image_settings.file_format = "PNG"
S.render.image_settings.color_mode = "RGBA"
S.render.film_transparent = True
S.view_settings.view_transform = "AgX"
S.view_settings.look = "AgX - Medium High Contrast"
prefs = C.preferences.addons["cycles"].preferences
for kind in ["OPTIX", "CUDA"]:
    try:
        prefs.compute_device_type = kind
        prefs.get_devices()
        if any(d.type == kind for d in prefs.devices):
            for device in prefs.devices:
                device.use = device.type == kind
            S.cycles.device = "GPU"
            break
    except (TypeError, RuntimeError):
        continue
S.world = bpy.data.worlds.new("Room")
S.world.color = (0.075, 0.085, 0.1)


def aim(ob, p):
    ob.rotation_euler = (Vector(p) - ob.location).to_track_quat("-Z", "Y").to_euler()


def lamp(loc, energy, w, h, c):
    data = bpy.data.lights.new("Panel", "AREA")
    obj = bpy.data.objects.new("Panel", data)
    S.collection.objects.link(obj)
    obj.location = loc
    aim(obj, (0, 0, 0))
    data.shape = "RECTANGLE"
    data.size = w
    data.size_y = h
    data.energy = energy
    data.color = c
    return obj


L = [
    lamp((-2.1, -1.5, 3.1), 190, 3.8, 0.72, (1, 0.94, 0.86)),
    lamp((1, 3, 2.1), 92, 2.5, 0.32, (0.6, 0.78, 1)),
    lamp((3.8, -0.25, 1.2), 155, 0.33, 3, (1, 0.65, 0.38)),
    lamp((-3.7, 0.6, 1.3), 104, 0.54, 4, (0.6, 0.76, 1)),
    lamp((0.9, -4, 1.2), 48, 0.64, 3.4, (1, 0.93, 0.82)),
]
bpy.ops.object.camera_add()
cam = C.object
S.camera = cam
cam.data.type = "ORTHO"


def place(alt, theta, span, target=(0, 0, 0), dist=6):
    cam.location = (
        Vector(target)
        + Vector((math.sin(theta) * math.cos(alt), -math.cos(theta) * math.cos(alt), math.sin(alt))) * dist
    )
    aim(cam, target)
    cam.data.ortho_scale = span


def show(names):
    for k, v in G.items():
        v.hide_render = k not in names


def shoot(name, w, h, samples=32):
    S.cycles.samples = samples
    S.render.resolution_x = w
    S.render.resolution_y = h
    S.render.filepath = str(A / (name + ".png"))
    bpy.ops.render.render(write_still=True)
    print("OK", name, flush=True)


S.render.use_persistent_data = True
S.render.fps = 60
S.render.image_settings.compression = 10
S.cycles.max_bounces = 4
S.render.film_transparent = True
show(G)
W = 40 / 3
cx = 8.855
r0 = 2.12 * W / 5.43


def stage(i):
    t = i / 239
    u = t * t * t * (10 + t * (-15 + 6 * t))
    theta = -1.07 * (1 - u)
    alt = 0.13 + 0.235 * u + 0.22 * math.sin(math.pi * u)
    cam.data.shift_x = (0.5 - cx / W) * u
    target = (0.59 * math.sin(theta) * (1 - u) ** 2, -0.59 * math.cos(theta) * (1 - u) ** 2, 0.089 * (1 - u))
    place(alt, theta, 1.43 * (r0 / 1.43) ** u, target)
    x = -1.45 + 2.53 * (0.75 * u + 0.25 * t)
    L[-1].location = (3.8 * math.sin(x), -3.8 * math.cos(x), 1.15)
    aim(L[-1], (0, 0, 0))
    L[-1].data.energy = 64 + 80 * math.sin(math.pi * u) ** 2
    cam.data.shift_y = 0


if args[1] == "frames":
    if S.cycles.device == "GPU" and prefs.compute_device_type == "OPTIX":
        S.cycles.denoiser = "OPTIX"
    print("device", S.cycles.device, [(d.type, d.use) for d in prefs.devices], flush=True)
    for i in range(240):
        name = f"dolly_{i:04d}"
        if (A / (name + ".png")).is_file():
            continue
        stage(i)
        shoot(name, 1920, 1080, 10)
elif args[1] == "proof":
    for i in [0, 119, 239]:
        stage(i)
        shoot(f"dolly_{i:04d}", 1920, 1080, 16)
else:
    stage(239)
    cam.data.shift_x = 0
    place(0.365, 0, 2.12)
    for k in ["wheel", "base", "ring", "display"]:
        show([k, "bars"] if k == "display" else [k])
        shoot(k, 1980, 1220, 28)
    show(["ring"])
    sh = amber.node_tree.nodes["Principled BSDF"]
    sh.inputs["Emission Strength"].default_value = 0
    sh.inputs["Base Color"].default_value = (0.013, 0.013, 0.015, 1)
    shoot("ringoff", 1980, 1220, 26)
    sh.inputs["Base Color"].default_value = (0.98, 0.15, 0.003, 1)
    sh.inputs["Emission Color"].default_value = (0.98, 0.095, 0.002, 1)
    sh.inputs["Emission Strength"].default_value = 5.4
    shoot("ringon", 1980, 1220, 26)
