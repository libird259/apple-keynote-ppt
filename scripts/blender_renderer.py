"""Optional headless Blender 3D studio rendering & `.glb` showcase integration."""

from __future__ import annotations

import hashlib
import json
import math
import os
import shutil
import subprocess
import sys
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

if not __package__:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
    __package__ = "scripts"

from .exceptions import BlenderUnavailableError, InvalidParameterError

SUPPORTED_3D_EXTENSIONS = {".blend", ".glb", ".gltf", ".obj", ".fbx"}


@dataclass
class BlenderRenderResult:
    """Structured result returned by headless Blender studio rendering."""

    mode: str
    source_model: str
    output_dir: str
    images: list[str] = field(default_factory=list)
    turntable_mp4: str | None = None
    blender_version: str = ""
    engine: str = ""
    motion_mp4: str | None = None


def detect_blender() -> str | None:
    """Locate a usable Blender binary on Windows, macOS, or Linux, or return None."""
    if os.environ.get("AKP_DISABLE_BLENDER", "").strip() in ("1", "true", "TRUE"):
        return None
    env_bin = os.environ.get("BLENDER_BIN", "").strip()
    if env_bin and Path(env_bin).is_file():
        return env_bin

    on_path = shutil.which("blender")
    if on_path:
        return on_path

    candidates: list[Path] = []
    pf = Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Blender Foundation"
    if pf.is_dir():
        for sub in sorted(pf.glob("Blender*"), reverse=True):
            exe = sub / "blender.exe"
            if exe.is_file():
                candidates.append(exe)
    candidates.extend(
        [
            Path("/Applications/Blender.app/Contents/MacOS/Blender"),
            Path("/usr/bin/blender"),
            Path("/usr/local/bin/blender"),
        ]
    )
    for c in candidates:
        if c.is_file():
            return str(c)
    return None


def _build_worker_script(cfg: dict[str, Any]) -> str:
    """Generate a self-contained Blender Python script executed under `--factory-startup`."""
    cfg_json = json.dumps(cfg)
    return f"""import json, math, os, sys
from pathlib import Path
import bpy
from mathutils import Vector

CFG = json.loads({cfg_json!r})
src = Path(CFG["model_path"])
ext = src.suffix.lower()
out_dir = Path(CFG["output_dir"])
out_dir.mkdir(parents=True, exist_ok=True)
mode = CFG["mode"]
res_x, res_y = int(CFG["width"]), int(CFG["height"])
samples = int(CFG["samples"])
engine_req = CFG["engine"]

if ext == ".blend":
    bpy.ops.wm.open_mainfile(filepath=str(src))
else:
    bpy.ops.wm.read_factory_settings(use_empty=True)
    if ext in (".glb", ".gltf"):
        bpy.ops.import_scene.gltf(filepath=str(src))
    elif ext == ".obj":
        bpy.ops.wm.obj_import(filepath=str(src))
    elif ext == ".fbx":
        bpy.ops.import_scene.fbx(filepath=str(src))

scene = bpy.context.scene
mesh_objs = [o for o in scene.objects if o.type == "MESH"]
if not mesh_objs:
    raise RuntimeError(f"No mesh objects found in {{src}}")

# Non-destructive world bounds calculation
pts = []
for obj in mesh_objs:
    for corner in obj.bound_box:
        pts.append(obj.matrix_world @ Vector(corner))

min_v = Vector((min(p.x for p in pts), min(p.y for p in pts), min(p.z for p in pts)))
max_v = Vector((max(p.x for p in pts), max(p.y for p in pts), max(p.z for p in pts)))
center = (min_v + max_v) * 0.5
extent = max_v - min_v
max_dim = max(extent.x, extent.y, extent.z, 1e-4)
scale_factor = 2.0 / max_dim

pivot = bpy.data.objects.new("AKP_Studio_Pivot", None)
scene.collection.objects.link(pivot)
roots = set()
for obj in mesh_objs:
    while obj.parent is not None:
        obj = obj.parent
    roots.add(obj)
for obj in roots:
    obj.parent = pivot
pivot.location = -center * scale_factor

pivot.scale = (scale_factor, scale_factor, scale_factor)
bpy.context.view_layer.update()

# Configure studio world & transparent film
world = scene.world or bpy.data.worlds.new("AKP_Studio_World")
scene.world = world
world.use_nodes = True
bg = world.node_tree.nodes.get("Background")
if bg:
    bg.inputs[0].default_value = (0.04, 0.045, 0.055, 1.0)
    bg.inputs[1].default_value = 0.65

scene.render.film_transparent = True
scene.render.resolution_x = res_x
scene.render.resolution_y = res_y
scene.render.resolution_percentage = 100
scene.render.image_settings.file_format = "PNG"
scene.render.image_settings.color_mode = "RGBA"

if engine_req == "CYCLES":
    scene.render.engine = "CYCLES"
    scene.cycles.device = "CPU"
    scene.cycles.samples = samples
    scene.cycles.use_adaptive_sampling = True
    scene.cycles.use_denoising = True
    scene.cycles.max_bounces = 4
else:
    avail = {{item.identifier for item in scene.render.bl_rna.properties["engine"].enum_items}}
    scene.render.engine = "BLENDER_EEVEE_NEXT" if "BLENDER_EEVEE_NEXT" in avail else "BLENDER_EEVEE"
    if hasattr(scene, "eevee"):
        scene.eevee.taa_render_samples = max(16, samples)

try:
    scene.view_settings.view_transform = "AgX"
except Exception:
    scene.view_settings.view_transform = "Filmic"

# Remove pre-existing lights/cameras only in imported scenes to build clean 3-point studio lighting
if ext != ".blend":
    for obj in list(scene.objects):
        if obj.type in ("LIGHT", "CAMERA"):
            bpy.data.objects.remove(obj, do_unlink=True)

def add_area_light(name, loc, target, energy, size, color):
    ldata = bpy.data.lights.new(name=name, type="AREA")
    ldata.energy = energy
    ldata.size = size
    ldata.color = color
    lobj = bpy.data.objects.new(name, ldata)
    scene.collection.objects.link(lobj)
    lobj.location = Vector(loc)
    direction = Vector(target) - lobj.location
    lobj.rotation_euler = direction.to_track_quat("-Z", "Y").to_euler()
    return lobj

# Key, Fill, Rim 3-point studio rig
add_area_light("AKP_Key", (3.2, -3.0, 2.8), (0, 0, 0), 220.0, 2.2, (1.0, 0.98, 0.95))
add_area_light("AKP_Fill", (-3.5, -2.2, 1.4), (0, 0, 0), 95.0, 3.0, (0.82, 0.90, 1.0))
add_area_light("AKP_Rim", (-0.6, 3.4, 2.4), (0, 0, 0), 180.0, 1.8, (0.90, 0.96, 1.0))

cam_data = bpy.data.cameras.new("AKP_Cam")
cam_data.lens = float(CFG.get("lens_mm", 55.0))
cam = bpy.data.objects.new("AKP_Cam", cam_data)
scene.collection.objects.link(cam)
scene.camera = cam

def aim_cam(loc, target=(0.0, 0.0, 0.0)):
    cam.location = Vector(loc)
    direction = Vector(target) - cam.location
    cam.rotation_euler = direction.to_track_quat("-Z", "Y").to_euler()

rendered = []

if mode == "dolly":
    import runpy
    shoot = runpy.run_path(CFG["dolly_script"])["shoot"]
    rendered = shoot(scene, cam, pivot, extent * scale_factor, add_area_light, CFG, out_dir)
elif mode == "hero_float":
    aim_cam((2.75, -2.95, 1.45), (0, 0, 0))
    fp = out_dir / "hero_float.png"
    scene.render.filepath = str(fp)
    bpy.ops.render.render(write_still=True)
    rendered.append(str(fp))
elif mode == "macro":
    cam_data.lens = 75.0
    cam_data.dof.use_dof = True
    cam_data.dof.focus_distance = 2.65
    cam_data.dof.aperture_fstop = 3.2
    aim_cam((1.85, -2.10, 1.42), (0.0, 0.0, 0.48))
    fp = out_dir / "macro_detail.png"
    scene.render.filepath = str(fp)
    bpy.ops.render.render(write_still=True)
    rendered.append(str(fp))
elif mode == "multi_angle":
    angles = [
        ("front", (0.0, -3.6, 0.65)),
        ("three_quarter", (2.75, -2.95, 1.45)),
        ("side", (3.6, 0.0, 0.75)),
        ("top_angle", (1.9, -2.1, 2.9)),
    ]
    for label, loc in angles:
        aim_cam(loc, (0, 0, 0))
        fp = out_dir / f"angle_{{label}}.png"
        scene.render.filepath = str(fp)
        bpy.ops.render.render(write_still=True)
        rendered.append(str(fp))
elif mode == "turntable":
    n_frames = CFG["turntable_frames"]
    scene.render.fps = CFG["fps"]
    scene.render.fps_base = 1
    scene.render.use_persistent_data = True
    scene.frame_start, scene.frame_end = 0, n_frames - 1
    if hasattr(scene.render, "use_motion_blur"):
        scene.render.use_motion_blur = True
        scene.render.motion_blur_shutter = 0.42
    # Spin the centered rig, including its source-origin compensation.
    spin = bpy.data.objects.new("AKP_Turntable", None)
    scene.collection.objects.link(spin)
    pivot.parent = spin
    for i in range(-1, n_frames + 1):
        spin.rotation_euler.z = 2.0 * math.pi * i / n_frames
        spin.keyframe_insert(data_path="rotation_euler", index=2, frame=i)
    # Keep even the diagonals of a non-square model inside the camera gate.
    cam_data.sensor_fit = "HORIZONTAL"
    radius = math.hypot(extent.x, extent.y) * scale_factor / 2
    half_z = extent.z * scale_factor / 2
    pitch = 0.31
    depth = radius * math.cos(pitch) + half_z * math.sin(pitch)
    rise = radius * math.sin(pitch) + half_z * math.cos(pitch)
    fit = depth + max(radius, rise * res_x / res_y) * cam_data.lens / 18 * 1.08
    aim_cam((0.0, -fit * math.cos(pitch), fit * math.sin(pitch)))
    for i in range(n_frames):
        scene.frame_set(i)
        fp = out_dir / f"turn_{{i:03d}}.png"
        scene.render.filepath = str(fp)
        bpy.ops.render.render(write_still=True)
        rendered.append(str(fp))
elif mode == "exploded":
    # Radially & vertically separate sub-meshes cleanly in memory (source file stays untouched)
    for idx_m, obj in enumerate(mesh_objs):
        mesh_center = sum((Vector(c) for c in obj.bound_box), Vector((0, 0, 0))) / 8.0
        offset_dir = Vector((mesh_center.x, mesh_center.y, mesh_center.z + (idx_m - len(mesh_objs) * 0.5) * 0.25))
        if offset_dir.length < 1e-4:
            offset_dir = Vector((0, 0, 1))
        obj.location = obj.location + offset_dir.normalized() * 0.42
    bpy.context.view_layer.update()
    aim_cam((3.3, -3.5, 1.85), (0, 0, 0))
    fp = out_dir / "exploded_view.png"
    scene.render.filepath = str(fp)
    bpy.ops.render.render(write_still=True)
    rendered.append(str(fp))
else:
    raise ValueError(f"Unsupported render mode: {{mode}}")

manifest = {{
    "job_id": CFG["job_id"],
    "blender_version": bpy.app.version_string,
    "engine": scene.render.engine,
    "images": rendered,
    "shot": CFG.get("shot", "classic") if mode == "dolly" else mode,
    "fps": CFG["fps"],
    "copy_side": CFG.get("copy_side", "left") if mode == "dolly" else None,
}}
(out_dir / "render_manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
print("AKP_BLENDER_DONE", json.dumps(manifest))
"""


def render_studio_shot(
    model_path: str | Path,
    output_dir: str | Path,
    *,
    mode: str = "hero_float",
    width: int = 1280,
    height: int = 960,
    samples: int = 32,
    engine: str = "EEVEE",
    turntable_frames: int | None = None,
    lens_mm: float = 55.0,
    timeout_sec: int | None = None,
    motion_frames: int = 240,
    fps: int = 60,
    resume: bool = False,
    shot: str = "classic",
    copy_side: str = "left",
) -> BlenderRenderResult:
    """Render a 3D model non-destructively using headless Blender studio lighting.

    Supports `.blend`, `.glb`, `.gltf`, `.obj`, and `.fbx` without modifying original files.
    """
    from .studio_dolly import SHOT_RANGES

    if shot not in ("classic", *SHOT_RANGES) or copy_side not in ("left", "right", "none"):
        raise InvalidParameterError("Unknown shot or copy_side. Use classic, nocturne, umbra, zenith or afterglow")
    if shot != "classic" and mode != "dolly":
        raise InvalidParameterError("Named camera shots require mode='dolly'")
    if shot == "classic" and copy_side != "left":
        raise InvalidParameterError("copy_side requires a named camera shot")
    if mode == "turntable":
        if type(fps) is not int or fps < 1:
            raise InvalidParameterError("Turntable fps must be a positive integer")
        if turntable_frames is None:
            turntable_frames = 4 * fps
        if type(turntable_frames) is not int or turntable_frames < 3:
            raise InvalidParameterError("Turntable needs at least three frames")
        if min(width, height, samples) <= 0 or width % 2 or height % 2:
            raise InvalidParameterError("Turntable needs positive samples and even frame dimensions")
    if timeout_sec is None:
        count = turntable_frames if mode == "turntable" else motion_frames
        timeout_sec = max(600, count * 15) if mode in ("dolly", "turntable") else 300
    src = Path(model_path).resolve()
    if not src.is_file():
        raise InvalidParameterError(f"3D model file not found: {src}")
    if src.suffix.lower() not in SUPPORTED_3D_EXTENSIONS:
        raise InvalidParameterError(
            f"Unsupported 3D format {src.suffix!r}; supported: {sorted(SUPPORTED_3D_EXTENSIONS)}"
        )
    if resume and (mode != "dolly" or src.suffix.lower() != ".glb"):
        raise InvalidParameterError("Resume requires a self-contained GLB dolly shot")
    if mode == "dolly" and (
        not all(type(x) is int for x in (fps, width, height, samples, motion_frames))
        or not math.isfinite(lens_mm)
        or engine.upper() not in {"CYCLES", "EEVEE"}
        or fps < 1
        or motion_frames < 2
        or min(width, height, samples, lens_mm) <= 0
        or width % 2
        or height % 2
    ):
        raise InvalidParameterError("Dolly requires even dimensions, positive settings and at least two frames")
    if mode not in ("dolly", "hero_float", "multi_angle", "macro", "turntable", "exploded"):
        raise InvalidParameterError(f"Unsupported studio render mode {mode!r}")

    blender_exe = detect_blender()
    if not blender_exe:
        raise BlenderUnavailableError(
            "Blender binary not found. Install Blender 3.6+/4.x or set BLENDER_BIN to enable 3D studio renders."
        )

    out_dir = Path(output_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    cfg = {
        "model_path": str(src),
        "output_dir": str(out_dir),
        "mode": mode,
        "width": width,
        "height": height,
        "samples": samples,
        "engine": engine.upper(),
        "turntable_frames": turntable_frames,
        "lens_mm": lens_mm,
        "fps": fps,
        "motion_frames": motion_frames,
        "dolly_script": str(Path(__file__).with_name("studio_dolly.py").resolve()),
    }
    if shot != "classic":
        cfg.update(shot=shot, copy_side=copy_side)
    if mode == "dolly" and src.suffix.lower() != ".glb" and (out_dir / ".dolly.sha256").exists():
        raise InvalidParameterError("Existing GLB shot found. Choose a new output directory")
    if mode == "dolly" and src.suffix.lower() == ".glb":
        # Only reuse frames for an identical, self-contained source and camera rig.
        from PIL import Image

        digest = hashlib.sha256(_build_worker_script(cfg).encode())
        for file in (src, Path(cfg["dolly_script"])):
            with file.open("rb") as fp:
                for chunk in iter(lambda: fp.read(1024**2), b""):
                    digest.update(chunk)
        stamp = out_dir / ".dolly.sha256"
        same = stamp.is_file() and stamp.read_text().strip() == digest.hexdigest()
        if resume and not same:
            raise InvalidParameterError("No matching render. Use a fresh directory or disable resume")
        cfg["reuse"] = []
        if resume:
            for i in range(motion_frames):
                frame = out_dir / f"dolly_{i:04d}.png"
                if not frame.exists():
                    continue
                try:
                    with Image.open(frame) as im:
                        if im.size != (width, height) or im.format != "PNG":
                            continue
                        im.verify()
                    cfg["reuse"].append(i)
                except (OSError, SyntaxError):
                    continue
        elif not same and any(out_dir.glob("dolly_*.png")):
            raise InvalidParameterError("Different or unidentified shot found. Choose a new output directory")
        stamp.write_text(digest.hexdigest())
    cfg["job_id"] = os.urandom(16).hex()
    script_src = _build_worker_script(cfg)

    with tempfile.NamedTemporaryFile("w", suffix=".py", delete=False, encoding="utf-8") as tf:
        tf.write(script_src)
        script_path = Path(tf.name)

    try:
        proc = subprocess.run(
            [
                blender_exe,
                "--background",
                "--factory-startup",
                "--disable-autoexec",
                "--python-exit-code",
                "1",
                "--python",
                str(script_path),
            ],
            capture_output=True,
            text=True,
            timeout=timeout_sec,
            check=False,
        )
        manifest_path = out_dir / "render_manifest.json"
        if proc.returncode != 0 or not manifest_path.is_file():
            raise RuntimeError(
                f"Blender render failed (rc={proc.returncode}):\n{proc.stderr[-1500:]}\n{proc.stdout[-1500:]}"
            )
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        if manifest.get("job_id") != cfg["job_id"]:
            raise RuntimeError("Blender did not write a fresh render manifest")
        expected = turntable_frames if mode == "turntable" else motion_frames
        if mode in ("dolly", "turntable") and (
            len(manifest["images"]) != expected or not all(Path(f).is_file() for f in manifest["images"])
        ):
            raise RuntimeError(f"Incomplete {mode} frame sequence")
    finally:
        script_path.unlink(missing_ok=True)

    turntable_mp4: str | None = None
    if mode == "turntable" and shutil.which("ffmpeg"):
        mp4_out = out_dir / "turntable.mp4"
        ff = subprocess.run(
            [
                "ffmpeg",
                "-y",
                "-framerate",
                str(fps),
                "-i",
                str(out_dir / "turn_%03d.png"),
                "-frames:v",
                str(turntable_frames),
                "-crf",
                "15",
                "-vf",
                "format=yuv420p",
                "-c:v",
                "libx264",
                "-pix_fmt",
                "yuv420p",
                str(mp4_out),
            ],
            capture_output=True,
            text=True,
            check=False,
        )
        if ff.returncode or not mp4_out.is_file() or not mp4_out.stat().st_size:
            raise RuntimeError(f"Turntable encoding failed: {ff.stderr[-700:]}")
        turntable_mp4 = str(mp4_out)

    movie = None
    if mode == "dolly" and shutil.which("ffmpeg"):
        movie = str(out_dir / "dolly.mp4")
        subprocess.run(
            [
                "ffmpeg",
                "-v",
                "error",
                "-y",
                "-framerate",
                str(fps),
                "-i",
                str(out_dir / "dolly_%04d.png"),
                "-frames:v",
                str(motion_frames),
                "-vf",
                "scale=out_color_matrix=bt709,format=yuv420p",
                "-colorspace",
                "bt709",
                "-color_primaries",
                "bt709",
                "-color_trc",
                "bt709",
                "-c:v",
                "libx264",
                "-preset",
                "fast",
                "-crf",
                "15",
                "-movflags",
                "+faststart",
                movie,
            ],
            check=True,
        )
    return BlenderRenderResult(
        motion_mp4=movie,
        mode=mode,
        source_model=str(src),
        output_dir=str(out_dir),
        images=list(manifest.get("images", [])),
        turntable_mp4=turntable_mp4,
        blender_version=manifest.get("blender_version", ""),
        engine=manifest.get("engine", ""),
    )


def generate_procedural_demo_hub(out_glb: str | Path, timeout_sec: int = 120) -> Path:
    """Create an original multi-part smart acoustic & airflow hub `.glb` in headless Blender."""
    blender_exe = detect_blender()
    if not blender_exe:
        raise BlenderUnavailableError("Blender is required to generate procedural .glb demo assets.")

    dest = Path(out_glb).resolve()
    dest.parent.mkdir(parents=True, exist_ok=True)
    script = f"""import bpy, math
bpy.ops.wm.read_factory_settings(use_empty=True)

def make_mat(name, base_color, metallic=0.85, roughness=0.28, emission=None):
    mat = bpy.data.materials.new(name)
    mat.use_nodes = True
    bsdf = mat.node_tree.nodes.get("Principled BSDF")
    bsdf.inputs["Base Color"].default_value = (*base_color, 1.0)
    bsdf.inputs["Metallic"].default_value = metallic
    bsdf.inputs["Roughness"].default_value = roughness
    if emission and "Emission Color" in bsdf.inputs:
        bsdf.inputs["Emission Color"].default_value = (*emission, 1.0)
        bsdf.inputs["Emission Strength"].default_value = 2.2
    return mat

mat_ti = make_mat("TitaniumBody", (0.28, 0.27, 0.26), metallic=0.92, roughness=0.26)
mat_dark = make_mat("AnodizedCore", (0.06, 0.065, 0.08), metallic=0.82, roughness=0.35)
mat_copper = make_mat("ThermalRing", (0.78, 0.44, 0.24), metallic=0.95, roughness=0.22)
mat_ring = make_mat("StatusHalo", (0.16, 0.59, 1.0), metallic=0.0, roughness=0.1, emission=(0.16, 0.59, 1.0))
mat_glass = make_mat("TopGlass", (0.08, 0.11, 0.16), metallic=0.1, roughness=0.06)

# 1. Outer Titanium Chassis
bpy.ops.mesh.primitive_cylinder_add(vertices=64, radius=0.62, depth=0.92, location=(0, 0, 0.46))
chassis = bpy.context.active_object
chassis.name = "Outer_Titanium_Chassis"
chassis.data.materials.append(mat_ti)

# 2. Recessed Base Plinth
bpy.ops.mesh.primitive_cylinder_add(vertices=64, radius=0.56, depth=0.10, location=(0, 0, 0.02))
base = bpy.context.active_object
base.name = "Damped_Base_Plinth"
base.data.materials.append(mat_dark)

# 3. Internal Thermal Fin Ring
bpy.ops.mesh.primitive_cylinder_add(vertices=48, radius=0.48, depth=0.38, location=(0, 0, 0.44))
core = bpy.context.active_object
core.name = "Acoustic_Thermal_Core"
core.data.materials.append(mat_copper)

# 4. Luminous Top Ring Halo
bpy.ops.mesh.primitive_torus_add(major_segments=64, minor_segments=16, major_radius=0.52, minor_radius=0.024, location=(0, 0, 0.92))
halo = bpy.context.active_object
halo.name = "Telemetry_Status_Ring"
halo.data.materials.append(mat_ring)

# 5. Top Optical Glass Plate
bpy.ops.mesh.primitive_cylinder_add(vertices=64, radius=0.50, depth=0.04, location=(0, 0, 0.93))
cap = bpy.context.active_object
cap.name = "Optical_Glass_Cap"
cap.data.materials.append(mat_glass)

bpy.ops.export_scene.gltf(filepath={str(dest)!r}, export_format="GLB")
print("GENERATED_GLB", {str(dest)!r})
"""
    with tempfile.NamedTemporaryFile("w", suffix=".py", delete=False, encoding="utf-8") as tf:
        tf.write(script)
        sp = Path(tf.name)
    try:
        proc = subprocess.run(
            [blender_exe, "--background", "--factory-startup", "--python", str(sp)],
            capture_output=True,
            text=True,
            timeout=timeout_sec,
            check=False,
        )
        if proc.returncode != 0 or not dest.is_file():
            raise RuntimeError(f"Failed generating demo GLB: {proc.stderr[-1000:]}")
    finally:
        sp.unlink(missing_ok=True)
    return dest
