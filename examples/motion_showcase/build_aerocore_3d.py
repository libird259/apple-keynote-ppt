"""High-craft Blender 4.5 Cycles OptiX procedural modeling & studio renders for AeroCore S1.

Run via Blender:
    blender --background --factory-startup --python examples/motion_showcase/build_aerocore_3d.py -- --out-dir examples/motion_showcase/assets/blender
"""
from __future__ import annotations

import argparse
import math
import sys
from pathlib import Path

try:
    from PIL import Image, ImageDraw, ImageFont
except ImportError:
    Image = None  # Blender bundled Python loads pre-generated PNG textures from --out-dir


def _make_oled_texture(tex_path: Path) -> Path:
    """Create crisp 1024x1024 circular OLED telemetry & UI graphic texture."""
    if Image is None:
        return tex_path
    sz = 1024
    im = Image.new("RGBA", (sz, sz), (6, 8, 13, 255))
    d = ImageDraw.Draw(im)
    cx, cy = sz // 2, sz // 2
    for r in range(470, 390, -2):
        alpha = int(120 * ((r - 390) / 80))
        d.ellipse([cx - r, cy - r, cx + r, cy + r], outline=(36, 175, 255, alpha), width=2)
    d.ellipse([cx - 418, cy - 418, cx + 418, cy + 418], outline=(56, 200, 255, 240), width=10)
    # Arc ticks
    for deg in range(0, 360, 10):
        ang = math.radians(deg)
        r0 = 374 if deg % 30 == 0 else 386
        r1 = 398
        col = (90, 220, 255, 230) if deg <= 230 else (48, 56, 72, 160)
        d.line(
            [cx + int(r0 * math.cos(ang)), cy + int(r0 * math.sin(ang)), cx + int(r1 * math.cos(ang)), cy + int(r1 * math.sin(ang))],
            fill=col,
            width=4 if deg % 30 == 0 else 2,
        )

    def _f(pt: int):
        for fp in ("C:/Windows/Fonts/segoeui.ttf", "C:/Windows/Fonts/arial.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"):
            if Path(fp).is_file():
                try:
                    return ImageFont.truetype(fp, pt)
                except Exception:
                    pass
        return ImageFont.load_default()

    d.text((cx - 125, cy - 220), "AEROCORE S1", fill=(130, 205, 255, 255), font=_f(34))
    d.text((cx - 210, cy - 115), "21.4", fill=(248, 250, 255, 255), font=_f(190))
    d.text((cx - 64, cy + 108), "dBA", fill=(86, 204, 255, 255), font=_f(48))
    d.text((cx - 180, cy + 205), "48% LAMINAR  •  22.6°C", fill=(165, 180, 205, 255), font=_f(30))
    tex_path.parent.mkdir(parents=True, exist_ok=True)
    im.save(tex_path)
    return tex_path


def _make_chip_texture(tex_path: Path) -> Path:
    if Image is None:
        return tex_path
    sz = 1024
    im = Image.new("RGBA", (sz, sz), (16, 18, 22, 255))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle([90, 90, sz - 90, sz - 90], radius=48, outline=(195, 165, 105, 255), width=8)
    for k in range(160, sz - 160, 44):
        d.line([k, 40, k, 90], fill=(212, 175, 95, 235), width=10)
        d.line([k, sz - 90, k, sz - 40], fill=(212, 175, 95, 235), width=10)
        d.line([40, k, 90, k], fill=(212, 175, 95, 235), width=10)
        d.line([sz - 90, k, sz - 40, k], fill=(212, 175, 95, 235), width=10)

    def _f(pt: int):
        for fp in ("C:/Windows/Fonts/segoeuib.ttf", "C:/Windows/Fonts/segoeui.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"):
            if Path(fp).is_file():
                try:
                    return ImageFont.truetype(fp, pt)
                except Exception:
                    pass
        return ImageFont.load_default()

    d.text((220, 315), "AEROCORE", fill=(215, 222, 232, 255), font=_f(96))
    d.text((345, 455), "M1", fill=(86, 204, 255, 255), font=_f(180))
    d.text((265, 675), "NEURAL AIRFLOW SILICON", fill=(150, 160, 178, 255), font=_f(34))
    tex_path.parent.mkdir(parents=True, exist_ok=True)
    im.save(tex_path)
    return tex_path


def _run_in_blender(out_dir: Path, samples: int = 64, width: int = 1280, height: int = 960, *, studio=None) -> None:
    import bmesh
    import bpy
    from mathutils import Vector

    out_dir.mkdir(parents=True, exist_ok=True)
    oled_tex = _make_oled_texture(out_dir / "tex_oled.png")
    chip_tex = _make_chip_texture(out_dir / "tex_chip.png")

    bpy.ops.wm.read_factory_settings(use_empty=True)
    scene = bpy.context.scene
    col = scene.collection

    # Configure Cycles + RTX OptiX if available
    scene.render.engine = "CYCLES"
    if scene.render.engine == "CYCLES":
        scene.cycles.samples = samples
        scene.cycles.use_denoising = True
        prefs = bpy.context.preferences.addons.get("cycles")
        if prefs:
            cprefs = prefs.preferences
            for backend in ("OPTIX", "CUDA", "NONE"):
                try:
                    cprefs.compute_device_type = backend
                    cprefs.get_devices()
                    gpus = [d for d in cprefs.devices if d.type != "CPU"]
                    if gpus and backend != "NONE":
                        for dev in cprefs.devices:
                            dev.use = True
                        scene.cycles.device = "GPU"
                        break
                except Exception:
                    continue

    scene.render.resolution_x = width
    scene.render.resolution_y = height
    scene.render.image_settings.file_format = "PNG"
    scene.render.image_settings.color_mode = "RGBA"
    scene.render.film_transparent = True
    try:
        scene.view_settings.view_transform = "AgX"
        scene.view_settings.look = "AgX - Medium High Contrast"
    except Exception:
        scene.view_settings.view_transform = "Filmic"

    def make_mat(
        name: str,
        color: tuple[float, float, float, float],
        *,
        metallic: float = 0.0,
        roughness: float = 0.3,
        emission: tuple[float, float, float, float] | None = None,
        emission_strength: float = 0.0,
        coat: float = 0.0,
        transmission: float = 0.0,
        tex_path: Path | None = None,
    ):
        mat = bpy.data.materials.new(name=name)
        mat.use_nodes = True
        nt = mat.node_tree
        nt.nodes.clear()
        out = nt.nodes.new("ShaderNodeOutputMaterial")
        bsdf = nt.nodes.new("ShaderNodeBsdfPrincipled")
        bsdf.inputs["Base Color"].default_value = color
        bsdf.inputs["Metallic"].default_value = metallic
        bsdf.inputs["Roughness"].default_value = roughness
        if "Coat Weight" in bsdf.inputs:
            bsdf.inputs["Coat Weight"].default_value = coat
        if "Transmission Weight" in bsdf.inputs and transmission > 0:
            bsdf.inputs["Transmission Weight"].default_value = transmission
        if emission and "Emission Color" in bsdf.inputs:
            bsdf.inputs["Emission Color"].default_value = emission
            bsdf.inputs["Emission Strength"].default_value = emission_strength
        if tex_path is not None and tex_path.is_file():
            img = bpy.data.images.load(str(tex_path))
            tex_node = nt.nodes.new("ShaderNodeTexImage")
            tex_node.image = img
            tex_node.extension = "CLIP"
            tc = nt.nodes.new("ShaderNodeTexCoord")
            nt.links.new(tc.outputs["UV"], tex_node.inputs["Vector"])
            nt.links.new(tex_node.outputs["Color"], bsdf.inputs["Base Color"])
            if "Emission Color" in bsdf.inputs:
                nt.links.new(tex_node.outputs["Color"], bsdf.inputs["Emission Color"])
                bsdf.inputs["Emission Strength"].default_value = emission_strength or 2.8
        nt.links.new(bsdf.outputs["BSDF"], out.inputs["Surface"])
        return mat

    mat_ti = make_mat("Titanium_Dark", (0.14, 0.15, 0.17, 1.0), metallic=0.92, roughness=0.26, coat=0.15)
    mat_ti_light = make_mat("Titanium_Machined", (0.56, 0.58, 0.62, 1.0), metallic=0.96, roughness=0.19)
    mat_vane = make_mat("Anodized_Vane", (0.17, 0.20, 0.23, 1.0), metallic=0.82, roughness=0.28)
    mat_led = make_mat("Cyan_Halo", (0.12, 0.72, 1.0, 1.0), emission=(0.15, 0.78, 1.0, 1.0), emission_strength=9.0, roughness=0.1)
    mat_oled = make_mat("OLED_Screen", (0.02, 0.02, 0.03, 1.0), roughness=0.20, coat=0.18, tex_path=oled_tex, emission_strength=2.2)
    mat_pcb = make_mat("PCB_Matte", (0.02, 0.07, 0.055, 1.0), metallic=0.15, roughness=0.45)
    mat_copper = make_mat("Copper_Fin", (0.78, 0.42, 0.25, 1.0), metallic=0.95, roughness=0.22)
    mat_gold = make_mat("Gold_Pad", (0.88, 0.68, 0.24, 1.0), metallic=0.98, roughness=0.18)
    mat_chip = make_mat("M1_Silicon", (0.06, 0.07, 0.09, 1.0), metallic=0.4, roughness=0.14, coat=0.6, tex_path=chip_tex, emission_strength=0.9)
    mat_blade = make_mat("Carbon_Impeller", (0.24, 0.28, 0.32, 1.0), metallic=0.35, roughness=0.22, coat=0.35)
    mat_rubber = make_mat("Foot_Elastomer", (0.03, 0.03, 0.035, 1.0), roughness=0.78)

    def assign_planar_uv(obj, radius_hint: float):
        bm = bmesh.new()
        bm.from_mesh(obj.data)
        uv_layer = bm.loops.layers.uv.verify()
        denom = max(1e-4, 2.0 * radius_hint)
        for face in bm.faces:
            for loop in face.loops:
                co = loop.vert.co
                u = 0.5 + (co.x / denom)
                v = 0.5 + (co.y / denom)
                loop[uv_layer].uv = (u, v)
        bm.to_mesh(obj.data)
        bm.free()

    def add_bevel_cylinder(name, radius, depth, z_loc, mat, bevel_w=0.03, segs=96, grp_list=None):
        bpy.ops.mesh.primitive_cylinder_add(vertices=segs, radius=radius, depth=depth, location=(0, 0, z_loc))
        obj = bpy.context.active_object
        obj.name = name
        bev = obj.modifiers.new("Bevel", "BEVEL")
        bev.width = bevel_w
        bev.segments = 4
        bpy.ops.object.shade_smooth()
        obj.data.materials.append(mat)
        if grp_list is not None:
            grp_list.append(obj)
        return obj

    # Organize exploded layer groups: (base_z offset when exploded)
    grp_bottom = []
    grp_pcb = []
    grp_heatsink = []
    grp_impeller = []
    grp_shroud = []
    grp_top = []

    # 1. Bottom rubber ring + Machined lower foot
    add_bevel_cylinder("Base_Pad", 1.18, 0.06, -0.68, mat_rubber, bevel_w=0.015, grp_list=grp_bottom)
    add_bevel_cylinder("Lower_Chassis", 1.26, 0.34, -0.49, mat_ti, bevel_w=0.055, grp_list=grp_bottom)
    add_bevel_cylinder("Lower_Chamfer_Trim", 1.28, 0.04, -0.32, mat_ti_light, bevel_w=0.012, grp_list=grp_bottom)

    # Side USB-C port recess + machined collar
    bpy.ops.mesh.primitive_cube_add(size=1.0, location=(1.22, 0.0, -0.50))
    usb = bpy.context.active_object
    usb.name = "USB_C_Port"
    usb.scale = (0.12, 0.24, 0.07)
    bev = usb.modifiers.new("Bevel", "BEVEL")
    bev.width = 0.018
    bev.segments = 3
    usb.data.materials.append(mat_ti_light)
    grp_bottom.append(usb)

    # 2. Internal PCB + AeroCore M1 Silicon + SMD + Gold Edge Connectors
    add_bevel_cylinder("Main_PCB", 1.02, 0.05, -0.22, mat_pcb, bevel_w=0.008, grp_list=grp_pcb)
    bpy.ops.mesh.primitive_cube_add(size=1.0, location=(0.0, 0.0, -0.155))
    die = bpy.context.active_object
    die.name = "AeroCore_M1_Die"
    die.scale = (0.48, 0.48, 0.06)
    bev = die.modifiers.new("Bevel", "BEVEL")
    bev.width = 0.012
    bev.segments = 3
    die.data.materials.append(mat_chip)
    assign_planar_uv(die, 0.52)
    grp_pcb.append(die)

    for i in range(12):
        ang = i * (2 * math.pi / 12)
        bpy.ops.mesh.primitive_cube_add(size=1.0, location=(0.76 * math.cos(ang), 0.76 * math.sin(ang), -0.17))
        smd = bpy.context.active_object
        smd.name = f"PCB_SMD_{i}"
        smd.scale = (0.09, 0.05, 0.035)
        smd.rotation_euler = (0, 0, ang)
        smd.data.materials.append(mat_gold if i % 3 == 0 else mat_ti_light)
        grp_pcb.append(smd)

    # 3. Copper Micro-Fin Heatsink Core
    add_bevel_cylinder("Heatsink_Core", 0.54, 0.16, -0.02, mat_copper, bevel_w=0.015, grp_list=grp_heatsink)
    for i in range(16):
        ang = i * (2 * math.pi / 16)
        bpy.ops.mesh.primitive_cube_add(size=1.0, location=(0.72 * math.cos(ang), 0.72 * math.sin(ang), -0.02))
        fin = bpy.context.active_object
        fin.name = f"Copper_Fin_{i}"
        fin.scale = (0.34, 0.022, 0.15)
        fin.rotation_euler = (0, 0, ang)
        fin.data.materials.append(mat_copper)
        grp_heatsink.append(fin)

    # 4. 9-Blade Swept Aero Impeller + Stator Hub
    add_bevel_cylinder("Impeller_Hub", 0.34, 0.24, 0.22, mat_ti_light, bevel_w=0.02, grp_list=grp_impeller)
    for i in range(9):
        ang = i * (2 * math.pi / 9)
        # Twisted, swept blades. Pitch decreases radially from the root to the tip.
        vertices, faces = [], []
        for k in range(19):
            u = k / 18
            r = 0.285 + 0.76 * u
            for j in range(9):
                v = j / 8
                phi = ang + 0.42 * u**1.7 + (v - 0.5) * (0.70 - 0.14 * u)
                z = 0.22 + 0.15 * (0.5 - v) * (1.2 - u * .4) + .026 * math.sin(math.pi * v)
                vertices.append((r * math.cos(phi), r * math.sin(phi), z))
                if k and j:
                    a = k * 9 + j
                    faces.append((a - 10, a - 1, a, a - 9))
        mesh = bpy.data.meshes.new(f"Blade_{i}")
        mesh.from_pydata(vertices, [], faces)
        bl = bpy.data.objects.new(f"AeroBlade_{i}", mesh)
        col.objects.link(bl)
        bl.data.materials.append(mat_blade)
        for face in mesh.polygons:
            face.use_smooth = True
        bl.modifiers.new("Thickness", "SOLIDIFY").thickness = .023
        bev = bl.modifiers.new("Edge", "BEVEL")
        bev.width = .008
        bev.segments = 3
        grp_impeller.append(bl)

    add_bevel_cylinder("Hub_Inlay", 0.25, 0.016, 0.345, mat_ti, bevel_w=0.006, grp_list=grp_impeller)
    add_bevel_cylinder("Rotor_Axle", 0.078, 0.02, 0.359, mat_copper, bevel_w=0.006, grp_list=grp_impeller)

    # 5. Precision Outer Louver Shroud (56 radial vanes) + LED Ring
    for i in range(56):
        ang = i * (2 * math.pi / 56)
        bpy.ops.mesh.primitive_cube_add(size=1.0, location=(1.18 * math.cos(ang), 1.18 * math.sin(ang), 0.08))
        vn = bpy.context.active_object
        vn.name = f"Louver_Vane_{i}"
        vn.scale = (0.15, 0.052, 0.77)
        vn.rotation_euler = (0.0, 0.0, ang + 0.52)
        bev = vn.modifiers.new("Bevel", "BEVEL")
        bev.width = 0.006
        bev.segments = 2
        vn.data.materials.append(mat_vane)
        grp_shroud.append(vn)

    bpy.ops.mesh.primitive_torus_add(major_radius=1.18, minor_radius=0.022, major_segments=96, minor_segments=20, location=(0, 0, 0.48))
    halo = bpy.context.active_object
    halo.name = "Cyan_LED_Halo"
    halo.data.materials.append(mat_led)
    grp_shroud.append(halo)

    # 6. Top Machined Titanium Ring + Knurled Dial + Flush Circular OLED
    add_bevel_cylinder("Top_Shoulder", 1.24, 0.22, 0.59, mat_ti, bevel_w=0.05, grp_list=grp_top)
    bpy.ops.mesh.primitive_torus_add(major_radius=1.02, minor_radius=0.055, major_segments=144, minor_segments=32, location=(0, 0, 0.72))
    dial = bpy.context.active_object
    dial.name = "Control_Bezel"
    bpy.ops.object.shade_smooth()
    dial.data.materials.append(mat_ti_light)
    grp_top.append(dial)

    for i in range(48):
        ang = i * (2 * math.pi / 48)
        bpy.ops.mesh.primitive_cube_add(size=1.0, location=(1.075 * math.cos(ang), 1.075 * math.sin(ang), 0.72))
        kn = bpy.context.active_object
        kn.name = f"Knurl_{i}"
        kn.scale = (0.018, 0.014, 0.055)
        kn.rotation_euler = (0, 0, ang)
        kn.data.materials.append(mat_ti_light)
        grp_top.append(kn)

    oled_obj = add_bevel_cylinder("OLED_Display_Face", 0.96, 0.04, 0.728, mat_oled, bevel_w=0.006, segs=128, grp_list=grp_top)
    assign_planar_uv(oled_obj, 0.96)
    bpy.ops.mesh.primitive_torus_add(major_radius=0.97, minor_radius=0.022, major_segments=128, minor_segments=24, location=(0, 0, 0.748))
    sap_rim = bpy.context.active_object
    sap_rim.name = "Sapphire_Rim"
    bpy.ops.object.shade_smooth()
    sap_rim.data.materials.append(mat_ti_light)
    grp_top.append(sap_rim)

    if studio:
        studio(scene, out_dir, {
            "foot": grp_bottom, "board": grp_pcb, "copper": grp_heatsink,
            "rotor": grp_impeller, "grille": grp_shroud, "dial": grp_top,
        })
        return

    # Export clean GLB of assembled AeroCore S1 for native PowerPoint 3D slide
    glb_path = out_dir / "aerocore_s1.glb"
    try:
        bpy.ops.export_scene.gltf(filepath=str(glb_path), export_format="GLB", export_apply=True)
    except Exception as exc:
        raise RuntimeError("GLB export failed") from exc

    # Lighting rig: Studio 3-point softbox setup
    world = bpy.data.worlds.new("StudioWorld")
    scene.world = world
    world.use_nodes = True
    bg = world.node_tree.nodes.get("Background")
    if bg:
        bg.inputs["Color"].default_value = (0.015, 0.018, 0.026, 1.0)
        bg.inputs["Strength"].default_value = 0.65

    def add_area(name, loc, target, energy, size, color=(1.0, 1.0, 1.0)):
        ld = bpy.data.lights.new(name=name, type="AREA")
        ld.energy = energy
        ld.size = size
        ld.color = color
        lo = bpy.data.objects.new(name, ld)
        col.objects.link(lo)
        lo.location = loc
        direction = Vector(target) - Vector(loc)
        lo.rotation_euler = direction.to_track_quat("-Z", "Y").to_euler()
        return lo

    add_area("KeyLight", (4.5, -4.2, 4.4), (0, 0, 0.1), 460.0, 4.2, (1.0, 0.97, 0.94))
    add_area("RimCyan", (-4.8, 3.6, 2.8), (0, 0, 0.2), 340.0, 3.5, (0.62, 0.86, 1.0))
    add_area("WarmEdge", (0.2, 5.2, 1.2), (0, 0, 0.0), 190.0, 3.0, (1.0, 0.78, 0.56))
    add_area("TopFill", (0.0, -1.2, 6.2), (0, 0, 0.3), 180.0, 5.0, (0.9, 0.94, 1.0))

    cam_data = bpy.data.cameras.new("StudioCam")
    cam = bpy.data.objects.new("StudioCam", cam_data)
    col.objects.link(cam)
    scene.camera = cam

    def aim_render(fname: str, cam_loc, target, lens: float = 55.0):
        cam.location = cam_loc
        cam_data.lens = lens
        direction = Vector(target) - Vector(cam_loc)
        cam.rotation_euler = direction.to_track_quat("-Z", "Y").to_euler()
        scene.render.filepath = str(out_dir / fname)
        bpy.ops.render.render(write_still=True)

    # Registered orthographic plates share a projection, so their editable
    # slide transforms can separate the assembly without a baked movie.
    groups = {"foot": grp_bottom, "board": grp_pcb, "copper": grp_heatsink,
              "rotor": grp_impeller, "grille": grp_shroud, "dial": grp_top}
    cam_data.type = "ORTHO"
    cam_data.ortho_scale = 3.0
    add_area("Vertical strip", (-3.5, -3.0, 0.3), (0, 0, 0), 110, 2.1, (.64, .82, 1))
    for name in [*groups, "whole"]:
        for part, meshes in groups.items():
            for mesh in meshes:
                mesh.hide_render = name not in (part, "whole")
        aim_render(f"plate_{name}.png", (3.1, -6, 2.6), (0, 0, 0))
    cam_data.type = "PERSP"
    aim_render("angle_b.png", (-3.25, -3.85, 3.9), (0, 0, .12), lens=50.0)

    # Render assembled views
    aim_render("hero_three_quarter.png", (3.75, -3.85, 2.85), (0.0, 0.0, 0.12), lens=50.0)
    aim_render("top_control_closeup.png", (0.0, -1.55, 3.45), (0.0, 0.0, 0.58), lens=52.0)
    aim_render("side_profile_port.png", (5.2, -0.85, 0.55), (0.0, 0.0, 0.06), lens=56.0)
    aim_render("macro_impeller_louver.png", (2.35, -2.15, 0.85), (0.2, 0.0, 0.25), lens=72.0)

    # Studio dark floor with contact shadow for dramatic Slide 01 hero entrance
    bpy.ops.mesh.primitive_plane_add(size=18.0, location=(0, 0, -0.712))
    floor = bpy.context.active_object
    floor.name = "Studio_Floor"
    floor.data.materials.append(make_mat("Studio_Obsidian", (0.014, 0.016, 0.022, 1.0), metallic=0.15, roughness=0.42))
    scene.render.film_transparent = False
    aim_render("hero_studio_dark.png", (4.0, -4.1, 2.35), (0.0, 0.0, 0.05), lens=52.0)
    bpy.data.objects.remove(floor, do_unlink=True)
    scene.render.film_transparent = True

    # Move assemblies into clean vertical & radial exploded layout
    base_z = {o.name: o.location.z for grp in (grp_bottom, grp_pcb, grp_heatsink, grp_impeller, grp_shroud, grp_top) for o in grp}
    offsets = [
        (grp_bottom, -1.05),
        (grp_pcb, -0.45),
        (grp_heatsink, 0.12),
        (grp_impeller, 0.65),
        (grp_shroud, 0.20),
        (grp_top, 1.22),
    ]
    for grp, dz in offsets:
        for o in grp:
            o.location.z = base_z[o.name] + dz
    # Hide shroud partially for clear exploded view, or pull shroud outward
    for o in grp_shroud:
        o.location.y += 1.45 if o.location.y >= 0 else -1.45

    aim_render("exploded_layers.png", (5.2, -5.2, 2.75), (0.0, 0.0, 0.15), lens=48.0)

    # Render isolated PCB + AeroCore M1 silicon hero close-up
    for grp in (grp_bottom, grp_heatsink, grp_impeller, grp_shroud, grp_top):
        for o in grp:
            o.hide_render = True
    for o in grp_pcb:
        o.location.z = base_z[o.name]
    aim_render("pcb_m1_chip.png", (1.65, -1.95, 2.15), (0.0, 0.0, -0.16), lens=60.0)


def main() -> None:
    argv = sys.argv[sys.argv.index("--") + 1 :] if "--" in sys.argv else sys.argv[1:]
    ap = argparse.ArgumentParser()
    ap.add_argument("--out-dir", type=Path, default=Path("examples/motion_showcase/assets/blender"))
    ap.add_argument("--samples", type=int, default=56)
    ap.add_argument("--width", type=int, default=1200)
    ap.add_argument("--height", type=int, default=900)
    ap.add_argument("--prepare-textures", action="store_true")
    args = ap.parse_args(argv)
    out_dir = args.out_dir.resolve()
    if args.prepare_textures:
        _make_oled_texture(out_dir / "tex_oled.png")
        _make_chip_texture(out_dir / "tex_chip.png")
        return
    _run_in_blender(out_dir, samples=args.samples, width=args.width, height=args.height)


if __name__ == "__main__":
    main()
