"""Cycles light stage for the graphite edition. Run with blender -b --python."""
import argparse
import math
import sys
from pathlib import Path

import bpy
from mathutils import Matrix, Vector

sys.path.insert(0, str(Path(__file__).parent))
from build_aerocore_3d import _run_in_blender


def shoot(scene, out, parts):
    camera = bpy.data.objects.new("Camera", bpy.data.cameras.new("Lens"))
    scene.collection.objects.link(camera)
    scene.camera = camera
    scene.render.use_persistent_data = True
    if bpy.context.preferences.addons["cycles"].preferences.compute_device_type == "OPTIX":
        scene.cycles.denoiser = "OPTIX"
    scene.cycles.max_bounces = 5
    scene.cycles.sample_clamp_indirect = 4
    scene.cycles.use_adaptive_sampling = True
    scene.cycles.adaptive_threshold = .025
    scene.render.image_settings.compression = 12
    scene.render.film_transparent = True
    scene.view_settings.exposure = -.24
    scene.world = bpy.data.worlds.new("Night")
    scene.world.use_nodes = True
    next(n for n in scene.world.node_tree.nodes if n.type == "BACKGROUND").inputs[0].default_value = (.012, .016, .022, 1)
    for dev in bpy.context.preferences.addons["cycles"].preferences.devices:
        if dev.type == "CPU" and scene.cycles.device == "GPU":
            dev.use = False

    def point(obj, loc, target=(0, 0, 0)):
        obj.location = loc
        obj.rotation_euler = (Vector(target)-Vector(loc)).to_track_quat("-Z", "Y").to_euler()

    def softbox(name, loc, width, height, energy, color):
        light = bpy.data.lights.new(name, type="AREA")
        light.shape, light.size, light.size_y = "RECTANGLE", width, height
        light.energy, light.color = energy, color
        obj = bpy.data.objects.new(name, light)
        scene.collection.objects.link(obj)
        point(obj, loc)
        return obj

    ice, ivory = (.58, .75, 1), (1, .91, .78)
    softbox("Edge", (-3.8, 1.4, 2.5), 1.2, 5, 245, ice)
    softbox("Overhead strip", (0, 4, 4.5), 6, 1.15, 240, (.87, .93, 1))
    softbox("Bounce", (-3, -4.8, .5), 2.8, 4.5, 76, (.72, .82, 1))
    softbox("Top", (-1, -1, 4.8), 3.1, 3, 74, (.84, .9, 1))
    softbox("Copper edge", (4.2, 2.1, .8), .58, 4.2, 165, (1, .61, .33))
    sweep = softbox("Moving key", (3.6, -2.6, 2.2), 1.4, 4.7, 280, ivory)

    def finish(name, rgb, rough, metallic, grain=False):
        material = bpy.data.materials[name]
        nodes = material.node_tree.nodes
        bsdf = next(n for n in nodes if n.type == "BSDF_PRINCIPLED")
        bsdf.inputs["Base Color"].default_value = (*rgb, 1)
        bsdf.inputs["Roughness"].default_value = rough
        bsdf.inputs["Metallic"].default_value = metallic
        if grain:
            # Local coordinates keep the brushed finish fixed to the rotating part.
            link = material.node_tree.links.new
            tc = nodes.new("ShaderNodeTexCoord")
            stretch = nodes.new("ShaderNodeVectorMath")
            stretch.operation = "MULTIPLY"
            stretch.inputs[1].default_value = (1, 1, 28)
            noise = nodes.new("ShaderNodeTexNoise")
            noise.inputs["Scale"].default_value = 28
            noise.inputs["Detail"].default_value = 2
            bump = nodes.new("ShaderNodeBump")
            bump.inputs["Strength"].default_value = .16
            bump.inputs["Distance"].default_value = .0012
            link(tc.outputs["Object"], stretch.inputs[0])
            link(stretch.outputs[0], noise.inputs[0])
            link(noise.outputs["Fac"], bump.inputs["Height"])
            link(bump.outputs["Normal"], bsdf.inputs["Normal"])
        return bsdf

    finish("Titanium_Dark", (.26, .278, .315), .275, .91, True)
    finish("Titanium_Machined", (.61, .624, .65), .21, .94, True)
    finish("Anodized_Vane", (.185, .206, .237), .245, .91)
    finish("Copper_Fin", (.82, .315, .125), .265, .96, True)
    finish("Carbon_Impeller", (.29, .323, .36), .24, .73, True)
    finish("PCB_Matte", (.018, .038, .042), .36, .42)
    finish("Cyan_Halo", (.06, .35, .69), .3, .35).inputs["Emission Strength"].default_value = 2.2
    finish("OLED_Screen", (.08, .09, .1), .145, .15).inputs["Emission Strength"].default_value = 1.45
    port = bpy.data.objects["USB_C_Port"]
    port.location = (0, 1.22, -.5)
    port.rotation_euler.z = math.pi/2
    for ob in parts["grille"]:
        if ob.name.startswith("Louver"):
            ob.scale.y = .086
            ob.scale.z = .814
            ob.data.transform(Matrix.Diagonal((*ob.scale, 1)))
            ob.scale = (1, 1, 1)
            ob.modifiers[0].width = .009
            ob.modifiers.new("Machined edges", "WEIGHTED_NORMAL")
    # Knurls and heat-sink fins receive individual edge highlights.
    for ob in parts["dial"] + parts["copper"]:
        if ob.name.startswith(("Knurl_", "Copper_Fin_")):
            mod = ob.modifiers.new("Cut edge", "BEVEL")
            mod.width, mod.segments = .07, 3
    for i, ob in enumerate(parts["copper"][1:]):
        for offset in (1, 2):
            fin = ob.copy()
            angle = (i + offset / 3) * math.tau / 16
            fin.rotation_euler.z = angle
            fin.location.xy = (.72*math.cos(angle), .72*math.sin(angle))
            scene.collection.objects.link(fin)
            parts["copper"].append(fin)

    def show(visible):
        for part, objects in parts.items():
            for ob in objects:
                ob.hide_render = part not in visible

    def render(name):
        scene.render.filepath = str(out / (name + ".png"))
        bpy.ops.render.render(write_still=True)

    cam = camera.data
    cam.type = "ORTHO"
    cam.ortho_scale = 3.24
    point(camera, (1.18, -6.5, 3.1))
    if args.mode in ("proof", "plates"):
        for part in ["whole", "rotor", "copper"] if args.mode == "proof" else list(parts)+["whole"]:
            show(parts if part == "whole" else [part])
            render("plate_" + part)
    if args.mode == "plates":
        return
    show(parts)
    bpy.ops.mesh.primitive_plane_add(size=160, location=(0, 0, -.713))
    floor = bpy.context.object
    floor.data.materials.append(bpy.data.materials["Foot_Elastomer"].copy())
    mat = floor.data.materials[0]
    shader = next(n for n in mat.node_tree.nodes if n.type == "BSDF_PRINCIPLED")
    shader.inputs["Base Color"].default_value = (.009, .013, .022, 1)
    shader.inputs["Metallic"].default_value = .45
    shader.inputs["Roughness"].default_value = .39
    scene.render.film_transparent = False
    scene.render.resolution_y = round(scene.render.resolution_x*9/16)
    cam.type = "PERSP"
    cam.lens = 76
    cam.dof.use_dof = True
    cam.dof.aperture_blades = 9
    cam.dof.aperture_fstop = 1.45
    # Animate real camera transforms on either side of the shutter interval.
    # Cycles samples moving geometry at subframes. Never blend rendered PNGs.
    scene.render.fps = 60
    scene.render.use_motion_blur = True
    scene.render.motion_blur_shutter = .52
    scene.frame_end = 239
    for frame in range(-1, 241):
        t = max(0., min(frame / 239., 1.))
        # Almost constant optical travel with gentle starts and stops. A
        # logarithmic dolly avoids rushing through the closest grille details.
        p = .5 - .5 * math.cos(math.pi * t)
        angle = -.85 + p*1.015
        length = 1.15 + 2.30 * (8.55/2.30)**p
        distance_progress = (length-3.45) / 6.25
        height = .88 + 3.37 * (.72*distance_progress + .28*p)
        target = (0, 0, .24*(1-p))
        point(camera, (length*math.sin(angle), -length*math.cos(angle), height), target)
        cam.shift_x = -.04 - .146*p
        cam.dof.focus_distance = (camera.location-Vector(target)).length - 1.19*(1-p)
        cam.dof.aperture_fstop = 1.25+2*p
        # Finish the highlight with the body so the end plate cuts cleanly.
        phase = .38*t + .62*p
        point(sweep, (4.6*math.sin(1.9*phase-.78), -4.6*math.cos(1.9*phase-.78), 2.05))
        sweep.data.energy = 52+192*math.sin(math.pi*phase*.86)
        for obj in (camera, sweep):
            for prop in ("location", "rotation_euler"):
                obj.keyframe_insert(data_path=prop, frame=frame)
        for obj, prop in [(cam, "shift_x"), (cam.dof, "focus_distance"),
                          (cam.dof, "aperture_fstop"), (sweep.data, "energy")]:
            obj.keyframe_insert(data_path=prop, frame=frame)
    for frame in ([0, 118, 239] if args.mode == "proof" else range(args.start, args.end+1)):
        scene.frame_set(frame)
        render(f"arc_{frame:03d}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--mode", choices=["proof", "plates", "arc"], default="proof")
    ap.add_argument("--out", type=Path, required=True)
    ap.add_argument("--start", type=int, default=0)
    ap.add_argument("--end", type=int, default=239)
    ap.add_argument("--width", type=int, default=960)
    ap.add_argument("--samples", type=int, default=10)
    args = ap.parse_args(sys.argv[sys.argv.index("--")+1:])
    _run_in_blender(args.out.resolve(), args.samples, args.width, round(args.width*.75), studio=shoot)
