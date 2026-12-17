"""Blender-only implementation of the reusable macro-to-wide studio shot."""

import math


def travel(t, ramp=0.24):
    """Half-cosine acceleration and braking with a constant-speed center."""
    if not 0 < ramp <= 0.5:
        raise ValueError("ramp must be in (0, 0.5]")
    t = min(1.0, max(0.0, t))
    if t > 0.5:
        return 1.0 - travel(1.0 - t, ramp)
    if t < ramp:
        return 0.5 * (t - ramp / math.pi * math.sin(math.pi * t / ramp)) / (1 - ramp)
    return (t - ramp / 2) / (1 - ramp)


def shoot(scene, cam, pivot, extent, lamp, cfg, out):
    import bpy
    from mathutils import Vector

    if scene.render.engine == "CYCLES":
        prefs = bpy.context.preferences.addons["cycles"].preferences
        for backend in ["OPTIX", "CUDA", "HIP", "METAL"]:
            try:
                prefs.compute_device_type = backend
                prefs.get_devices()
                if any(d.type == backend for d in prefs.devices):
                    for device in prefs.devices:
                        device.use = device.type == backend
                    scene.cycles.device = "GPU"
                    break
            except (TypeError, RuntimeError):
                continue
    scene.render.film_transparent = False
    scene.render.use_motion_blur = True
    scene.render.motion_blur_shutter = 0.52
    scene.render.fps = cfg["fps"]
    scene.render.fps_base = 1
    scene.render.use_persistent_data = True
    for obj in scene.objects:
        if obj.type == "LIGHT":
            obj.hide_render = True
    cool = (0.64, 0.79, 1.0)
    warm = (1.0, 0.78, 0.54)
    for name, loc, energy, width, height, color in [
        ("North window", (-2, -2, 4), 195, 4, 0.74, (1.0, 0.97, 0.95)),
        ("Edge wash", (1, 3.5, 2), 62, 3, 0.16, cool),
        ("Warm strip", (3.8, -0.7, 1.4), 125, 0.31, 3, warm),
        ("Negative fill edge", (-4, 0.4, 1.4), 74, 0.6, 3, cool),
    ]:
        light = lamp(name, loc, (0, 0, 0), energy, width, color)
        light.data.shape = "RECTANGLE"
        light.data.size_y = height
    strip = lamp("Tracking strip", (0, -4, 2), (0, 0, 0), 120, 0.38, (1.0, 0.94, 0.86))
    strip.data.shape = "RECTANGLE"
    strip.data.size_y = 3.6
    bpy.ops.mesh.primitive_plane_add(size=160, location=(0, 0, -extent.z / 2 - 0.001))
    floor = bpy.context.object
    mat = bpy.data.materials.new("Slate")
    mat.use_nodes = True
    shader = mat.node_tree.nodes.get("Principled BSDF")
    shader.inputs["Base Color"].default_value = (0.008, 0.009, 0.015, 1)
    shader.inputs["Metallic"].default_value = 0.46
    shader.inputs["Roughness"].default_value = 0.34
    floor.data.materials.append(mat)
    lens = cam.data
    lens.dof.use_dof = True
    lens.dof.aperture_blades = 9
    lens.sensor_fit = "HORIZONTAL"
    n = cfg["motion_frames"]
    scene.frame_start = 0
    scene.frame_end = n - 1
    aspect = cfg["width"] / cfg["height"]
    fit = max(1.7, extent.x, extent.z * aspect, (extent.y * 0.68 + extent.z * 0.74) * aspect) * lens.lens / 36 * 1.72
    for i in range(-1, n + 1):
        t = max(0.0, min(1.0, i / (n - 1)))
        p = travel(t)
        yaw = -0.76 + 1.18 * p
        altitude = 0.24 + 0.51 * p
        near = max(1.7, extent.y * 0.5 + 0.67 * lens.lens / 55)
        distance = near * (fit / near) ** p
        heading = Vector((math.sin(yaw), -math.cos(yaw), 0))
        target = Vector((0, 0, extent.z * 0.09 * (1 - p)))
        target += heading * (0.418 * min(extent.x, extent.y) * (1 - p) ** 2)
        cam.location = (
            target + heading * (distance * math.cos(altitude)) + Vector((0, 0, distance * math.sin(altitude)))
        )
        cam.rotation_euler = (target - cam.location).to_track_quat("-Z", "Y").to_euler()
        lens.shift_x = -0.166 * p
        lens.dof.focus_distance = max(0.15, distance - 0.075 * min(extent.x, extent.y) * (1 - p))
        lens.dof.aperture_fstop = 2.15 + 1.8 * p
        sweep = -1.32 + 2.58 * (0.49 * t + 0.51 * p)
        strip.location = (3.9 * math.sin(sweep), -3.9 * math.cos(sweep), 1.5)
        strip.rotation_euler = (-strip.location).to_track_quat("-Z", "Y").to_euler()
        for obj, paths in [
            (cam, ("location", "rotation_euler")),
            (strip, ("location", "rotation_euler")),
            (lens, ("shift_x",)),
            (lens.dof, ("focus_distance", "aperture_fstop")),
        ]:
            for path in paths:
                obj.keyframe_insert(data_path=path, frame=i)
    files = []
    reuse = set(cfg.get("reuse", []))
    for i in range(n):
        scene.frame_set(i)
        path = out / f"dolly_{i:04d}.png"
        if i in reuse:
            files.append(str(path))
            continue
        scene.render.filepath = str(path)
        bpy.ops.render.render(write_still=True)
        files.append(str(path))
    return files
