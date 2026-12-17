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


# All cuts are windows on the same timeline and share their endpoint poses.
SHOT_RANGES = {"nocturne": (0., 1.), "umbra": (0., .30), "zenith": (.30, .63), "afterglow": (.63, 1.)}


def nocturne_pose(shot, t, extent, lens, aspect, copy_side):
    """Plan camera and lighting in normalized product space. Angles are radians."""
    start, stop = SHOT_RANGES[shot]
    phase = start + (stop - start) * max(0., min(1., t))
    x, y, z = extent
    drift = travel(phase, .16)
    rise = travel((phase - .10) / .52, .30)
    land = travel((phase - .57) / .43, .31)
    wide = travel((phase - .53) / .47, .27)
    reveal = travel(phase / .53, .28)
    yaw = -.82 + .91 * drift + .26 * land + .15 * (rise - land)
    pitch = .14 + 1.12 * rise - .57 * land
    shift = {"left": -.188, "right": .188, "none": 0.}[copy_side] * wide
    # Fit the projected corners at the final pose, including the text gutter.
    half_w = (x * math.cos(.35) + y * math.sin(.35)) * .5
    planar = (x * math.sin(.35) + y * math.cos(.35)) * .5
    half_h = planar * math.sin(.69) + .5 * z * math.cos(.69)
    depth = planar * math.cos(.69) + .5 * z * math.sin(.69)
    far = depth + lens / 36 * max(half_w / (.46 - abs(shift)), half_h * aspect / .44)
    radius = min(x, y) * .5
    target_y = .79 * radius * (1 - rise)
    target_z = z * (.22 + .24 * rise) * (1 - wide)
    close = max(1.40 * lens / 55, .60 * z * aspect * lens / 36, .45 * max(x, y))
    dial = max(1.3 * radius * lens / 36, z * .7, .55)
    distance = close * (dial / close) ** rise
    distance *= (max(far, dial) / dial) ** wide
    return dict(yaw=yaw, pitch=pitch, distance=distance, shift=shift,
                target_y=target_y, target_z=target_z,
                focus=distance - .18 * radius * (1-rise) - .10 * z * wide,
                aperture=3.1 + 2.4 * rise + 2.5 * wide, reveal=reveal,
                strip_energy=20 + 74 * travel(phase, .25), sweep=-1.42 + 2.64 * travel(phase, .22), wide=wide)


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
    shot = cfg.get("shot", "classic")
    night = shot in SHOT_RANGES
    cool = (0.64, 0.79, 1.0)
    warm = (1.0, 0.78, 0.54)
    rig = [
        ("North window", (-2, -2, 4), 195, 4, 0.74, (1.0, 0.97, 0.95)),
        ("Edge wash", (1, 3.5, 2), 62, 3, 0.16, cool),
        ("Warm strip", (3.8, -0.7, 1.4), 125, 0.31, 3, warm),
        ("Negative fill edge", (-4, 0.4, 1.4), 74, 0.6, 3, cool),
    ]
    if night:
        rig = [
            ("Silk", (-3.6, -2.6, 3.8), 145, 3.8, 1.75, (.82, .9, 1.)),
            ("Arctic rim", (-1.1, 3.2, 1.85), 112, 3.4, .23, (.42, .68, 1.)),
            ("Amber edge", (3.7, .85, 1.3), 82, .32, 2.8, (1., .64, .38)),
            ("Low bounce", (0, -3.1, .24), 14, 2.5, .34, (.60, .75, 1.)),
        ]
    lights = []
    for name, loc, energy, width, height, color in rig:
        light = lamp(name, loc, (0, 0, 0), energy, width, color)
        lights.append((light.data, energy))
        light.data.shape = "RECTANGLE"
        light.data.size_y = height
    strip = lamp("Tracking strip", (0, -4, 2), (0, 0, 0), 120, 0.38, (1.0, 0.94, 0.86))
    strip.data.shape = "RECTANGLE"
    strip.data.size_y = 3.6
    if night:
        strip.data.size = .22
        strip.data.size_y = 2.9
        strip.data.color = (.78, .9, 1.)
        strip.data.energy = 94
        bg = scene.world.node_tree.nodes.get("Background")
        if bg:
            bg.inputs[1].default_value = .16
    bpy.ops.mesh.primitive_plane_add(size=160, location=(0, 0, -extent.z / 2 - 0.001))
    floor = bpy.context.object
    mat = bpy.data.materials.new("Slate")
    mat.use_nodes = True
    shader = mat.node_tree.nodes.get("Principled BSDF")
    shader.inputs["Base Color"].default_value = (0.008, 0.009, 0.015, 1)
    shader.inputs["Metallic"].default_value = 0.46
    shader.inputs["Roughness"].default_value = 0.34
    if night:
        shader.inputs["Base Color"].default_value = (.005, .007, .014, 1.)
        shader.inputs["Roughness"].default_value = .46
        shader.inputs["Metallic"].default_value = .17
    floor.data.materials.append(mat)
    lens = cam.data
    lens.dof.use_dof = True
    lens.dof.aperture_blades = 9
    lens.sensor_fit = "HORIZONTAL"
    n = cfg["motion_frames"]
    if night:
        # Sparse proof frames must not smear a full camera move into a single sample.
        a, b = SHOT_RANGES[shot]
        scene.render.motion_blur_shutter = .42 * min(1., (n - 1) / (180 * (b - a)))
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
        if night:
            pose = nocturne_pose(shot, t, extent, lens.lens, aspect, cfg["copy_side"])
            yaw, altitude, distance = pose["yaw"], pose["pitch"], pose["distance"]
        heading = Vector((math.sin(yaw), -math.cos(yaw), 0))
        target = Vector((0, 0, extent.z * 0.09 * (1 - p)))
        target += heading * (0.418 * min(extent.x, extent.y) * (1 - p) ** 2)
        if night:
            target = heading * pose["target_y"] + Vector((0, 0, pose["target_z"]))
        cam.location = (
            target + heading * (distance * math.cos(altitude)) + Vector((0, 0, distance * math.sin(altitude)))
        )
        cam.rotation_euler = (target - cam.location).to_track_quat("-Z", "Y").to_euler()
        lens.shift_x = -0.166 * p
        lens.dof.focus_distance = max(0.15, distance - 0.075 * min(extent.x, extent.y) * (1 - p))
        lens.dof.aperture_fstop = 2.15 + 1.8 * p
        sweep = -1.32 + 2.58 * (0.49 * t + 0.51 * p)
        if night:
            lens.shift_x = pose["shift"]
            lens.dof.focus_distance = max(.1, pose["focus"])
            lens.dof.aperture_fstop = pose["aperture"]
            sweep = pose["sweep"]
            strip.data.energy = pose["strip_energy"]
            strip.data.keyframe_insert(data_path="energy", frame=i)
            for j, (light, energy) in enumerate(lights):
                level = (.11 + .89 * pose["reveal"], 1. - .48 * pose["wide"],
                         .35 + .65 * pose["wide"], pose["reveal"])[j]
                light.energy = energy * level
                light.keyframe_insert(data_path="energy", frame=i)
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
