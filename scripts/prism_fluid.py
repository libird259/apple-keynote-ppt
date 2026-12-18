"""Render a 16:9 full-screen lens sequence with frame-specific optics and continuous easing."""

from __future__ import annotations

import math
from functools import lru_cache
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

from .deck_builder import DeckBuilder
from .exceptions import InvalidParameterError
from .prism_glass import glass, optics, pixel_box, rect, text_lines, track
from .product_stage import insert_studio_clip


def smooth(t):
    t = max(0, min(1, t))
    return t * t * t * (10 + t * (-15 + t * 6))


def position(t, kind):
    if t <= 0 or t >= 1:
        return float(t >= 1)
    if kind == "slider":
        return smooth(t)
    # Damped step with zero velocity at launch. Settle exactly into the destination.
    damping, frequency = {"switch": (6.7, 7.0), "menu": (6.6, 5.6), "button": (7.5, 4.3), "toast": (7.2, 5.7)}.get(
        kind, (7.8, 4.8)
    )
    error = math.exp(-damping * t) * (math.cos(frequency * t) + damping / frequency * math.sin(frequency * t))
    return 1 - error * (1 - smooth((t - 0.65) / 0.35))


def lerp(a, b, t):
    return a + (b - a) * t


@lru_cache(maxsize=48)
def _face(size, bold, cjk):
    for file in (
        ("msyhbd.ttc" if bold else "msyh.ttc", "NotoSansCJK-Regular.ttc")
        if cjk
        else ("seguisb.ttf" if bold else "segoeui.ttf", "DejaVuSans.ttf")
    ):
        try:
            return ImageFont.truetype(file, size)
        except OSError:
            continue
    raise InvalidParameterError("Install a font for the requested script")


def _labels(tile, lens, opacity):
    lines = text_lines(lens)
    if not lines or opacity <= 0:
        return
    w, h = tile.size
    row = h / len(lines)
    layer = Image.new("RGBA", tile.size)
    d = ImageDraw.Draw(layer)
    for i, label in enumerate(lines):
        a = round(255 * smooth((opacity - i * 0.065) / (1 - i * 0.065)))
        sz = round(row * (0.37 if i == 0 else 0.3))
        face = _face(max(8, sz), i == 0, not label.isascii())
        if face.getlength(label) > w * 0.83:
            face = _face(max(8, int(sz * w * 0.83 / face.getlength(label))), i == 0, not label.isascii())
        if i:
            d.line((0.075 * w, i * row, w * 0.925, i * row), fill=(255, 255, 255, a // 4), width=1)
        d.text(
            (w * 0.075 if len(lines) > 1 else w / 2, (i + 0.5) * row),
            label,
            font=face,
            fill=(255, 255, 255, a),
            anchor="lm" if len(lines) > 1 else "mm",
        )
    tile.alpha_composite(layer)


def _control(scene, lens):
    track(scene, lens)
    if "readout" in lens:
        x, y, w, h = lens["readout"]
        size = max(8, round(min(h * scene.height * 0.52, w * scene.width * 0.34)))
        ImageDraw.Draw(scene).text(
            ((x + w) * scene.width, (y + h / 2) * scene.height),
            f"{lens.get('value', 0):.0%}",
            anchor="rm",
            font=_face(size, False, False),
            fill="#C5C6DB",
        )


def motion_frame(a, b, source, target, t):
    """Re-sample the refractive layer after the screen and control rail have moved."""
    kind = target["kind"]
    prev = source["kind"]
    same = kind == prev
    u = position(t, kind)
    v = max(0, min(1, u))
    fade = smooth(t) if kind != "switch" else smooth((t - 0.12) / 0.77)
    scene = a.copy() if a is b or fade == 0 else b.copy() if fade == 1 else Image.blend(a, b, fade)
    if same and kind in ("slider", "switch"):
        interpolated = dict(source, value=lerp(source.get("value", 0), target.get("value", 0), v))
        _control(scene, interpolated)
    elif not same:
        base = scene.copy()
        _control(base, source)
        _control(scene, target)
        scene = Image.blend(base, scene, fade)
    start, end = rect(source, a.size), rect(target, b.size)
    x, y, w, h = [lerp(j, k, u) for j, k in zip(start, end)]
    # Compression at contact, stretch on acceleration, then settle.
    press = math.sin(math.pi * min(1, t * 4)) ** 2
    stretch = 0.045 * math.sin(math.pi * t) ** 2 if same and kind in ("slider", "switch") else 0
    sx, sy = 1 - 0.055 * press + stretch, 1 - 0.055 * press - stretch
    w, h = max(3, w), max(3, h)
    w, h = min(w * sx, a.width), min(h * sy, a.height)
    box = (min(a.width - w, max(0, x + (1 - sx) * w / 2)), min(a.height - h, max(0, y + (1 - sy) * h / 2)), w, h)
    first, last = optics(source, a.width), optics(target, b.width)
    radius = lerp(first["radius"] or min(start[2:]) / 2, last["radius"] or min(end[2:]) / 2, v)
    tile = glass(
        scene,
        box,
        radius=radius,
        frost=lerp(first["frost"], last["frost"], v),
        light=math.sin(math.pi * t) ** 2,
        press=press,
    )
    if t < 0.5:
        _labels(tile, source, 1 - smooth(t / 0.23))
    else:
        _labels(tile, target, smooth((t - 0.50) / 0.42))
    scene.paste(tile, pixel_box(box, scene.size)[:2], tile.getchannel("A"))
    return scene


def render(run, items, plan, *, fps=60, size=(1920, 1080)):
    import av

    run = Path(run)
    if len(items) != len(plan["prism_lenses"]) or any(
        c.content_kind != "interface"
        or any((c.title, c.summary, c.points, c.metrics, c.specs, c.ui_input, c.ui_panel, c.ui_tap))
        for c in items
    ):
        raise InvalidParameterError(
            "Fluid requires full-screen interface slides with one lens and no extra copy or cues"
        )
    lenses = [dict(c.ui_lens, rect=entry["box"], kind=entry["kind"]) for c, entry in zip(items, plan["prism_lenses"])]

    @lru_cache(maxsize=2)
    def source(path):
        with Image.open(path) as raw:
            if abs(raw.width / raw.height - 16 / 9) > 0.003:
                raise InvalidParameterError("Use 16:9 captures for fluid rendering")
            return raw.convert("RGB").resize(size, Image.Resampling.LANCZOS)

    clip = run / "fluid.mp4"
    poster = run / "fluid-cover.png"
    frame_count = 0
    elapsed = 0
    windows = []
    with av.open(str(clip), "w") as movie:
        stream = movie.add_stream("libx264", rate=fps)
        stream.width, stream.height = size
        stream.pix_fmt = "yuv420p"
        stream.options = {"crf": "16", "preset": "veryfast", "threads": "6"}

        def emit(image, repeats=1):
            nonlocal frame_count
            frame = av.VideoFrame.from_image(image).reformat(format="yuv420p")
            for _ in range(repeats):
                frame.pts = frame_count
                movie.mux(stream.encode(frame))
                frame_count += 1

        for i, (item, lens, slide) in enumerate(zip(items, lenses, plan["slides"])):
            scene = source(item.assets[0])
            pose = motion_frame(scene, scene, lens, lens, 0)
            if not i:
                pose.save(poster)
            elapsed += slide["estimated_hold_sec"]
            hold = round(elapsed * fps) - frame_count
            if hold < 1:
                raise InvalidParameterError("Provide at least one video frame for each hold")
            emit(pose, hold)
            if i == len(items) - 1:
                break
            beat = plan["storyboard"][i]
            after = source(items[i + 1].assets[0])
            next_lens = lenses[i + 1]
            elapsed += beat["duration_ms"] / 1000
            count = round(elapsed * fps) - frame_count
            windows.append(dict(start=frame_count, frames=count, kind=next_lens["kind"]))
            spatial = beat["transition_kind"] == "morph" and beat["handoff_actor"].startswith("!!lens_")
            if not spatial:
                end = motion_frame(after, after, next_lens, next_lens, 0)
            for k in range(1, count + 1):
                t = k / (count + 1)
                emit(motion_frame(scene, after, lens, next_lens, t) if spatial else Image.blend(pose, end, smooth(t)))
        movie.mux(stream.encode())
    source.cache_clear()
    with av.open(str(clip)) as video:
        decoded = 0
        for f in video.decode(video=0):
            if abs(float(f.time) - decoded / fps) > 1 / (2 * fps):
                raise RuntimeError("Unexpected presentation timestamp in fluid output")
            decoded += 1
        if decoded != frame_count:
            raise RuntimeError("Incomplete fluid export")
    deck = DeckBuilder("PRISM · Fluid")
    insert_studio_clip(deck, clip, poster, milliseconds=round(frame_count * 1000 / fps))
    deck.save(run / "fluid.pptx")
    return dict(fps=fps, frames=decoded, transitions=windows)
