"""Backdrop-dependent signed-distance lens optics shared by PPT poses and motion rendering."""

from __future__ import annotations

from functools import lru_cache
from io import BytesIO

import numpy as np
from PIL import Image, ImageDraw, ImageFilter
from pptx.util import Inches

from .exceptions import InvalidParameterError


def rect(lens, size, full=False):
    x, y, w, h = lens["rect"]
    x, y, w, h = x * size[0], y * size[1], w * size[0], h * size[1]
    if lens["kind"] in ("slider", "switch") and not full:
        x += (w - h) * lens.get("value", 0)
        w = h
    return x, y, w, h


def pixel_box(box, size):
    x, y, w, h = box
    a, b = max(0, min(size[0] - 1, round(x))), max(0, min(size[1] - 1, round(y)))
    return a, b, min(size[0], max(a + 1, round(x + w))), min(size[1], max(b + 1, round(y + h)))


@lru_cache(maxsize=12)
def _field(w, h, r):
    yy, xx = np.ogrid[:h, :w]
    xx = xx.astype(np.float32) + 0.5 - w / 2
    yy = yy.astype(np.float32) + 0.5 - h / 2
    qx, qy = abs(xx) - w / 2 + r, abs(yy) - h / 2 + r
    dx, dy = np.maximum(qx, 0), np.maximum(qy, 0)
    length = np.hypot(dx, dy)
    inside = r - length - np.minimum(np.maximum(qx, qy), 0)
    norm = np.maximum(length, 0.01)
    nx, ny = dx * np.sign(xx) / norm, dy * np.sign(yy) / norm
    return inside, nx, ny


def glass(scene, box, *, frost=0.45, radius=None, light=0.0, press=0.0, accent=0.0):
    """Refract the current underlying pixels. Tint the interior and trace opposing rim lights."""
    a, b, c, d = pixel_box(box, scene.size)
    w, h = c - a, d - b
    radius = min(w / 2, h / 2, radius if radius is not None else min(w, h) / 2)
    depth, nx, ny = _field(w, h, max(0.5, round(radius, 1)))
    scale = scene.width / 1600
    rim = max(2, min(radius * 0.55, 18 * scale))
    t = np.clip(depth / rim, 0, 1)
    slope = (1 - t) ** 2
    bend = rim * (0.8 + press * 0.3) * slope
    # Use a bounded local patch even on 4K sources.
    guard = int(2 * rim + 18 * scale) + 1
    patch = scene.crop(
        (max(0, a - guard), max(0, b - guard), min(scene.width, c + guard), min(scene.height, d + guard))
    ).convert("RGB")
    local_x = np.arange(w, dtype=np.float32) + min(a, guard)
    local_y = np.arange(h, dtype=np.float32)[:, None] + min(b, guard)
    xs = np.clip(np.rint(local_x - bend * nx).astype(int), 0, patch.width - 1)
    ys = np.clip(np.rint(local_y - bend * ny).astype(int), 0, patch.height - 1)
    sharp = np.asarray(patch)[ys, xs].astype(np.float32)
    if frost:
        blurred = np.asarray(patch.filter(ImageFilter.GaussianBlur(max(1, scale * 11))))[ys, xs]
        sharp += (blurred - sharp) * (frost * (0.22 + 0.78 * t))[:, :, None]
    tint = np.array([14, 19, 38], np.float32)
    sharp = sharp * (1 - 0.57 * frost) + tint * (0.48 * frost) + np.array([16, 19, 28], np.float32)
    sharp += np.array([5, 75, 54], np.float32) * accent
    sun = nx * (-0.52 + light * 0.85) + ny * (-0.78 - light * 0.24)
    edge = np.clip(1.25 - depth / max(0.8, scale * 2.3), 0, 1)
    streak = np.exp(-(((local_x - min(a, guard)) / w - 0.28 - 0.52 * light) ** 2) * 25)
    spec = edge * (52 + 143 * np.clip(abs(sun), 0, 1) ** 3) + slope * (13 + 37 * streak) + press * 25
    sharp += spec[:, :, None]
    pixels = np.empty((h, w, 4), np.uint8)
    pixels[:, :, :3] = np.clip(sharp, 0, 255)
    pixels[:, :, 3] = np.clip((depth + 0.5) * 255, 0, 255)
    return Image.fromarray(pixels)


def text_lines(lens):
    return [lens["label"], *lens.get("rows", [])] if lens["kind"] in ("button", "menu", "toast") else []


def track(image, lens):
    """The control's rail is separate from its traveling thumb."""
    if lens["kind"] not in ("switch", "slider"):
        return
    x, y, w, h = rect(lens, image.size, True)
    value = lens.get("value", 0)
    d = ImageDraw.Draw(image)
    r = h / 2
    if lens["kind"] == "switch":
        d.rounded_rectangle(
            (x, y, x + w, y + h), r, tuple(round(a + (b - a) * value) for a, b in zip((57, 60, 83), (48, 204, 152)))
        )
    else:
        thickness = max(2, h * 0.11)
        cy = y + r
        d.rounded_rectangle((x + r, cy - thickness, x + w - r, cy + thickness), thickness, "#45435C")
        d.rounded_rectangle((x + r, cy - thickness, x + r + (w - h) * value, cy + thickness), thickness, "#B3A6FF")


def optics(lens, width):
    kind = lens["kind"]
    return dict(
        frost={"focus": 0, "menu": 0.89, "toast": 0.75, "button": 0.58}.get(kind, 0.23),
        radius=width * 0.023 if kind == "menu" else None,
    )


def draw_native(stage):
    from .directed_slides import _line_units

    lens = stage.content.ui_lens
    if not lens:
        return
    x, y, w, h = stage.screen_box
    kind = lens["kind"]
    key = "!!lens_" + lens.get("id", "primary") + "::glass"
    with Image.open(stage.content.assets[0]) as source:
        scene = source.convert("RGB")
    iw, ih = scene.size

    def place(bitmap, box):
        stream = BytesIO()
        bitmap.save(stream, "PNG")
        return stage.slide.shapes.add_picture(stream, *(Inches(n) for n in box))

    def project(box):
        a, b, c, d = box
        return x + a * w / iw, y + b * h / ih, c * w / iw, d * h / ih

    if kind in ("slider", "switch"):
        track(scene, lens)
        rail = rect(lens, scene.size, True)
        rx, ry, rw, rh = project(rail)
        rail_name = key.replace("!!lens_", f"!!rail_{kind}_")
        value = lens.get("value", 0)
        if kind == "slider":
            left, top, length, height = rx + rh / 2, ry + rh * 0.39, rw - rh, rh * 0.22
            if length <= 0:
                raise InvalidParameterError("Slider width must exceed thumb diameter")
            stage.deck.rect(stage.slide, left, top, length, height, fill="45435C", radius=height / 2, name=rail_name)
            stage.deck.rect(
                stage.slide,
                left,
                top,
                max(0.001, length * value),
                height,
                fill="B3A6FF",
                radius=height / 2,
                name=rail_name.replace("!!rail_", "!!level_"),
            )
            if "readout" in lens:
                a, b, u, v = lens["readout"]
                stage.deck.text(
                    stage.slide,
                    x + a * w,
                    y + b * h,
                    u * w,
                    v * h,
                    f"{value:.0%}",
                    color="C5C6DB",
                    size=min(16, v * h * 39, u * w * 24),
                    align="r",
                    anchor="m",
                    name=f"amount_{stage.spec.slide_index}",
                )
        else:
            stage.deck.rect(
                stage.slide, rx, ry, rw, rh, fill="30CC98" if value >= 0.5 else "393C53", radius=rh / 2, name=rail_name
            )
    box = rect(lens, scene.size)
    px, py, pw, ph = project(box)
    if min(pw, ph) < 0.075:
        raise InvalidParameterError("The lens would be too small to read")
    image = glass(scene, box, **optics(lens, iw))
    if kind == "focus":
        # Keep the original UI lettering in the workspace when the highlight travels.
        di, _, _ = _field(*image.size, min(image.size) / 2)
        rim = np.clip(1 - di / 4, 0, 1)
        image = Image.new("RGBA", image.size, (201, 206, 255, 0))
        image.putalpha(Image.fromarray(np.uint8((32 + rim * 115) * np.clip(di + 0.5, 0, 1))))
    pic = place(image, (px, py, pw, ph))
    pic.name = key
    stage.boxes[key] = (px, py, pw, ph)
    stage.spec.subjects.append(key)
    stage.lens_actor = key
    lines = text_lines(lens)
    for i, label in enumerate(lines):
        row = ph / len(lines)
        size = min(20 if i == 0 else 16, int(row * 36), int(pw * 0.85 * 65 / _line_units(label)))
        if size < 11:
            raise InvalidParameterError("Increase the glass control size or shorten the label")
        stage.deck.text(
            stage.slide,
            px + pw * 0.075,
            py + (i + 0.16) * row,
            pw * 0.85,
            row * 0.68,
            label,
            anchor="m",
            align="l" if len(lines) > 1 else "c",
            bold=i == 0,
            size=size,
            color="FFFFFF",
            name=f"lens_caption_{stage.spec.slide_index}_{i}",
        )
        if i:
            stage.deck.rect(
                stage.slide, px + 0.075 * pw, py + i * row, pw * 0.85, 0.008, fill="FFFFFF", alpha=28, radius=0
            )


def link_lenses(stages, plan, timed):
    for stage in stages:
        lens = stage.content.ui_lens
        if lens and not timed and "jump" in lens:
            dest = stages[lens["jump"] - 1].slide
            x, y, w, h = stage.screen_box
            a, b, c, d = lens["rect"]
            hot = stage.deck.rect(
                stage.slide, x + w * a, y + h * b, w * c, h * d, fill="FFFFFF", alpha=0, name="Control link", radius=0
            )
            hot.click_action.target_slide = dest
    if plan.motion_intensity.value == "minimal":
        return
    for left, right, beat in zip(stages, stages[1:], plan.storyboard):
        key = getattr(left, "lens_actor", None)
        if (
            not key
            or key != getattr(right, "lens_actor", None)
            or left.content.must_be_static
            or right.content.must_be_static
        ):
            continue
        if max(abs(x - y) for x, y in zip(left.boxes[key], right.boxes[key])) < 0.1:
            continue
        beat.prev_hero, beat.next_hero = left.spec.visual_hero, right.spec.visual_hero
        beat.exiting_actors = []
        beat.entering_actors = []
        beat.handoff_actor = key
        beat.persisting_actors = [key, left.spec.visual_hero]
        beat.reason = "prism_lens"
        beat.transition_kind = "morph"
        beat.recommended_transition = "lens_" + right.content.ui_lens["kind"]
        beat.duration_ms = 600
