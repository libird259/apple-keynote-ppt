"""Classify movement inside a stationary picture frame."""
from __future__ import annotations

from pptx.oxml.ns import qn


def window(picture):
    left, top = picture.crop_left, picture.crop_top
    return left, top, 1 - left - picture.crop_right, 1 - top - picture.crop_bottom


def classify(start, end) -> str | None:
    """Compare normalized source windows, allowing OOXML crop rounding."""
    x, y, w, h = start
    u, v, width, height = end
    threshold = 0.02 - 1e-9
    if min(width, height, w, h) <= 0:
        return None
    if max(abs(width - w), abs(height - h)) >= threshold:
        return "infinite_push_in" if width * height < w * h else "infinite_pull_out"
    dx, dy = abs(x - u), abs(y - v)
    if max(dx, dy) < threshold:
        return None
    if min(dx, dy) >= threshold:
        return "diagonal_camera_travel"
    return "continuous_horizontal_pan" if dx > dy else "continuous_vertical_scroll"


def same_media(a, b):
    """Resolve package relationships without opening external images."""
    def source(shape):
        blip = shape._element.find(".//" + qn("a:blip"))
        rid = blip.get(qn("r:embed")) if blip is not None else None
        rel = shape.part.rels.get(rid)
        return rel.target_part if rel and not rel.is_external else None

    first = source(a)
    return first is not None and first is source(b)


def matched_crop(a, b):
    if not (a.is_picture and b.is_picture):
        return None
    motion = classify((a.crop_u, a.crop_v, a.crop_w, a.crop_h), (b.crop_u, b.crop_v, b.crop_w, b.crop_h))
    return motion if motion and same_media(a.shape, b.shape) else None
