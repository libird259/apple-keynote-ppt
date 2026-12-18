"""Conservative local glyph verification for short labels missed by scoped OCR."""

from __future__ import annotations

from pathlib import Path

import numpy as np
from PIL import Image, ImageDraw, ImageFont

from .exceptions import InvalidParameterError


def _runs(mask, gap=0):
    active = np.flatnonzero(mask)
    if not len(active):
        return
    for group in np.split(active, np.flatnonzero(np.diff(active) > gap + 1) + 1):
        yield int(group[0]), int(group[-1]) + 1


def _signature(mask):
    im = Image.fromarray(mask.astype(np.uint8) * 255)
    box = im.getbbox()
    if not box:
        return None
    im = im.crop(box)
    pixels = np.array(im.resize((64, 36), Image.Resampling.BILINEAR), dtype=np.float32) / 255
    return im.width / im.height, pixels


def _exemplar(text, font):
    left, top, right, bottom = font.getbbox(text)
    if right <= left or bottom <= top:
        return None
    im = Image.new("L", (right - left, bottom - top))
    ImageDraw.Draw(im).text((-left, -top), text, font=font, fill=255)
    return _signature(np.array(im) > 110)


def glyph_box(path, target, scope, fonts=("msyhbd.ttc", "msyh.ttc", "seguisb.ttf", "segoeui.ttf")):
    """Require an entire isolated word and a close shape match, never fuzzy OCR spelling."""
    if not 2 <= len(target) <= 16 or not target.isalnum():
        return None
    x, y, w, h = scope
    with Image.open(Path(path)) as image:
        iw, ih = image.size
        ox, oy = round(iw * x), round(ih * y)
        data = np.asarray(image.crop((ox, oy, round(iw * (x + w)), round(ih * (y + h)))).convert("L"), dtype=np.int16)
    if not data.size or data.size > 4_000_000:
        return None
    diff = abs(data - np.median(data, axis=1, keepdims=True))
    # A small label may occupy less than 1% of the crop. Estimate contrast
    # from the ink, using the same coverage cutoff as the rendered reference.
    ink = diff[diff > 32]
    if not ink.size:
        return None
    fg = diff > max(44, float(np.percentile(ink, 97)) * (110 / 255))
    matches = []
    exemplars = {}
    for a, b in _runs(fg.sum(axis=1) >= 2, 1):
        if b - a < 8 or b - a > 96:
            continue
        for c, d in _runs(fg[a:b].any(axis=0), max(2, round((b - a) * 0.26))):
            if d - c < 8 or d - c > 22 * (b - a):
                continue
            sig = _signature(fg[a:b, c:d])
            if sig is None:
                continue
            ratio, pixels = sig
            best = 1.0
            for name in fonts:
                for size in range(max(8, b - a - 2), int((b - a) * 1.4) + 2):
                    key = (name, size)
                    if key not in exemplars:
                        try:
                            font = ImageFont.truetype(name, size)
                        except OSError:
                            exemplars[key] = None
                            continue
                        # Never accept a repeated missing-glyph box as a word.
                        missing = bytes(font.getmask("\U0010ffff"))
                        exemplars[key] = (
                            None
                            if any(bytes(font.getmask(ch)) == missing for ch in target)
                            else _exemplar(target, font)
                        )
                    ref = exemplars[key]
                    if ref and abs(ratio / ref[0] - 1) < 0.08:
                        best = min(best, float(abs(pixels - ref[1]).mean()))
            if best < 0.105:
                matches.append((best, ((ox + c) / iw, (oy + a) / ih, (d - c) / iw, (b - a) / ih)))
    if len(matches) > 1:
        raise InvalidParameterError(f"Multiple glyph candidates for {target!r}. Narrow the scope.")
    return matches[0][1] if matches and matches[0][0] < 0.062 else None
