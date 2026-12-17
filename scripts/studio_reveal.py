"""Connect a named studio render to an editable PowerPoint title."""

from __future__ import annotations

import json
from pathlib import Path

import numpy as np
from PIL import Image

from .directed_slides import _line_units
from .exceptions import InvalidParameterError
from .frame_scan import iter_frames
from .morph_engine import clear_transition, set_slide_dwell
from .product_stage import insert_studio_clip


def _check_clip(clip, paths, fps):
    """Check cadence and representative poses before adding any slides."""
    sample = {0, len(paths) // 2, len(paths) - 1}
    count = 0
    for i, time, rgb in iter_frames(clip, width=320):
        if abs(time - i / fps) > .25 / fps or i >= len(paths):
            raise InvalidParameterError("Movie cadence or length differs from the studio manifest")
        if i in sample:
            with Image.open(paths[i]) as image:
                w, h = rgb.shape[1], rgb.shape[0]
                if abs(w / h - 16/9) > .025 or abs(image.width / image.height - 16/9) > .001:
                    raise InvalidParameterError("Studio reveal needs a 16:9 render")
                ref = np.asarray(image.convert("RGB").resize((w, h), Image.Resampling.BOX), dtype=np.float32)
            error = np.abs(ref - rgb).mean(axis=2)
            if error.mean() > 6 or np.percentile(error, 99) > 40:
                raise InvalidParameterError(f"Movie and studio frame {i} disagree")
        count += 1
    if count != len(paths):
        raise InvalidParameterError("Incomplete studio movie")


def studio_reveal(deck, folder, title, *, auto_advance=False, hold_ms=2600, accent="91D8FF", notes=""):
    """Return (movie slide or None, title slide). The presenter controls paging by default."""
    root = Path(folder).resolve()
    manifest = json.loads((root / "render_manifest.json").read_text(encoding="utf-8"))
    side = manifest.get("copy_side")
    if manifest.get("shot") not in ("nocturne", "afterglow") or side not in ("left", "right"):
        raise InvalidParameterError("Choose nocturne or afterglow with space for a title")
    if abs(deck.sw / deck.sh - 16/9) > .001:
        raise InvalidParameterError("Studio reveal needs a 16:9 deck")
    images = manifest.get("images")
    fps = manifest.get("fps")
    if not isinstance(images, list) or len(images) < 2 or type(fps) is not int or fps < 1:
        raise InvalidParameterError("Incomplete shot manifest")
    # A studio directory may have been moved. Never follow paths supplied by a manifest.
    paths = [root / f"dolly_{i:04d}.png" for i in range(len(images))]
    clip = root / "dolly.mp4"
    lines = title.splitlines()
    if not 1 <= len(lines) <= 2 or any(not line.strip() for line in lines):
        raise InvalidParameterError("Provide one or two nonempty title lines")
    if auto_advance and (type(hold_ms) is not int or not 1200 <= hold_ms <= 4294967295):
        raise InvalidParameterError("Allow at least 1200 ms for the title")
    width, height = deck.sw * .345, deck.sh * .335
    size = min(64, int(width * 62 / max(map(_line_units, lines))), int(height * 48 / len(lines)))
    if size < 22:
        raise InvalidParameterError("Shorten the title to keep it legible")
    with Image.open(paths[-1]) as last:
        if abs(last.width / last.height - 16/9) > .001:
            raise InvalidParameterError("Studio reveal needs a 16:9 render")
        last.load()
    movie = None
    if not deck.reduced_motion:
        _check_clip(clip, paths, fps)
        ms = round(len(paths) * 1000 / fps)
        movie = insert_studio_clip(deck, clip, paths[0], milliseconds=ms)
        if auto_advance:
            set_slide_dwell(movie, ms)
        else:
            clear_transition(movie)
    page = deck.new_slide(bg="05070B", notes=notes)
    page.shapes.add_picture(str(paths[-1]), 0, 0, deck.prs.slide_width, deck.prs.slide_height)
    x = deck.sw * .065 if side == "left" else deck.sw * .59
    top = (deck.sh - height) / 2
    align = "l" if side == "left" else "r"
    if auto_advance and not deck.reduced_motion:
        deck.kinetic_title(page, lines, box=(x, top, width, height), size=size,
                           align=align, accent=accent, duration_ms=740, stagger_ms=135)
    else:
        # Previous in PowerPoint undoes a build before it goes back a slide.
        line_height = height / len(lines)
        for i, line in enumerate(lines):
            deck.text(page, x, top + i * line_height, width, line_height, line, size=size,
                      bold=True, align=align, anchor="m", color=accent if i == len(lines) - 1 else None)
    if auto_advance:
        set_slide_dwell(page, hold_ms)
    return movie, page
