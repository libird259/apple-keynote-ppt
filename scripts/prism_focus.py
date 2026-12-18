"""Local text anchors and layout-aware timing for PRISM software scenes."""

from __future__ import annotations

import json
import math
import os
import re
import subprocess
import unicodedata
from functools import lru_cache
from pathlib import Path

from .exceptions import InvalidParameterError


def windows_lines(path):
    import hashlib

    return _windows_lines(str(path), hashlib.sha256(Path(path).read_bytes()).digest())


@lru_cache(maxsize=16)
def _windows_lines(path, digest):
    if os.name != "nt":
        raise InvalidParameterError("Supply a ui_nodes map or an explicit lens box on this platform")
    script = Path(__file__).with_name("prism_ocr.ps1")
    try:
        out = subprocess.run(
            [
                "powershell.exe",
                "-NoProfile",
                "-NonInteractive",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                str(script),
                "-ImagePath",
                str(Path(path).resolve()),
            ],
            capture_output=True,
            check=True,
            timeout=25,
        )
        return json.loads(out.stdout.decode("utf-8-sig"))
    except (OSError, subprocess.SubprocessError, ValueError) as exc:
        raise InvalidParameterError("Windows OCR failed. Check installed OCR languages or supply ui_nodes.") from exc


def scoped_lines(path, scope):
    """Retry a crowded area at higher resolution in a temporary, local image."""
    from tempfile import TemporaryDirectory

    from PIL import Image, ImageOps

    with Image.open(path) as source, TemporaryDirectory() as folder:
        x, y, w, h = scope
        a, b = round(x * source.width), round(y * source.height)
        crop = source.crop((a, b, round((x + w) * source.width), round((y + h) * source.height)))
        if min(crop.size) < 2:
            return []
        scale = min(3, 2400 / max(crop.size))
        zoom = ImageOps.autocontrast(crop.convert("L")).resize(
            tuple(max(1, round(n * scale)) for n in crop.size), Image.Resampling.LANCZOS
        )
        if zoom.getpixel((0, 0)) < 100:
            zoom = ImageOps.invert(zoom)
        tmp = Path(folder) / "scope.png"
        zoom.convert("RGB").save(tmp)
        result = []
        for line in windows_lines(tmp):
            words = []
            for word in line["words"]:
                u, v, p, q = word["box"]
                words.append(
                    dict(
                        text=word["text"],
                        box=[
                            (a + crop.width * u) / source.width,
                            (b + crop.height * v) / source.height,
                            p * crop.width / source.width,
                            q * crop.height / source.height,
                        ],
                    )
                )
            result.append(dict(words=words))
        return result


def _norm(text):
    return "".join(unicodedata.normalize("NFKC", text).casefold().split())


class MissingTarget(InvalidParameterError):
    pass


def locate(lines, target, scope=(0, 0, 1, 1)):
    """Match complete contiguous words inside one row, with a unique spatial result."""
    from .prism import _box

    x, y, w, h = _box(scope)
    wanted = _norm(target)
    found = set()
    for line in lines:
        words = line.get("words", [line])
        for i in range(len(words)):
            phrase = ""
            boxes = []
            for word in words[i:]:
                phrase += _norm(word["text"])
                if not wanted.startswith(phrase):
                    break
                a, b, c, d = _box(word["box"])
                boxes.append((a, b, a + c, b + d))
                if phrase == wanted:
                    lft, top, rgt, bot = zip(*boxes)
                    left, right = min(lft), max(rgt)
                    upper, lower = min(top), max(bot)
                    if x <= (left + right) / 2 <= x + w and y <= (upper + lower) / 2 <= y + h:
                        found.add((left, upper, right - left, lower - upper))
                    break
    if not found:
        raise MissingTarget(f"Could not locate {target!r}. Check spelling or supply a box.")
    if len(found) != 1:
        raise InvalidParameterError(f"Found {len(found)} matches for {target!r}. Narrow scope or supply a box.")
    return next(iter(found))


def resolve(items):
    from .prism import _box

    evidence = []
    cache = {}
    for idx, item in enumerate(items, 1):
        lens = item.ui_lens
        if lens is None:
            continue
        if not isinstance(lens, dict) or len(item.assets) != 1 or item.content_kind != "interface":
            raise InvalidParameterError("A lens requires one interface screenshot")
        if lens.get("kind", "focus") not in ("focus", "menu", "button", "switch", "slider", "toast"):
            raise InvalidParameterError("Unknown lens kind")
        if not re.fullmatch(r"[a-zA-Z0-9_-]{1,40}", lens.get("id", "primary")):
            raise InvalidParameterError("Use a short lens id")
        target = lens.get("target")
        source = "box"
        if target is not None:
            if not isinstance(target, str) or not target.strip() or "box" in lens:
                raise InvalidParameterError("Use a nonempty target or a lens box")
            if item.ui_nodes is not None:
                lines = item.ui_nodes
                source = "nodes"
            else:
                path = item.assets[0]
                if path not in cache:
                    cache[path] = windows_lines(path)
                lines = cache[path]
                source = "windows_ocr"
            scope = _box(lens.get("scope", (0, 0, 1, 1)))
            try:
                box = locate(lines, target, scope)
            except MissingTarget:
                if source != "windows_ocr" or "scope" not in lens:
                    raise
                k = (path, scope)
                if k not in cache:
                    cache[k] = scoped_lines(path, scope)
                lines = cache[k]
                source = "scoped_ocr"
                try:
                    box = locate(lines, target, scope)
                except MissingTarget:
                    from .prism_glyph import glyph_box
                    box = glyph_box(path, target, scope)
                    if box is None:
                        raise
                    source = "glyph_match"
            x, y, w, h = box
            pad = lens.get("padding", [0.013, 0.014])
            if len(pad) not in (2, 4) or not all(isinstance(v, (float, int)) and 0 <= v <= 0.25 for v in pad):
                raise InvalidParameterError("Lens padding needs two or four normalized lengths")
            a, b = max(0, x - pad[0]), max(0, y - pad[1])
            bounds = (a, b, min(1, x + w + pad[-2]) - a, min(1, y + h + pad[-1]) - b)
        else:
            bounds = _box(lens.get("box", ()))
        kind = lens.get("kind", "focus")
        value = lens.get("value", 0)
        if not isinstance(value, (float, int)) or not 0 <= value <= 1:
            raise InvalidParameterError("A lens value must be between 0 and 1")
        if kind in ("slider", "switch") and bounds[2] <= bounds[3] * 0.65:
            raise InvalidParameterError("Use a horizontal track")
        if "readout" in lens:
            _box(lens["readout"])
            if kind != "slider":
                raise InvalidParameterError("Only sliders support a percentage readout")
        rows = lens.get("rows", [])
        if kind in ("button", "menu", "toast") and not lens.get("label"):
            raise InvalidParameterError("A glass control needs a label")
        if (
            not isinstance(rows, list)
            or len(rows) > 5
            or (rows and kind != "menu")
            or not all(
                isinstance(v, str) and v.strip() and len(v.splitlines()) == 1 for v in [lens.get("label", "ok"), *rows]
            )
        ):
            raise InvalidParameterError("Use up to five short menu rows")
        if "jump" in lens and (type(lens["jump"]) is not int or not 1 <= lens["jump"] <= len(items)):
            raise InvalidParameterError("Unknown destination slide")
        item.ui_lens = dict(lens, kind=kind, rect=bounds)
        evidence.append(
            dict(
                slide=idx,
                source=source,
                kind=kind,
                target=target,
                box=bounds,
                candidates=sum(len(line.get("words", [line])) for line in lines) if target else 0,
            )
        )
    return evidence


def beat_timing(stages, plan):
    """Derive incoming durations from distance, scale, gesture and reading load."""
    if plan.motion_intensity.value == "minimal":
        return
    factor = {"balanced": 0.88, "cinematic": 1.0, "showcase": 1.09}[plan.motion_intensity.value]
    for stage in stages:
        c = stage.content
        if c.content_kind == "interface":
            lens = c.ui_lens or {}
            rows = len(lens.get("rows", []))
            complexity = 1 + min(0.45, 0.11 * rows + 0.08 * len((c.ui_input or {}).get("parts", [])))
            stage.spec.reading_weight *= (
                complexity
                * {"slider": 0.68, "switch": 0.6, "button": 0.8, "toast": 1.12}.get(lens.get("kind"), 1)
                / c.ui_pace
            )
    for left, right, beat in zip(stages, stages[1:], plan.storyboard):
        if beat.transition_kind != "morph" or not beat.handoff_actor.startswith(("!!prism_", "!!panel_", "!!lens_")):
            continue
        a, b = [s.boxes[beat.handoff_actor] for s in (left, right)]
        dist = math.hypot(a[0] - b[0] + (a[2] - b[2]) / 2, a[1] - b[1] + (a[3] - b[3]) / 2)
        ratio = math.sqrt((b[2] * b[3]) / (a[2] * a[3]))
        base = 425 + min(480, dist * 65) + min(270, abs(math.log(ratio)) * 205)
        if ratio < 0.88:
            base *= 0.81
        lens = right.content.ui_lens or {}
        if beat.handoff_actor.startswith("!!lens_"):
            gesture = lens["kind"]
            prev = (left.content.ui_lens or {}).get("kind")
            if gesture == prev == "switch":
                base = 365
            elif gesture == prev == "slider":
                base = 570 + min(440, dist * 94)
            elif gesture == "menu":
                base = 775 + min(140, dist * 35)
            elif gesture == "focus":
                base = 390 + min(395, dist * 98)
            elif gesture == "button" and prev == "menu":
                base = 485
            elif gesture == "toast":
                base = 600
        beat.duration_ms = round(max(350, min(1450, base * factor / right.content.ui_pace)) / 5) * 5
