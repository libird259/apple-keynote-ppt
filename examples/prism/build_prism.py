"""Draw an original fictional app on a 1600 x 900 grid, then run the same CLI as any screenshot story."""

from __future__ import annotations

import argparse
import json
import math
import sys
from functools import lru_cache
from pathlib import Path

import numpy as np
from PIL import Image, ImageDraw, ImageFont

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
from scripts.prism_pipeline import build

INK, WHITE, GRAY = "#0B0B10", "#F6F6FA", "#9999A8"
PINK, IRIS, PANEL = "#FFAE9F", "#BCB2FF", "#1B1B23"
SWATCHES = ["#FFDC97", "#FF946F", "#DE5592", "#854CDE", "#311777"]


@lru_cache
def landscape(index=0):
    """Illustrate a set of spectral dune prints without stock imagery."""
    w, h = (1500, 1000) if not index else (525, 350)
    y, x = np.mgrid[:h, :w].astype("float32")
    x, y = x / w, y / h
    z = index * 0.71
    u, v = 0.68 + 0.18 * math.sin(z * 4), 0.39 + 0.1 * math.sin(z * 7)
    d = np.hypot(1.5 * (x - u), y - v)
    glow = np.exp(-d * 3.3)

    def color(hexcode):
        return np.array(list(bytes.fromhex(hexcode)), dtype=np.float32)

    def mix(a, b, t):
        return a + (b - a) * np.clip(t, 0, 1)[:, :, None]

    sky = mix(color("28099F"), color("FF6B9D"), y * 1.92 + 0.18 * x)
    sky = mix(sky, color("FFD873"), glow * 1.8)
    sky = mix(sky, color("FFF4B4"), (0.109 - d) * h)
    for j, (hi, low) in enumerate(
        [
            ("FF865C", "C32179"),
            ("F75473", "80209A"),
            ("C22B94", "421EBD"),
            ("7C48ED", "241174"),
            ("5231D1", "18064F"),
            ("21156E", "09032D"),
        ]
    ):
        ridge = 0.48 + j * 0.085 + 0.108 * np.sin(4.2 * x + j * 1.35 + z) + 0.038 * np.sin(8 * x + j * 0.8 - z)
        depth = y - ridge
        layer = mix(color(hi), color(low), (depth * 4.5) ** 2 + (0.2 + 0.17 * np.cos(6 * x + j)))
        layer = mix(layer, color("FFAE6C"), glow * 1.1 * (1 - j / 5))
        layer += np.exp(-abs(depth) * 155)[:, :, None] * np.array([47, 24, 15])
        sky = mix(sky, layer, depth * h)
    sky += np.random.default_rng(index).normal(0, 1.65, (h, w, 1))
    if index:
        sky = sky[:, :, [(1, 2, 0), (2, 1, 0), (2, 0, 1), (0, 2, 1), (1, 0, 2)][index - 1]]
    return Image.fromarray(sky.clip(0, 255).astype("uint8"))


@lru_cache
def font(size, bold):
    for face in (("seguisb.ttf" if bold else "segoeui.ttf"), ("DejaVuSans-Bold.ttf" if bold else "DejaVuSans.ttf")):
        try:
            return ImageFont.truetype(face, size)
        except OSError:
            continue
    raise OSError("Install Segoe UI or DejaVu Sans")


class Canvas:
    def __init__(self, mobile=False):
        self.image = Image.new("RGB", (600, 1200) if mobile else (1600, 900), INK)
        self.d = ImageDraw.Draw(self.image)
        self.focus = None

    def text(self, x, y, txt, sz=23, col=WHITE, bold=False, align="l"):
        self.d.text((x, y), txt, font=font(sz, bold), fill=col, anchor=align + "m")

    def pill(self, x, y, w, h, col=PANEL, r=28, edge=None):
        self.d.rounded_rectangle((x, y, x + w - 1, y + h - 1), r, col, edge, 2)

    def mark(self, x=60, y=44):
        for i, c in enumerate((IRIS, "#EF7BCD", PINK)):
            self.d.arc((x + i * 7, y + i * 7, x + 42 - i * 7, y + 42 - i * 7), 125, 400, c, 5)
        self.text(x + 56, y + 18, "Aura", 34, WHITE, True)

    def top(self, tab):
        self.mark()
        for i, label in enumerate(["Library", "Studio", "Palettes"]):
            x = 650 + i * 150
            if tab == i:
                self.pill(x - 68, 40, 136, 52)
            self.text(x, 64, label, 22, WHITE if tab == i else GRAY, tab == i, "m")
        self.pill(1482, 36, 56, 56, "#37304A")
        self.text(1510, 63, "AL", 20, IRIS, True, "m")
        self.d.line((57, 124, 1543, 124), "#292933", 2)

    def art(self, x, y, w, i=0, r=26):
        h = round(w / 1.5)
        mask = Image.new("L", (w, h))
        ImageDraw.Draw(mask).rounded_rectangle((0, 0, w - 1, h - 1), r, 255)
        self.image.paste(landscape(i).resize((w, h), Image.Resampling.LANCZOS), (x, y), mask)
        if not i:
            iw, ih = self.image.size
            self.focus = [x / iw, y / ih, w / iw, h / ih]

    def palette(self, x, y, size, gap=12):
        for i, color in enumerate(SWATCHES):
            self.pill(x + (size + gap) * i, y, size, size, color, size // 2)


def story(folder):
    folder.mkdir(parents=True, exist_ok=True)
    slides = []

    def take(c, hint=False, **extra):
        path = folder / f"state-{len(slides) + 1:02d}.png"
        c.image.save(path, compress_level=2)
        if hint:
            extra["ui_region"] = c.focus
        slides.append(dict(image=path.name, min_hold_sec=1.5, **extra))

    c = Canvas()
    c.art(690, 125, 810, r=47)
    c.mark(114, 244)
    c.text(108, 369, "Hold on", 92, WHITE, True)
    c.text(108, 467, "to a feeling.", 92, WHITE, True)
    c.text(116, 604, "A color studio for your photos.", 29, GRAY)
    c.palette(1065, 726, 46, 29)
    take(c)

    c = Canvas()
    c.top(0)
    c.text(60, 199, "Recent", 52, WHITE, True)
    c.text(1532, 209, "Sort by date   ↓", 23, GRAY, False, "r")
    for j, i in enumerate([1, 0, 2, 3, 4, 5]):
        c.art(60 + j % 3 * 500, 270 + j // 3 * 317, 450, i)
    take(c, ui_tap=[0.531, 0.495])

    c = Canvas()
    c.top(1)
    c.art(61, 171, 1008)
    c.text(1140, 242, "Dune  07", 51, WHITE, True)
    c.text(1143, 315, "Landscape   /   3:2", 25, GRAY)
    for i, (label, p) in enumerate([("Light", 0.68), ("Contrast", 0.45), ("Warmth", 0.82)]):
        y = 427 + i * 89
        c.text(1142, y, label, 21)
        c.pill(1142, y + 33, 368, 5, "#373743")
        c.pill(1142, y + 33, round(p * 368), 5, IRIS)
        c.pill(1133 + round(p * 368), y + 26, 19, 19, WHITE)
    c.pill(1138, 737, 374, 74, WHITE, 38)
    c.text(1325, 773, "Extract palette", 26, INK, True, "m")
    take(c, ui_tap=[0.897, 0.86])

    c = Canvas()
    c.top(2)
    c.art(84, 264, 735)
    c.text(923, 221, "Five colors.", 56, WHITE, True)
    for i, (label, col) in enumerate(zip(["Sunbeam", "Persimmon", "Wild rose", "Iris", "Midnight"], SWATCHES)):
        y = 328 + i * 89
        c.pill(930, y - 30, 60, 60, col)
        c.text(1021, y, label, 28, WHITE, True)
        c.text(1500, y, col, 23, GRAY, False, "r")
    c.text(929, 804, "Name this palette    →", 25, IRIS, True)
    take(c, ui_tap=[0.755, 0.894])

    c = Canvas()
    c.art(590, 80, 420)
    c.text(800, 457, "Name this palette", 62, WHITE, True, "m")
    c.pill(344, 566, 912, 109, PANEL, 55, "#4B455F")
    c.pill(1151, 580, 80, 80, IRIS, 40)
    c.text(1191, 616, "↑", 43, INK, True, "m")
    c.text(800, 758, "Describe a place, a time, or a feeling.", 25, GRAY, False, "m")
    take(
        c, ui_input={"parts": ["日落", "之后，", "天黑", "之前"], "box": [0.25, 0.64, 0.42, 0.095]}, ui_tap=[0.75, 0.70]
    )

    c = Canvas()
    c.art(744, 178, 780, r=38)
    c.text(96, 287, "S U G G E S T E D   N A M E", 22, IRIS, True)
    c.text(90, 396, "Afterglow", 99, WHITE, True)
    c.palette(100, 529, 71, 22)
    c.pill(99, 675, 222, 74, WHITE, 37)
    c.text(210, 710, "Save", 28, INK, True, "m")
    take(c, ui_tap=[0.173, 0.802])

    c = Canvas(True)
    c.pill(0, 0, 600, 1200, "#15151D", 68, "#535361")
    c.pill(218, 28, 164, 41, "#040407")
    c.mark(46, 120)
    c.art(36, 236, 528)
    c.text(42, 673, "Afterglow", 58, WHITE, True)
    c.text(44, 748, "Saved to My Palettes", 29, GRAY)
    c.palette(43, 843, 90, 16)
    c.pill(201, 1160, 198, 9, WHITE)
    take(
        c,
        True,
        title="随身带走",
        summary="刚存下的配色，手机上就有。",
        ui_tap=[0.82, 0.891],
        ui_panel=dict(id="share", box=[0.073, 0.847, 0.854, 0.089], label="Share palette"),
    )

    c = Canvas(True)
    c.pill(0, 0, 600, 1200, "#15151D", 68, "#535361")
    c.pill(218, 28, 164, 41, "#040407")
    c.art(147, 121, 306)
    c.text(300, 393, "Afterglow", 46, WHITE, True, "m")
    c.palette(129, 465, 58, 13)
    c.pill(201, 1160, 198, 9, WHITE)
    take(
        c,
        True,
        title="分享色卡",
        summary="也可以只复制色值。",
        ui_tap=[0.836, 0.664],
        ui_panel=dict(
            id="share", box=[0.025, 0.495, 0.95, 0.453], label="Share as", rows=["Color card", "Hex values", "Image"]
        ),
    )

    c = Canvas()
    c.pill(94, 77, 1412, 746, "#F7F3EE", 45)
    c.art(144, 137, 936)
    c.text(1135, 244, "Afterglow", 57, INK, True)
    for i, color in enumerate(SWATCHES):
        c.pill(1144, 335 + i * 80, 52, 52, color)
        c.text(1225, 360 + i * 80, color, 28, "#383640", True)
    take(c, True)
    c = Canvas()
    c.art(894, 248, 606)
    c.mark(120, 275)
    c.text(116, 416, "Keep the", 88, WHITE, True)
    c.text(116, 515, "colors.", 88, PINK, True)
    c.palette(120, 633, 45, 16)
    take(c)
    path = folder / "story.json"
    path.write_text(
        json.dumps(dict(goal="拾光 · Aura", duration_sec=33, slides=slides), ensure_ascii=False, indent=2),
        encoding="utf8",
    )
    return path


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--out-dir", type=Path, default=Path("build/prism"))
    for flag in ("export", "check-live", "refresh"):
        p.add_argument("--" + flag, action="store_true")
    opts = vars(p.parse_args())
    result = build(story(opts["out_dir"] / "aura"), **opts)
    print({k: v for k, v in result.items() if k not in ("key", "files")})
    raise SystemExit(int(result["qa"] == "FAIL"))
