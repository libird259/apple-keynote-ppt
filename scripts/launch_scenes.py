"""Editable launch scenes for the spatial relay gallery. Units are inches."""

from functools import lru_cache
from math import cos, exp, pi, sin

from PIL import Image
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

from .picture_moves import picture_cover
from .product_stage import GRAPHITE

ICE = "87D9FF"
SILVER = "CEDBEA"
COPPER = "FFB17C"
PARTS = ("dial", "rotor", "copper", "board")
LABELS = ("Touch dial", "Impeller", "Heat sink", "Controller")


@lru_cache(maxsize=12)
def _bounds(path):
    with Image.open(path) as im:
        return im.size, im.getchannel("A").getbbox()


class Stage:
    def __init__(self, engine, slide, index, actor, targets):
        self.engine, self.deck = engine, engine.deck
        self.page, self.index, self.actor = slide, index, actor
        self.targets = targets or []
        self.builds = []
        self.ink = self.deck.theme.color("fg")

    def key(self, i):
        return "!!" + self.targets[i].lstrip("!") if i < len(self.targets) else f"{self.actor}::part{i}"

    def record(self, key, box, role="hero"):
        name = key if key.startswith("!!") else self.actor + "::" + key
        self.engine._rec(self.index, name, *box, role=role, z=len(self.page.shapes), group=self.actor)
        return name

    def type(self, x, y, w, text, size, color=None, *, key=None, center=False, bold=True):
        box = (x, y, w, size * 0.021)
        name = self.record(key, box, "ui_widget") if key else None
        textbox = self.deck.text(
            self.page,
            *box,
            text,
            size=size,
            bold=bold,
            align="c" if center else "l",
            name=name,
            color=color if isinstance(color, str) else self.ink,
            grad=color if isinstance(color, tuple) else None,
        )

        if not key:
            self.builds.append(textbox)
        return textbox

    def glow(self, x, y, warm=False):
        self.deck.glow(self.page, x, y, 5.1, "BF5320" if warm else "237FDC", alpha=24, slot=1)

    def part(self, key, part, cx, cy, width):
        # Crop exactly to the alpha bounds. The physical plate remains a
        # normal PowerPoint picture, including its original uncropped pixels.
        path = GRAPHITE / f"plate_{part}.png"
        (w, h), (left, t, r, b) = _bounds(path)
        height = width * (b - t) / (r - left)
        box = (cx - width / 2, cy - height / 2, width, height)
        pic = self.page.shapes.add_picture(str(path), *(Inches(v) for v in box))
        pic.crop_left, pic.crop_top = left / w, t / h
        pic.crop_right, pic.crop_bottom = 1 - r / w, 1 - b / h
        pic.name = self.record(key, box)

    def panel(self, key, box, fill, radius=0.04, line=None, oval=False):
        return self.deck.rect(
            self.page,
            *box,
            fill=fill,
            line=line,
            radius=radius,
            shape=MSO_SHAPE.OVAL if oval else MSO_SHAPE.ROUNDED_RECTANGLE,
            _fill_unset=fill is None,
            name=self.record(key, box, "ui_widget"),
        )

    def circle(self, key, x, y, diameter, fill, edge=None):
        self.panel(key, (x - diameter / 2, y - diameter / 2, diameter, diameter), fill, line=edge, oval=True)

    def feature(self, n, end):
        if n == 1:
            x = 3.85 if end else 6.67
            self.glow(x, 4.1)
            for i, part in enumerate(PARTS[1:]):
                self.part(self.key(i), part, 8.5 if end else x, 2.0 + i * 1.82 if end else 4, 2.45 if end else 0.85)
                if end:
                    self.type(10.1, 1.76 + i * 1.82, 3, LABELS[i + 1], 20)
            self.part(self.actor, "whole", x, 4, 5.62 if end else 6.55)
        elif n in (2, 3):
            tight = end == (n == 2)
            focus = 2 if n == 2 else 1
            self.glow(6.67, 4.05, n == 2)
            for i in range(3):
                delta = i + 1 - focus
                x = 6.67 + delta * 12.2 if tight else 2.42 + i * 4.24
                width = (9.25 if n == 2 else 10.25) if tight else 3.81
                self.part(self.actor if not delta else self.key(i), PARTS[i + 1], x, 3.85, width)
                if not tight or not delta:
                    self.type(
                        x - 2, 6.42 if tight else 5.35, 4, LABELS[i + 1], 18, COPPER if i == 1 else SILVER, center=True
                    )
        elif n == 4:
            x = 4.25 if end else 9.45
            self.glow(x, 4)
            self.part(self.actor, "dial", x, 4, 7.9 if end else 5.8)
            left = 8.8 if end else 1.0
            self.type(left, 3.04, 4.5, "Touch dial" if end else "One touch", 37)
            self.type(left, 4.07, 4.2, "Adjust airflow" if end else "Wake the display", 19, ICE)
        else:
            large = end == (n == 5)
            self.glow(6.67, 3.85)
            self.part("screen", "whole", 6.67, 10.2 if large else 4.11, 4.9 if large else 6.54)
            cover = (5.45, 8.41, 2.44, 1.03) if large else (5.04, 1.72, 3.26, 1.37)
            self.panel("display", cover, "060C13", oval=True)
            self.type(
                0,
                2.05 if large else 2.0,
                13.33,
                "21.4",
                148 if large else 28,
                ("F5FBFF", ICE),
                key=self.actor,
                center=True,
            )
            if large:
                self.type(0, 5.04, 13.33, "dBA    /    Ambient sound", 21, SILVER, center=True)

    def assembly(self, n, end):
        spread = end == (n == 7)
        center = 6.67 if n != 32 or not spread else 9.3
        self.glow(center, 4)
        for i, part in enumerate(PARTS):
            if not spread:
                x, y, width = center, 4, 0.65
            elif n == 8:
                x, y, width = (2.35 + 2.87 * i), (2.28 if i % 2 == 0 else 5.52), 2.94
            elif n == 7:
                x, y, width = (2.25 if i % 2 == 0 else 11.08), (2.49 if i < 2 else 5.39), 3.44
            else:
                x, y, width = 2.15, 1.77 + i * 1.49, 2.5
                self.type(3.9, y - 0.2, 2.7, LABELS[i], 17, COPPER if i == 2 else SILVER)
            self.part(self.key(i), part, x, y, width)
        self.part(self.actor, "whole", center, 4, (4.35 if n == 7 else (1.48 if n == 8 else 5.55)) if spread else 6.64)

    def mosaic(self, n, end):
        files = [
            GRAPHITE / "lead.png",
            GRAPHITE / "land.png",
            GRAPHITE / "plate_copper.png",
            GRAPHITE / "plate_dial.png",
        ]
        for i, path in enumerate(files):
            if n == 12:
                boxes = [
                    (0.62, 1.18, 7.37, 3.5),
                    (8.13, 1.18, 4.58, 5.78),
                    (0.62, 4.82, 3.62, 2.14),
                    (4.38, 4.82, 3.61, 2.14),
                ]
                box = boxes[i] if end else (0.62 + i % 2 * 6.11, 1.18 + i // 2 * 2.96, 5.98, 2.82)
            elif end == (n == 10):
                box = (0.55 + 3.09 * i, 1.27 + 0.22 * (i if n == 10 else 3 - i), 2.96, 4.96)
            else:
                box = (3.03 + i * 0.54, 1.22 + i * 0.23, 5.64, 4.83)
            key = self.actor if i == 3 else self.key(i)
            if i >= 2:
                self.panel(f"back{i}", box, ("132030", "080C12"), 0.24)
            picture_cover(
                self.page,
                path,
                self.record(key, box),
                box,
                geometry="roundRect",
                focus=[(0.5, 0.5), (0.68, 0.45), (0.5, 0.51), (0.5, 0.28)][i],
                zoom=[1.05, 1.0, 1.43, 1.4][i],
            )

    def waveform(self, x, y, w, h):
        for i in range(51):
            t = (i - 25) / 25
            amplitude = exp(-4 * t * t) * (0.54 + 0.46 * cos(18 * t) ** 2) * (0.56 + 0.44 * sin(49 * t) ** 2)
            v = h * (0.04 + amplitude)
            self.panel(
                f"wave{i}",
                (x + w * i / 51, y - v / 2, w * 0.0105, v),
                ("DDF8FF", "56CEFF") if abs(t) < 0.36 else ("4FAFF3", "355387"),
                0.06,
            )

    def ui(self, n, end):
        if n == 26:
            self.glow(6.67, 4)
            for i in range(4):
                self.circle(
                    f"wave{i}",
                    6.67,
                    4,
                    (5.94 - i * 0.72 if end else 1.6 - i * 0.09),
                    None,
                    ("20354E", "325172", "457A9E", "74CEF5")[i],
                )
            if end:
                self.part(self.actor, "whole", 6.67, 4, 3.55)
            else:
                self.part(self.actor, "whole", 6.67, 4, 1.42)
            return

        if n in (21, 22):
            full = end == (n == 21)
            w = 13.333333 if full else 9.48
            x, y, h = (13.333333 - w) / 2, 0 if full else 1.35, w * 9 / 16
            self.panel("frame", (x - 0.14, y - 0.14, w + 0.28, h + 0.28), ("747F8D", "202739"), 0.22, "AEC1D4")
            self.panel("screen", (x, y, w, h), ("13243B", "050C16"), 0.015 if full else 0.11)
            self.type(x, y + 0.14 * h, w, "AMBIENT SOUND     /     DEMO", w * 1.13, ICE, center=True, key="label")
            self.type(x, y + 0.238 * h, w, "21.4 dBA", w * 5.35, ("FFFFFF", "A1DAFF"), center=True, key="level")
            self.waveform(x + 0.091 * w, y + 0.71 * h, w * 0.827, h * 0.4)
            return

        if n == 23:
            x = 9.55 if end else 3.65
            self.glow(x, 4)
            self.part("receiver", "whole", 9.55, 4, 5.38)
            self.panel("phone", (2.16, 1.16, 2.98, 5.78), ("1B2F49", "070B12"), 0.37, "A7BDD6")
            self.panel("lens", (3.25, 1.31, 0.8, 0.17), "030811", 0.08)
            self.type(2.22, 2.05, 2.86, "AeroCore S1", 19, "E6F2FF", center=True)
            self.type(2.22, 5.69, 2.86, "Connected" if end else "Pair device", 14, ICE, center=True)
            for i in range(7):
                self.circle(f"link{i}", 5.47 + i * 0.17, 4, 0.055, ICE if end else "3B5369")
            y = 2.59 if end else 4
            self.panel(
                "rim",
                (
                    x - 1.31 if end else x - 0.815,
                    y - 0.59 if end else y - 0.815,
                    2.62 if end else 1.63,
                    1.18 if end else 1.63,
                ),
                ("174F78", "081126"),
                oval=True,
                line=ICE,
            )
            self.type(x - 0.8, y - 0.27, 1.6, "68%", 23, "FFFFFF", center=True, key=self.actor)
            return

        out = end == (n == 24)
        self.glow(8.68 if out else 6.67, 4)
        x, y, w = (8.83, 3.85, 7.36) if out else (6.67, 4.13, 3.31)
        left = 1.0 if out else 4.54
        self.panel("glass", (left, 1.38, 4.26, 5.41), ("1B304D", "080E19"), 0.38, "52667E")
        self.type(left, 1.95, 4.26, "Quiet mode", 24, "FFFFFF", center=True, key="label")
        self.type(left, 5.51, 4.26, "21.4 dBA", 24, ICE, center=True, key="value")
        self.waveform(x - w / 2, y, w, 3.92 if out else 2.1)
        if out:
            self.part("device", "whole", 3.12, 3.99, 2.54)

    def metric(self, n, end):
        expanded = end == (n == 27)
        self.glow(3.58 if expanded else 6.67, 3.78, n == 28)
        warm = n == 28
        highlight = COPPER if warm else ICE
        # The last sample is the displayed value. Bars grow from one baseline.
        values = [28.8, 27.2, 25.9, 24.5, 23.1, 22.0, 21.4] if not warm else [42, 45, 49, 52, 58, 62, 68]
        for i, value in enumerate(values):
            h = (value / (80 if warm else 34)) * 4.92 if expanded else 0.055
            x = 6.05 + i * 0.92 if expanded else 5.06 + i * 0.47
            self.panel(
                f"sample{i}",
                (x, (6.12 if expanded else 5.44) - h, 0.62 if expanded else 0.39, h),
                ("FFF5EE", highlight) if i == 6 else (("BB775C", "3E231D") if warm else ("4D8CCB", "122344")),
                0.08,
            )
        x, w = (0.42, 5.36) if expanded else (0, 13.33)
        self.type(
            x,
            2.55 if expanded else 1.9,
            w,
            "68%" if warm else "21.4",
            73 if expanded else 132,
            ("FFFFFF", highlight),
            key=self.actor,
            center=True,
        )
        self.type(
            x,
            4.16 if expanded else 4.47,
            w,
            "Fan speed" if warm else "Ambient sound   /   dBA",
            18,
            SILVER,
            key="unit",
            center=True,
        )
        self.type(0, 6.65, 13.33, "SAMPLE DATA     /     7 READINGS", 12, highlight, center=True)

    def structure(self, n, end):
        self.glow(6.67 if end else 9.2, 4, n == 31)
        if n == 29:
            self.part(self.actor, "whole", 6.67 if end else 9.35, 4, 3.38 if end else 5.56)
        if n == 31:
            self.panel("track", (1.45, 5.83 if end else 4.02, 10.46, 0.024), "965633")
        for i, part in enumerate(PARTS):
            if n == 29:
                x, y, w = (
                    (6.67 + 4.46 * cos(i * pi / 2), 4.01 + 2.49 * sin(i * pi / 2), 2.86)
                    if end
                    else (2.57, 1.77 + i * 1.5, 2.29)
                )
                if not end:
                    self.type(4.34, y - 0.2, 2.9, LABELS[i], 17, SILVER)
            elif n == 30:
                x, y, w = (6.67, 1.77 + i * 1.48, 2.77) if end else (3.47 + 6.32 * (i % 2), 2.53 + 3 * (i // 2), 4.36)
                if end:
                    left = 9.47 if i % 2 else 1.54
                    self.type(left, y - 0.17, 2.32, LABELS[i], 16, ICE, center=True)
                    self.deck.line(
                        self.page, 4.05 if not i % 2 else 8.62, y, 4.72 if not i % 2 else 9.29, y, color="5C7A98", w=0.8
                    )
            else:
                px = 1.83 + 3.23 * i
                self.circle(f"point{i}", px, 5.84 if end else 4.03, 0.18 if i == 2 else 0.1, COPPER)
                x, y, w = (6.67, 2.96, 6.44) if end and i == 2 else (px, 5.14 if end else 2.81, 1.5 if end else 2.86)
                self.type(
                    px - 1.5,
                    6.14 if end else 4.44,
                    3,
                    LABELS[i],
                    16,
                    COPPER if i == 2 else SILVER,
                    key=f"caption{i}",
                    center=True,
                )
            self.part(self.key(i), part, x, y, w)

    def draw(self, number, end):
        if number <= 6:
            self.feature(number, end)
        elif number in (7, 8, 32):
            self.assembly(number, end)
        elif number in (10, 11, 12):
            self.mosaic(number, end)
        elif 21 <= number <= 26:
            self.ui(number, end)
        elif number in (27, 28):
            self.metric(number, end)
        else:
            self.structure(number, end)
