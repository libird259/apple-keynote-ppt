"""STRATA. Project independent UI planes through a 3D camera for PowerPoint and film."""

from __future__ import annotations

import argparse
import json
import math
from io import BytesIO
from pathlib import Path

import numpy as np
from PIL import Image, ImageChops, ImageDraw, ImageFilter
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.util import Inches

from .deck_builder import DeckBuilder
from .exceptions import InvalidParameterError
from .prism import _box
from .product_stage import insert_studio_clip


def ease(t):
    t = max(0.0, min(1.0, t))
    return t * t * t * (10 + t * (-15 + 6 * t))


def pose(t):
    """Continuous camera orbit. Lift and camera movement overlap but settle independently."""
    lift = ease((t - 0.04) / 0.28) * (1 - ease((t - 0.70) / 0.26))
    yaw = -36 * ease((t - 0.015) / 0.34) + 66 * ease((t - 0.31) / 0.46) - 30 * ease((t - 0.76) / 0.23)
    pitch = 16 * ease((t - 0.05) / 0.30) - 7 * ease((t - 0.34) / 0.4) - 9 * ease((t - 0.76) / 0.215)
    zoom = (
        1
        - 0.32 * ease(t / 0.29)
        + 0.062 * ease((t - 0.34) / 0.22)
        - 0.062 * ease((t - 0.56) / 0.21)
        + 0.32 * ease((t - 0.76) / 0.24)
    )
    return lift, math.radians(yaw), math.radians(pitch), zoom


def project(box, z, cam, shift=(0, 0)):
    """Pinhole camera in design units. Positive z points toward the viewer."""
    lift, yaw, pitch, zoom = cam
    left, t, w, h = box
    pts = np.array([[left, t], [left + w, t], [left + w, t + h], [left, t + h]], float)
    x, y = pts.T
    x = x - 800 + shift[0]
    y = y - 450 + shift[1]
    cy, sy = math.cos(yaw), math.sin(yaw)
    cp, sp = math.cos(pitch), math.sin(pitch)
    u = cy * x + sy * z
    v = cp * y - sp * (-sy * x + cy * z)
    depth = sp * y + cp * (-sy * x + cy * z)
    k = zoom * 2350 / (2350 - depth)
    return np.column_stack(
        (800 + u * k + 70 * math.sin(yaw) * lift, 450 + v * k + (15 + 45 * abs(math.sin(yaw))) * lift)
    )


def inverse_map(quad, w, h):
    rows = []
    values = []
    for (x, y), (a, b) in zip(quad, [(0, 0), (w, 0), (w, h), (0, h)]):
        rows.extend([[x, y, 1, 0, 0, 0, -a * x, -a * y], [0, 0, 0, x, y, 1, -b * x, -b * y]])
        values.extend([a, b])
    return tuple(np.linalg.solve(rows, values))


def studio(size):
    w, h = size
    y, x = np.ogrid[-0.5 : 0.5 : complex(h), -0.5 : 0.5 : complex(w)]
    bg = np.zeros((h, w, 3), np.float32) + [6, 6, 13]
    for a, b, s, color in [
        (-0.35, -0.36, 10, [59, 38, 106]),
        (0.32, 0.31, 12, [35, 25, 73]),
        (0.05, -0.52, 20, [39, 23, 45]),
    ]:
        bg += np.exp(-s * ((x - a) ** 2 + ((y - b) * 0.72) ** 2))[:, :, None] * color
    bg += np.random.default_rng(123).normal(0, 0.75, (h, w, 1))
    return Image.fromarray(bg.clip(0, 255).astype("uint8"))


class Stage:
    def __init__(self, image, layers, width=1920):
        if abs(image.width / image.height - 16 / 9) > 0.003 or width < 320 or width % 32:
            raise InvalidParameterError("Use a 16:9 image and a width divisible by 32")
        if not 1 <= len(layers) <= 8:
            raise InvalidParameterError("Provide one to eight foreground regions")
        self.size = (width, width * 9 // 16)
        self.scale = width / 1600
        self.original = image.convert("RGB").resize(self.size, Image.Resampling.LANCZOS)
        self.background = studio(self.size)
        plate = self.original.copy()
        self.layers = []
        cuts = []
        for n, layer in enumerate(layers):
            x, y, w, h = _box(layer["box"])
            a, b, c, d = (
                round(width * x),
                round(self.size[1] * y),
                round(width * (x + w)),
                round(self.size[1] * (y + h)),
            )
            if min(c - a, d - b) < 8 or any(
                a < r and c > left and b < bottom and d > top for left, top, r, bottom in cuts
            ):
                raise InvalidParameterError("Source regions must be disjoint and at least 8 pixels across")
            cuts.append((a, b, c, d))
            tile = plate.crop(cuts[-1])
            plate.paste(layer.get("backfill", "#101019"), cuts[-1])
            z = layer.get("height", 140 + n * 42)
            dx, dy = layer.get("offset", [0, 0])
            if not 0 < z <= 420 or not max(abs(dx), abs(dy)) <= 300:
                raise InvalidParameterError("Layer height or offset outside the stage")
            self.layers.append(
                (z, n + 1, tile, (a / self.scale, b / self.scale, (c - a) / self.scale, (d - b) / self.scale), dx, dy)
            )
        self.layers.append((0, 0, plate, (0, 0, 1600, 900), 0, 0))
        self.layers.sort(key=lambda p: p[:2])

    def planes(self, t):
        cam = pose(t)
        lift = cam[0]
        for height, idx, texture, box, dx, dy in self.layers:
            delay = 0.011 * idx
            phase = ease((t - 0.052 - delay) / 0.265) * (1 - ease((t - 0.68 + delay) / 0.25))
            z = height * phase
            shift = (dx * phase, dy * phase)
            quad = project(box, z, cam, shift) * self.scale
            bottom = project(box, z - (17 if idx else 23) * lift, cam, shift) * self.scale
            minx, miny = np.floor(np.minimum(quad, bottom).min(axis=0) - 1).astype(int)
            maxx, maxy = np.ceil(np.maximum(quad, bottom).max(axis=0) + 1).astype(int)
            origin = (int(minx), int(miny))
            dims = (int(maxx - minx), int(maxy - miny))
            front, back = quad - origin, bottom - origin
            face = texture.transform(
                dims, Image.Transform.PERSPECTIVE, inverse_map(front, *texture.size), resample=Image.Resampling.BILINEAR
            )
            radius = round(min(28 * self.scale, min(texture.size) / 6) * lift)
            if radius:
                mask = Image.new("L", texture.size)
                ImageDraw.Draw(mask).rounded_rectangle((0, 0, texture.width - 1, texture.height - 1), radius, 255)
                alpha = mask.transform(
                    dims,
                    Image.Transform.PERSPECTIVE,
                    inverse_map(front, *texture.size),
                    resample=Image.Resampling.BILINEAR,
                )
            else:
                alpha = Image.new("L", dims)
                ImageDraw.Draw(alpha).polygon(list(map(tuple, front)), 255)
                if lift < 0.01:
                    mask = Image.new("L", texture.size, 255)
                    alpha = mask.transform(dims, Image.Transform.PERSPECTIVE, inverse_map(front, *texture.size))
            slab = Image.new("RGBA", dims)
            if lift > 0.012:
                # Shade the visible bevel with a soft key and a grazing edge light.
                bx, by = np.mean(back - front, axis=0)
                dark = Image.new("RGBA", dims, (38, 33, 56, 255))
                slab.paste(dark, (round(bx), round(by)), alpha)
                if abs(bx) + abs(by) > 2:
                    edge = Image.new("RGBA", dims, (93, 84, 130, 255))
                    slab.paste(edge, (round(bx * 0.48), round(by * 0.48)), alpha)
                inner = ImageChops.darker(ImageChops.offset(alpha, 1, 1), ImageChops.offset(alpha, -1, -1))
                rim = Image.blend(alpha, ImageChops.darker(inner, alpha), lift * 0.82)
                slab.paste((138, 131, 169, 255), (0, 0, *dims), alpha)
                slab.paste(face, (0, 0), rim)
                # Traveling highlight follows the camera across the raised face.
                path = (t * 1.7 - 0.22 - 0.04 * idx) * dims[0]
                band = max(12, round(dims[0] * 0.16))
                start, end = max(0, int(path - band)), min(dims[0], int(path + band))
                if end > start:
                    k = np.arange(start, end)
                    power = (0.5 + 0.5 * np.cos((k - path) * np.pi / band)) * lift
                    line = Image.fromarray(np.uint8(26 * power)[None, :]).resize((end - start, dims[1]))

                    line = ImageChops.multiply(line, alpha.crop((start, 0, end, dims[1])))
                    slab.paste((242, 240, 255, 255), (start, 0, end, dims[1]), line)
            else:
                slab.paste(face, (0, 0), alpha)
            yield (
                idx,
                origin,
                slab,
                round((14 + z * 0.09) * self.scale * lift),
                round((15 + z * 0.16) * self.scale * lift),
            )

    def composite(self, t):
        if t in (0, 1):
            return self.original.copy()
        canvas = self.background.copy()
        for _, (x, y), layer, blur, drop in self.planes(t):
            if blur > 0:
                mask = layer.getchannel("A")
                small = mask.resize((max(1, layer.width // 4), max(1, layer.height // 4)), Image.Resampling.BILINEAR)
                shadow = Image.new("L", (small.width + 2 * blur, small.height + 2 * blur))
                shadow.paste(small, (blur, blur))
                shadow = shadow.filter(ImageFilter.GaussianBlur(blur / 4)).point(lambda p: p * 0.67)
                shadow = shadow.resize((layer.width + 8 * blur, layer.height + 8 * blur), Image.Resampling.BILINEAR)
                a, b = x - 4 * blur + drop // 4, y - 4 * blur + drop
                canvas.paste((1, 1, 9), (a, b, a + shadow.width, b + shadow.height), shadow)
            canvas.paste(layer, (x, y), layer.getchannel("A"))
        return canvas

    def live(self, path):
        deck = DeckBuilder("STRATA")

        def add(slide, bitmap, origin, key):
            buf = BytesIO()
            bitmap.save(buf, "PNG", compress_level=2)
            coords = [Inches(v / (self.scale * 120)) for v in (*origin, *bitmap.size)]
            pic = slide.shapes.add_picture(buf, *coords)
            pic.name = key
            if 0 < t < 1 and key.startswith("!!strata"):
                pic._element.spPr.append(
                    parse_xml(
                        f'<a:effectLst {nsdecls("a")}><a:outerShdw blurRad="224000" dist="152400" dir="4950000" algn="ctr" rotWithShape="0">'
                        '<a:srgbClr val="030219"><a:alpha val="53000"/></a:srgbClr></a:outerShdw></a:effectLst>'
                    )
                )

        for i, t in enumerate((0, 0.32, 0.52, 0.76, 1)):
            slide = deck.new_slide()
            add(slide, self.background, (0, 0), "!!studio::screen")
            for idx, origin, bitmap, _, _ in self.planes(t):
                # Transparent padding is constant in shape coordinates only at rest.
                a, b, c, d = bitmap.getbbox()
                add(slide, bitmap.crop((a, b, c, d)), (origin[0] + a, origin[1] + b), f"!!strata_{idx}::screen")
            if i:
                deck.set_transition(slide, kind="morph", dur=[0, 1060, 890, 1150, 865][i])
        deck.save(path)


def build(manifest, out_dir, *, preview=False):
    manifest = Path(manifest)
    settings = json.loads(manifest.read_text(encoding="utf8"))
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    with Image.open(manifest.parent / settings["image"]) as img:
        stage = Stage(img, settings["layers"], width=960 if preview else 1920)
    duration = settings.get("duration_sec", 8)
    if not 4 <= duration <= 30:
        raise InvalidParameterError("Choose a duration between 4 and 30 seconds")
    for i, t in enumerate((0.32, 0.53, 0.76)):
        stage.composite(t).save(out / f"pose-{i + 1}.png")
    if preview:
        return
    import av

    movie = out / "strata.mp4"
    poster = out / "cover.png"
    stage.original.save(poster)
    stage.live(out / "strata-live.pptx")
    count = round(duration * 60)
    with av.open(str(movie), "w") as container:
        stream = container.add_stream("libx264", rate=60)
        stream.width, stream.height = stage.size
        stream.pix_fmt = "yuv420p"
        stream.options = {"crf": "15", "preset": "veryfast", "threads": "6"}
        for i in range(count):
            frame = av.VideoFrame.from_image(stage.composite(i / (count - 1)))
            frame.pts = i
            container.mux(stream.encode(frame))
        container.mux(stream.encode())
    with av.open(str(movie)) as reader:
        decoded = 0
        for frame in reader.decode(video=0):
            if abs(frame.time - decoded / 60) > 0.0084:
                raise RuntimeError("Invalid camera timestamp")
            decoded += 1
        if decoded != count:
            raise RuntimeError("Missing camera frames")
    deck = DeckBuilder("STRATA")
    insert_studio_clip(deck, movie, poster, milliseconds=round(count * 1000 / 60))
    deck.save(out / "strata.pptx")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("manifest")
    parser.add_argument("--out-dir", default="build/strata")
    parser.add_argument("--preview", action="store_true")
    build(**vars(parser.parse_args()))
