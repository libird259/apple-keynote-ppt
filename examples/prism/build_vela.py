"""Vela — a fictional wallpaper studio. All backgrounds are procedural illustrations."""

from __future__ import annotations

import argparse
import json
import sys
from functools import lru_cache
from pathlib import Path

import numpy as np
from PIL import Image, ImageDraw, ImageFont

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
from scripts.prism_pipeline import build

W, H = 1600, 900
WHITE = "#F5F4FC"
SUB = "#A1A1B3"
NAMES = ["晨雾", "潮汐", "余晖", "月光", "星轨"]
COLORS = [
    ["100A28", "3F1584", "9451FE", "FF8BD7", "FFB792", "F64593"],
    ["050E2D", "0E2E81", "3866F2", "42CBFC", "AAFFE6", "04BAAB"],
    ["180523", "422188", "B83AB2", "FF664F", "FFE49C", "FF9D75"],
    ["0D0B25", "24267C", "7554F2", "B192FC", "FFE8F0", "F384EF"],
    ["160826", "4B319B", "4285EB", "74C7E8", "F1BFEE", "D27DFF"],
]


@lru_cache(maxsize=12)
def art(i, amount=0.55, glow=False):
    w, h = 1180, 608
    y, x = np.mgrid[:h, :w].astype("float32")
    x /= w
    y /= h
    p = np.array([list(bytes.fromhex(k)) for k in COLORS[i]], np.float32)
    # One continuous silk form. Presets change its palette, and the slider controls chroma.
    phase = 0.98
    u = x + 0.086 * np.sin(y * 4.2 + x * 3 + phase)
    v = y - 0.28 * np.sin(3.3 * x - 0.45 + 0.46) + 0.16 * np.cos(6 * x + phase + y * 2.1)

    def blend(a, b, t):
        return a + (b - a) * np.clip(t, 0, 1)[:, :, None]

    bg = blend(p[0], p[1], x * 0.65 + y * 0.27)
    bg = blend(bg, p[2], np.exp(-((x - 0.84) ** 2 + (y - 0.15) ** 2) * 5.4) * 0.73)
    for j in range(5):
        wave = 0.65 * np.sin(u * 4.1 + 1.8 + j * 0.39 + phase) * 0.46
        dist = v + wave - 0.04 - j * 0.147
        ribbon = blend(p[3 if j % 2 else 5], p[2], np.clip(dist * 5, 0, 1) ** 0.55)
        ribbon = blend(ribbon, p[0], np.sin(3.3 * u + j * 0.7 + phase) ** 2 * 0.86 + dist * 1.65)
        ribbon = blend(ribbon, p[4], np.exp(-np.abs(dist) * 54) * (0.32 + 0.68 * np.sin(x * 4 + j) ** 2))
        ribbon += np.sin(np.abs(dist) * 540)[:, :, None] * np.exp(-np.abs(dist) * 4)[:, :, None] * 3
        bg = blend(bg, ribbon, dist * 300)
        bg += np.exp(-abs(dist) * 19)[:, :, None] * p[3] * (0.27 if glow else 0.085)
    luminance = (bg[:, :, 0] * 0.21 + bg[:, :, 1] * 0.72 + bg[:, :, 2] * 0.07)[:, :, None]
    bg = luminance + (bg - luminance) * (0.34 + 1.28 * amount)
    bg += np.random.default_rng(8).normal(0, 1.2, (h, w, 1))
    return Image.fromarray(np.clip(bg, 0, 255).astype("uint8"))


@lru_cache
def font(size, bold):
    for name in (("seguisb.ttf" if bold else "segoeui.ttf"), ("DejaVuSans-Bold.ttf" if bold else "DejaVuSans.ttf")):
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            continue
    raise OSError("Install Segoe UI or DejaVu Sans")


def studio(index, amount, glow, kind):
    im = Image.new("RGB", (W, H), "#0C0C11")
    d = ImageDraw.Draw(im)

    def text(x, y, label, size=22, color=WHITE, bold=False, align="l"):
        d.text(
            (x, y),
            label,
            font=font(size, bold)
            if label.isascii()
            else ImageFont.truetype("msyhbd.ttc" if bold else "msyh.ttc", size),
            fill=color,
            anchor=align + "m",
        )

    def frame(x, y, w, h, r, color):
        d.rounded_rectangle((x, y, x + w - 1, y + h - 1), r, color)

    def put(img, x, y, w, h, r):
        mask = Image.new("L", (w, h))
        ImageDraw.Draw(mask).rounded_rectangle((0, 0, w - 1, h - 1), r, 255)
        im.paste(img.resize((w, h), Image.Resampling.LANCZOS), (x, y), mask)

    for j, col in enumerate(["#FFE5DA", "#DD9EFF", "#8055FF"]):
        d.arc((35 + j * 9, 28, 85 + j * 6, 81), 75, 247, col, 6)
    text(104, 51, "Vela", 36, WHITE, True)
    text(345, 52, "工作室", 23, WHITE, True)
    text(443, 51, "/", 22, "#686776")
    text(475, 52, "新建壁纸", 23, SUB)
    text(1367, 51, "已存至本机", 19, SUB, False, "r")
    frame(1406, 27, 143, 51, 27, "#ECEBF3")
    text(1476, 51, "作品库", 22, "#171620", True, "m")
    d.line((35, 102, 1550, 102), "#282730", 2)
    text(42, 158, "预设", 32, WHITE, True)
    text(285, 161, "05", 19, SUB, False, "r")
    for j, name in enumerate(NAMES):
        cy = 243 + 100 * j
        put(art(j), 40, cy - 32, 82, 64, 15)
        text(153, cy - 9, name, 27, WHITE, True)
        text(154, cy + 23, ["Petal", "Marine", "Solar", "Lunar", "Iris"][j], 17, SUB)
        if j == index:
            frame(292, cy - 5, 10, 10, 5, "#C0ACFF")
    d.line((42, 716, 292, 716), "#313039", 2)
    text(44, 770, "输出", 20, SUB)
    text(44, 822, "桌面   ·   4K", 23, WHITE, True)
    put(art(index, amount, glow), 350, 132, 1210, 623, 32)
    text(391, 184, NAMES[index], 36, WHITE, True)
    text(391, 228, "S T U D Y    0" + str(index + 1), 15, "#F0E9FF", True)
    text(353, 820, "饱和度", 25, WHITE, True)
    if kind != "slider":
        text(1018, 820, f"{amount:.0%}", 23, SUB, False, "r")
    d.line((1082, 797, 1082, 846), "#33323D", 2)
    text(1160, 820, "柔光", 25, WHITE, True)
    if kind != "slider":
        frame(488, 815, 423, 10, 5, "#45435C")
        frame(488, 815, int(423 * amount), 10, 5, "#B3A6FF")
        frame(476 + int(423 * amount), 803, 30, 34, 16, "#E1DAFF")
    if kind != "switch":
        frame(1426, 792, 104, 55, 27, "#30CC98" if glow else "#393C53")
        frame(1432 + int(glow) * 49, 798, 43, 43, 22, "#FFFFFF")
    return im


def story(folder):
    folder.mkdir(parents=True, exist_ok=True)
    slides = []

    def add(i, lens, amt=0.55, glow=False, hold=0.7, pace=1.0):
        kind = lens.get("kind")
        name = f"workspace-{i}-{int(amt * 100)}-{int(glow)}-{kind if kind in ('switch', 'slider') else 'base'}.png"
        if not any(s["image"] == name for s in slides):
            studio(i, amt, glow, kind).save(folder / name, compress_level=2)
        if slides:
            slides[-1]["ui_lens"]["jump"] = len(slides) + 1
        slides.append(dict(image=name, ui_lens=lens, min_hold_sec=hold, ui_pace=pace))

    for i in (0, 1, 2):
        add(
            i,
            dict(
                target=NAMES[i],
                scope=[0.08, 0.19, 0.12, 0.59],
                padding=[0.016, 0.012, 0.026, 0.042],
            ),
            hold=0.9 if i == 0 else 0.54,
            pace=1 if i != 1 else 1.28,
        )
    for value in (0.55, 0.25, 0.82):
        add(
            2,
            dict(kind="slider", box=[0.29, 0.883, 0.2925, 0.055], value=value, readout=[0.589, 0.884, 0.047, 0.055]),
            value,
            hold=0.33,
            pace=1.08 if value == 0.25 else 0.95,
        )
    for on in (False, True):
        add(
            2,
            dict(kind="switch", box=[0.891, 0.88, 0.065, 0.061], value=int(on)),
            0.82,
            on,
            hold=0.36 if not on else 0.88,
        )
    button = dict(kind="button", box=[0.797, 0.655, 0.153, 0.096], label="导出")
    add(2, button, 0.82, True, hold=0.48)
    add(
        2,
        dict(
            kind="menu",
            box=[0.693, 0.329, 0.257, 0.456],
            label="导出为",
            rows=["桌面壁纸", "图像文件", "配色卡"],
        ),
        0.82,
        True,
        hold=1.1,
    )
    add(2, dict(kind="button", box=[0.707, 0.45, 0.227, 0.1], label="桌面壁纸"), 0.82, True, hold=0.22, pace=1.24)
    add(2, dict(kind="toast", box=[0.464, 0.689, 0.267, 0.096], label="已保存到作品库"), 0.82, True, hold=1.2)
    slides[-1]["ui_lens"]["jump"] = 1
    path = folder / "story.json"
    path.write_text(
        json.dumps(dict(goal="Vela · Wallpaper Studio", duration_sec=21, slides=slides), indent=2), encoding="utf8"
    )
    return path


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--out-dir", type=Path, default=Path("build/vela"))
    for flag in ("export", "check-live", "refresh", "fluid"):
        p.add_argument("--" + flag, action="store_true")
    p.add_argument("--depth", action="store_true", help="Also render the STRATA camera and its live deck")
    p.add_argument("--depth-mode", default="native_3d", choices=("auto", "native_3d", "native_glb", "video_bridge"))
    p.add_argument("--choreography", default="spatial_explode", choices=("pure_rotation", "spatial_explode", "keynote_showcase"))
    opts = vars(p.parse_args())
    depth = opts.pop("depth")
    depth_mode = opts.pop("depth_mode")
    choreography = opts.pop("choreography")
    result = build(story(opts["out_dir"] / "sources"), **opts)
    if depth:
        from scripts.prism_depth import build as build_depth

        manifest = opts["out_dir"] / "sources" / "depth.json"
        manifest.write_text(
            json.dumps(
                dict(
                    image="workspace-2-82-1-base.png",
                    duration_sec=8,
                    layers=[
                        dict(box=[0.216, 0.143, 0.762, 0.7], role="main_canvas", height=158, offset=[35, -7]),
                        dict(box=[0.0175, 0.138, 0.1825, 0.645], role="navigation_sidebar", height=264, offset=[-9, -7]),
                        dict(box=[0.204, 0.864, 0.77, 0.1], role="floating_controls", height=315, offset=[-14, 90]),
                    ],
                ),
                indent=2,
            ),
            encoding="utf8",
        )
        build_depth(manifest, opts["out_dir"] / "strata", live_mode=depth_mode, choreography=choreography)
    print({k: v for k, v in result.items() if k not in ("key", "files")})
    raise SystemExit(int(result["qa"] == "FAIL"))
