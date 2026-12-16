"""Official Demo 2: LumenFlow Studio (Modern Software Launch with Liquid Glass & Device Zoom)."""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from PIL import Image, ImageDraw, ImageFont

from scripts import CopyMode, DeckBuilder, MotionLevel
from scripts.material_engine import render_mesh_gradient_png
from scripts.powerpoint_com import is_powerpoint_available, run_com_pipeline


def _font(size: int):
    for fp in ("C:/Windows/Fonts/segoeui.ttf", "C:/Windows/Fonts/msyh.ttc", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
        if Path(fp).is_file():
            try:
                return ImageFont.truetype(fp, size)
            except Exception:
                pass
    return ImageFont.load_default()


def _make_desktop_ui(path: Path, title: str = "Timeline Canvas") -> Path:
    im = Image.new("RGB", (1280, 720), (14, 20, 34))
    d = ImageDraw.Draw(im)
    f_md = _font(22)
    f_sm = _font(15)
    # Top bar
    d.rectangle([0, 0, 1280, 56], fill=(22, 32, 54))
    d.ellipse([20, 20, 34, 34], fill=(255, 95, 86))
    d.ellipse([44, 20, 58, 34], fill=(255, 189, 46))
    d.ellipse([68, 20, 82, 34], fill=(39, 201, 63))
    d.text((110, 18), f"LumenFlow Studio — {title}", fill=(240, 246, 255), font=f_sm)
    # Left sidebar
    d.rounded_rectangle([24, 78, 260, 692], radius=18, fill=(20, 30, 50), outline=(64, 110, 175), width=2)
    for i, lbl in enumerate(("Scene Graph", "Liquid Layers", "Color Grade", "Audio Bus", "Export 60fps")):
        col = (100, 210, 255) if i == 1 else (165, 185, 215)
        d.rounded_rectangle([40, 108 + i * 54, 244, 148 + i * 54], radius=10, fill=(32, 48, 82) if i == 1 else (24, 36, 60))
        d.text((54, 118 + i * 54), lbl, fill=col, font=f_sm)
    # Main canvas viewport
    d.rounded_rectangle([282, 78, 1020, 480], radius=18, fill=(10, 16, 28), outline=(92, 165, 255), width=2)
    d.ellipse([470, 145, 830, 415], fill=(38, 120, 245))
    d.rounded_rectangle([545, 210, 895, 375], radius=24, fill=(120, 215, 255), outline=(255, 255, 255), width=3)
    d.text((312, 100), "Live Optical Compositor", fill=(240, 248, 255), font=f_md)
    # Timeline tracks
    d.rounded_rectangle([282, 502, 1256, 692], radius=18, fill=(18, 27, 46), outline=(56, 86, 132), width=2)
    d.rounded_rectangle([310, 540, 740, 584], radius=10, fill=(41, 151, 255))
    d.rounded_rectangle([758, 540, 1210, 584], radius=10, fill=(129, 104, 255))
    d.rounded_rectangle([390, 606, 1090, 650], radius=10, fill=(48, 209, 88))
    # Right inspector
    d.rounded_rectangle([1040, 78, 1256, 480], radius=18, fill=(20, 30, 50), outline=(64, 110, 175), width=2)
    d.text((1062, 100), "Refraction", fill=(240, 248, 255), font=f_sm)
    d.rounded_rectangle([1062, 145, 1234, 165], radius=8, fill=(41, 151, 255))
    d.text((1062, 200), "Dispersion", fill=(240, 248, 255), font=f_sm)
    d.rounded_rectangle([1062, 245, 1190, 265], radius=8, fill=(166, 140, 255))
    im.save(path)
    return path


def _make_mobile_companion(path: Path) -> Path:
    im = Image.new("RGB", (390, 844), (10, 17, 32))
    d = ImageDraw.Draw(im)
    d.text((28, 54), "LumenFlow Remote", fill=(240, 248, 255), font=_font(22))
    d.rounded_rectangle([28, 120, 362, 420], radius=28, fill=(32, 72, 145), outline=(130, 212, 255), width=3)
    d.text((64, 240), "Sync Active", fill=(255, 255, 255), font=_font(28))
    d.rounded_rectangle([28, 456, 362, 740], radius=24, fill=(20, 34, 62), outline=(68, 112, 178), width=2)
    d.text((48, 492), "Frame Clock: 60.0 Hz", fill=(100, 210, 255), font=_font(18))
    im.save(path)
    return path


def build_demo2(out_dir: Path, *, use_com: bool = False) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    assets_dir = out_dir / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)

    mesh_bg = render_mesh_gradient_png(
        assets_dir / "mesh_bg.png",
        width_px=1280,
        height_px=720,
        base_hex="09101D",
        poles=[(0.20, 0.25, "2997FF", 0.52), (0.76, 0.30, "A864FF", 0.48), (0.50, 0.85, "32D74B", 0.24)],
    )
    desk_ui = _make_desktop_ui(assets_dir / "desktop_ui.png", "Optical Workspace")
    desk_grade = _make_desktop_ui(assets_dir / "desktop_grade.png", "Color & Glass Inspector")
    mobile_ui = _make_mobile_companion(assets_dir / "mobile_ui.png")

    deck = DeckBuilder("LumenFlow Studio · Demo", theme="liquid_glass", copy_mode=CopyMode.PRODUCT_LAUNCH, cache_dir=out_dir / ".cache")
    t = deck.theme
    accent_grad = t.gradient("accent_grad")

    # Slide 1: Ambient Minimal + Liquid Glass Hero Badge
    s1 = deck.new_slide(notes="[⏸ 翻下页停1秒 · 软件发布会开场]")
    deck.glow(s1, 6.666, 3.3, 4.6, "3898FF", alpha=30, slot=1)
    deck.glow(s1, 9.8, 2.2, 3.2, "A68CFF", alpha=22, slot=2)
    deck.liquid_glass(s1, 3.1, 1.85, 7.1, 3.55, name="!!hero_glass", backdrop_image=mesh_bg)
    deck.eyebrow(s1, "SPATIAL CREATIVE WORKSPACE · DEMO", y=2.15, x=3.4, w=6.5, align="c")
    deck.title(s1, "Create in flow.", y=2.62, x=3.4, w=6.5, h=1.35, size=56, align="c", grad=accent_grad)
    deck.text(s1, 3.6, 4.15, 6.1, 0.8, "LumenFlow Studio 2.0 · Optical UI & cross-device timeline.", size=16, color=t.color("fg_secondary"), align="c")
    deck.footer(s1)
    deck.add_builds(s1, level=MotionLevel.HERO_LAUNCH)

    # Slide 2: Liquid Glass Feature Spotlight (persistent !!hero_glass docks left as main glass surface!)
    s2 = deck.new_slide(notes="[⏸ 翻下页停1秒 · 多层液态玻璃材质演示]")
    deck.glow(s2, 3.8, 4.1, 3.8, "64D2FF", alpha=28, slot=1)
    deck.eyebrow(s2, "LIQUID GLASS", y=0.68)
    deck.title(s2, "Depth you can read through.", y=1.04, size=42)
    deck.liquid_glass(s2, 0.90, 2.22, 6.2, 4.35, name="!!hero_glass", backdrop_image=mesh_bg)
    deck.text(s2, 1.35, 2.65, 5.3, 0.55, "Optical Refraction Surface", size=22, bold=True, color=t.color("fg"))
    deck.text(s2, 1.35, 3.30, 5.3, 2.2, "Multi-layer Gaussian frost, rim refraction warp, RGB edge dispersion, and top-left caustic specular highlights layered underneath native editable text.", size=14.5, color=t.color("fg_secondary"), spacing=1.35)
    deck.liquid_glass(s2, 7.45, 2.22, 4.98, 2.05, name="!!glass_stat_1", backdrop_image=mesh_bg)
    deck.text(s2, 7.75, 2.52, 4.3, 0.45, "Editable Typography", size=19, bold=True, color=t.color("fg"))
    deck.text(s2, 7.75, 3.06, 4.3, 0.9, "Every heading, metric, and note remains 100% editable in PowerPoint.", size=13.5, color=t.color("fg_secondary"))
    deck.liquid_glass(s2, 7.45, 4.52, 4.98, 2.05, name="!!glass_stat_2", backdrop_image=mesh_bg)
    deck.text(s2, 7.75, 4.82, 4.3, 0.45, "Native OOXML Fallback", size=19, bold=True, color=t.color("fg"))
    deck.text(s2, 7.75, 5.36, 4.3, 0.9, "Switch native_only=True anytime for lightweight vector cards.", size=13.5, color=t.color("fg_secondary"))
    deck.footer(s2)
    deck.add_morph(s2, dur=1050)
    deck.add_builds(s2, level=MotionLevel.FOCAL_REVEAL)

    # Slide 3: Layered Reveal -> Window Motion Entry (hero glass panel shrinks cleanly to corner pill while desk window enters)
    s3 = deck.new_slide(notes="[⏸ 翻下页停1秒 · 窗口多平面展开]")
    deck.glow(s3, 6.6, 4.2, 4.0, "8E6BFF", alpha=26, slot=1)
    deck.eyebrow(s3, "LAYERED REVEAL", y=0.68)
    deck.title(s3, "Every tool stays in reach.", y=1.04, size=40)
    deck.liquid_glass(s3, 0.90, 5.35, 2.35, 1.35, name="!!hero_glass", backdrop_image=mesh_bg)
    deck.text(s3, 1.08, 5.72, 2.0, 0.6, "Optical Shader", size=13, bold=True, color=t.color("fg"), align="c")
    deck.device_mockup(s3, 3.65, 2.15, 3.85, desk_ui, device_type="desktop", tag="lumen_desk")
    deck.footer(s3)
    deck.add_morph(s3, dur=1050)
    deck.add_builds(s3, level=MotionLevel.SPATIAL_REFLOW)

    # Slide 4: Device Screen Zoom (seamless Morph enlargement of !!lumen_desk)
    s4 = deck.new_slide(notes="[⏸ 翻下页停1秒 · 镜头推进至桌面全屏画面]")
    deck.glow(s4, 6.66, 3.8, 4.4, "3898FF", alpha=22, slot=1)
    deck.eyebrow(s4, "DEVICE SCREEN ZOOM", y=0.52)
    deck.title(s4, "Inspect every frame at full scale.", y=0.86, size=34, h=0.68)
    deck.device_mockup(s4, 1.95, 1.68, 5.05, desk_ui, device_type="desktop", tag="lumen_desk")
    deck.footer(s4)
    deck.add_morph(s4, dur=1150)
    deck.add_builds(s4, level=MotionLevel.FOCAL_REVEAL)

    # Slide 5: Multi-Device Continuity (Desktop + Phone Companion)
    s5 = deck.new_slide(notes="[⏸ 翻下页停1秒 · 桌面端与移动端同步联动]")
    deck.glow(s5, 9.8, 3.8, 3.4, "64D2FF", alpha=26, slot=1)
    deck.eyebrow(s5, "ECOSYSTEM SYNC", y=0.68)
    deck.title(s5, "Hand off from studio to mobile.", y=1.04, size=40)
    deck.device_mockup(s5, 0.98, 2.35, 3.90, desk_grade, device_type="desktop", tag="lumen_desk")
    deck.device_mockup(s5, 9.25, 1.55, 5.05, mobile_ui, device_type="phone", tag="lumen_phone")
    deck.footer(s5)
    deck.add_morph(s5, dur=1100)
    deck.add_builds(s5, level=MotionLevel.FOCAL_REVEAL)

    # Slide 6: Seamless Gallery (carries !!lumen_desk & !!lumen_phone cleanly into preset overview)
    s6 = deck.render_layout(
        "gallery",
        {
            "eyebrow": "WORKFLOW PRESETS",
            "title": "Three modes, one timeline.",
            "items": [
                ("Optical Compositor", str(desk_ui)),
                ("Color & Glass", str(desk_grade)),
                ("Mesh Backdrop", str(mesh_bg)),
            ],
        },
    )
    deck.device_mockup(s6, 9.85, 5.35, 1.40, desk_ui, device_type="desktop", tag="lumen_desk")
    deck.device_mockup(s6, 11.75, 5.15, 1.60, mobile_ui, device_type="phone", tag="lumen_phone")
    deck.add_morph(s6, dur=1000)
    deck.add_builds(s6, level=MotionLevel.STANDARD_SWITCH)

    # Slide 7: Giant Metric (persists !!lumen_desk badge & introduces !!lumen_fps carrier)
    s7 = deck.render_layout(
        "giant_metric",
        {
            "eyebrow": "RENDER PIPELINE (DEMO BENCHMARK)",
            "metric": "60 fps",
            "unit": "Real-time glass compositing target",
            "title": "Fluid playback across every layer.",
            "subtitle": "Illustrative software demonstration figures.",
        },
    )
    deck.device_mockup(s7, 0.90, 5.30, 1.40, desk_ui, device_type="desktop", tag="lumen_desk")
    deck.rect(s7, 10.25, 5.65, 2.15, 0.68, fill=t.gradient("card_hi_grad"), line=t.color("border_highlight"), radius=0.14, name="!!lumen_fps")
    deck.text(s7, 10.35, 5.82, 1.95, 0.34, "60 fps Engine", size=13, bold=True, color=t.color("accent"), align="c")
    deck.add_morph(s7, dur=950)
    deck.add_builds(s7, level=MotionLevel.SUBTLE_ENTRANCE)

    # Slide 8: Closing Statement (docks !!lumen_fps badge above closing title)
    s8 = deck.render_layout(
        "closing_statement",
        {
            "eyebrow": "LUMENFLOW STUDIO",
            "title": "Designed for effortless clarity.",
            "subtitle": "Generated with apple-keynote-ppt v3.0.0 · Liquid Glass Theme",
        },
    )
    deck.rect(s8, 5.45, 1.25, 2.43, 0.65, fill=t.gradient("card_hi_grad"), line=t.color("border_highlight"), radius=0.18, name="!!lumen_fps")
    deck.text(s8, 5.55, 1.40, 2.23, 0.35, "60 fps · Liquid Glass", size=13, bold=True, color=t.color("accent"), align="c")
    deck.add_morph(s8, dur=900)
    deck.add_builds(s8, level=MotionLevel.SUBTLE_ENTRANCE)

    final_pptx = out_dir / "lumenflow_launch.pptx"
    deck.save(final_pptx)

    if use_com and is_powerpoint_available():
        run_com_pipeline(
            final_pptx,
            export_png_dir=out_dir / "slides_png",
            png_width=1600,
            png_height=900,
            export_mp4_path=out_dir / "lumenflow_launch_preview.mp4",
            default_slide_duration=2.4,
            mp4_resolution=720,
            mp4_fps=30,
            use_timings=True,
        )
    return final_pptx


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--out-dir", type=Path, default=Path(__file__).resolve().parent / "output")
    ap.add_argument("--with-com", action="store_true")
    args = ap.parse_args()
    out = build_demo2(args.out_dir, use_com=args.with_com)
    print("Built Demo 2 ->", out)


if __name__ == "__main__":
    main()
