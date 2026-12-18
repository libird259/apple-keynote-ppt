"""Official Demo 1: AetherOne Smart Acoustic & Airflow Hub (Hardware Product Launch)."""
from __future__ import annotations

import argparse
import struct
import sys
import wave
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from PIL import Image, ImageDraw, ImageFont

from scripts import CopyMode, DeckBuilder, MotionLevel
from scripts.blender_renderer import detect_blender, generate_procedural_demo_hub, render_studio_shot
from scripts.powerpoint_com import is_powerpoint_available, run_com_pipeline


def _font(size: int):
    for fp in ("C:/Windows/Fonts/segoeui.ttf", "C:/Windows/Fonts/msyh.ttc", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
        if Path(fp).is_file():
            try:
                return ImageFont.truetype(fp, size)
            except Exception:
                pass
    return ImageFont.load_default()


def _make_mobile_ui(path: Path) -> Path:
    im = Image.new("RGB", (390, 844), (12, 14, 20))
    d = ImageDraw.Draw(im)
    f_lg = _font(32)
    f_md = _font(18)
    f_sm = _font(14)
    d.text((28, 48), "AetherOne", fill=(245, 245, 247), font=f_md)
    d.text((28, 76), "Calm Studio Mode", fill=(142, 142, 147), font=f_sm)
    # Circular telemetry dial
    d.ellipse([65, 140, 325, 400], outline=(41, 151, 255), width=10)
    d.ellipse([85, 160, 305, 380], fill=(22, 26, 38))
    d.text((135, 238), "21.4", fill=(245, 245, 247), font=f_lg)
    d.text((156, 288), "dBA (Demo)", fill=(90, 200, 250), font=f_sm)
    # Control cards
    d.rounded_rectangle([24, 440, 366, 560], radius=22, fill=(28, 31, 42), outline=(60, 68, 92), width=2)
    d.text((44, 464), "Airflow Target", fill=(174, 174, 178), font=f_sm)
    d.text((44, 496), "48% Laminar", fill=(245, 245, 247), font=f_md)
    d.rounded_rectangle([24, 584, 366, 704], radius=22, fill=(28, 31, 42), outline=(60, 68, 92), width=2)
    d.text((44, 608), "Thermal Drift", fill=(174, 174, 178), font=f_sm)
    d.text((44, 640), "-4.8 °C Delta", fill=(48, 209, 88), font=f_md)
    im.save(path)
    return path


def _make_fallback_render(path: Path, label: str) -> Path:
    im = Image.new("RGBA", (960, 720), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.ellipse([200, 110, 760, 610], fill=(34, 36, 44, 255), outline=(180, 155, 120, 255), width=6)
    d.ellipse([260, 165, 700, 555], fill=(20, 22, 28, 255), outline=(41, 151, 255, 220), width=4)
    d.text((385, 345), label, fill=(245, 245, 247, 255), font=_font(24))
    im.save(path)
    return path


def _make_sfx(path: Path) -> Path:
    sr = 22050
    dur = 0.22
    n = int(sr * dur)
    with wave.open(str(path), "wb") as wf:
        wf.setnchannels(1)
        wf.setsampwidth(2)
        wf.setframerate(sr)
        data = b"".join(struct.pack("<h", int(1800 * (1.0 - i / n) ** 2 * ((i % 40) / 40.0 - 0.5))) for i in range(n))
        wf.writeframes(data)
    return path


def build_demo1(out_dir: Path, *, use_blender: bool = True, use_com: bool = False) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    assets_dir = out_dir / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)

    mobile_png = _make_mobile_ui(assets_dir / "mobile_control.png")
    sfx_wav = _make_sfx(assets_dir / "whoosh.wav")
    glb_path = assets_dir / "aetherone_hub.glb"

    hero_png = assets_dir / "hero_float.png"
    macro_png = assets_dir / "macro_detail.png"
    exploded_png = assets_dir / "exploded_view.png"

    if use_blender and detect_blender():
        generate_procedural_demo_hub(glb_path)
        hero_png = Path(render_studio_shot(glb_path, assets_dir / "r_hero", mode="hero_float", width=1120, height=840, samples=24, engine="EEVEE").images[0])
        macro_png = Path(render_studio_shot(glb_path, assets_dir / "r_macro", mode="macro", width=1120, height=840, samples=24, engine="EEVEE").images[0])
        exploded_png = Path(render_studio_shot(glb_path, assets_dir / "r_exp", mode="exploded", width=1120, height=840, samples=24, engine="EEVEE").images[0])
    else:
        if not hero_png.is_file():
            _make_fallback_render(hero_png, "AetherOne Hero")
        if not macro_png.is_file():
            _make_fallback_render(macro_png, "Macro Fin Ring")
        if not exploded_png.is_file():
            _make_fallback_render(exploded_png, "Exploded Chassis")

    deck = DeckBuilder("AetherOne · Demo Keynote", theme="pro_titanium", copy_mode=CopyMode.PRODUCT_LAUNCH, cache_dir=out_dir / ".cache")
    t = deck.theme
    accent_grad = t.gradient("accent_grad")

    # Slide 1: Hero Product
    deck.render_layout(
        "hero_product",
        {
            "eyebrow": "FLAGSHIP HARDWARE · DEMO",
            "title": "Silence, machined.",
            "subtitle": "AetherOne acoustic & laminar airflow hub.\nBuilt for studios that demand focus.",
            "image": str(hero_png),
            "tag": "aether_hero",
        },
        notes="[⏸ 翻下页停1秒 · 开场主视觉展示]",
    )

    # Slide 2: Giant Typography + Occluded Subsystem Seeds behind persistent !!aether_hero
    s2 = deck.new_slide(notes="[⏸ 翻下页停1秒 · 遮挡埋种准备向下一页炸开]")
    deck.glow(s2, 6.666, 3.3, 4.2, t.glow.primary_color, alpha=20, slot=1)
    deck.eyebrow(s2, "ARCHITECTURE", y=1.15, x=1.5, w=10.33, align="c")
    deck.title(s2, "Four cores. Zero turbulence.", y=1.65, x=1.2, w=10.93, h=1.35, size=56, align="c", grad=accent_grad)
    deck.text(s2, 2.5, 3.05, 8.33, 0.9, "Every acoustic and thermal stage fits inside one rigid titanium ring.", size=17, color=t.color("fg_secondary"), align="c")
    # Occluded seeds placed BEFORE foreground hero product so they sit underneath in Z-order
    seed_coords = [(5.62, 5.05), (5.62, 5.42), (6.20, 5.05), (6.20, 5.42)]
    for i, (sx, sy) in enumerate(seed_coords):
        deck.rect(s2, sx, sy, 1.45, 0.58, fill=t.gradient("card_grad"), line=t.color("border"), radius=0.12, name=f"!!mod_{i+1}")
    deck.materials.add_floating_product(s2, 4.96, 4.55, 3.4, 2.55, hero_png, tag="aether_hero", with_shadow=False)
    deck.footer(s2)
    deck.add_morph(s2, dur=1050)
    deck.add_builds(s2, level=MotionLevel.STANDARD_SWITCH)

    # Slide 3: Exploded View (occluded seeds fly outward symmetrically around !!aether_hero!)
    s3 = deck.new_slide(notes="[⏸ 翻下页停1秒 · 炸开展示内部四大模块]")
    deck.glow(s3, 6.666, 4.2, 3.6, t.glow.primary_color, alpha=24, slot=1)
    deck.eyebrow(s3, "MODULAR CHASSIS", y=0.68)
    deck.title(s3, "Engineered from the core outward.", y=1.04, size=40)
    deck.materials.add_floating_product(s3, 4.56, 2.25, 4.2, 3.7, exploded_png, tag="aether_hero")
    mods = [
        ("01 · Titanium Shell", "CNC-machined enclosure dampens resonance."),
        ("02 · Copper Fin Ring", "Radial heat pipe spreads thermal load."),
        ("03 · Laminar Impeller", "Balanced blades eliminate tonal whine."),
        ("04 · Optical Telemetry", "Ambient ring communicates live state."),
    ]
    pos = [(0.90, 2.25), (0.90, 4.35), (9.03, 2.25), (9.03, 4.35)]
    for i, ((mx, my), (mh, md)) in enumerate(zip(pos, mods)):
        deck.rect(s3, mx, my, 3.40, 1.65, fill=t.gradient("card_grad"), line=t.color("border"), radius=0.16, name=f"!!mod_{i+1}")
        deck.text(s3, mx + 0.24, my + 0.24, 2.92, 0.4, mh, size=17, bold=True, color=t.color("fg"))
        deck.text(s3, mx + 0.24, my + 0.72, 2.92, 0.75, md, size=13, color=t.color("fg_secondary"), spacing=1.28)
    deck.footer(s3)
    deck.add_morph(s3, dur=1150)
    deck.add_builds(s3, level=MotionLevel.HERO_LAUNCH)

    # Slide 4: Macro Detail (retains docked !!aether_hero & promotes !!mod_1 into featured detail strip)
    s4 = deck.render_layout(
        "macro_detail",
        {
            "eyebrow": "CRAFTSMANSHIP",
            "title": "Precision chamfered acoustic ring.",
            "image": str(macro_png),
            "callouts": [
                ("Finish", "Micro-blasted grade-5 titanium (Demo Spec)"),
                ("Clearance", "0.35 mm impeller shroud tolerance"),
                ("Thermal", "Direct radial fin dissipation path"),
            ],
        },
        notes="[⏸ 翻下页停1秒 · 微距特写推进]",
    )
    deck.materials.add_floating_product(s4, 0.85, 5.45, 1.9, 1.42, hero_png, tag="aether_hero", with_shadow=False)
    deck.rect(s4, 10.65, 5.75, 1.85, 0.65, fill=t.gradient("card_grad"), line=t.color("border"), radius=0.12, name="!!mod_4")
    deck.text(s4, 10.75, 5.90, 1.65, 0.35, "Optical Ring", size=11, bold=True, color=t.color("fg"), align="c")
    deck.add_morph(s4, dur=1050)
    deck.add_builds(s4, level=MotionLevel.FOCAL_REVEAL)

    # Slide 5: 3D Orbit View A (placeholder frame replaced by real .glb when PowerPoint COM runs; keeps !!aether_hero corner anchor)
    s5 = deck.new_slide(notes="[⏸ 翻下页停1秒 · 原生 3D 模型旋转展示 A]")
    deck.glow(s5, 9.2, 3.9, 3.5, t.glow.primary_color, alpha=24, slot=1)
    deck.eyebrow(s5, "REAL-TIME 3D ORBIT", y=1.35, w=5.4)
    deck.title(s5, "Sculpted for 360° airflow.", y=1.78, w=5.4, size=44, h=1.45)
    deck.text(s5, 0.90, 3.45, 5.1, 1.5, "Native GLB geometry orbits seamlessly between consecutive Morph slides inside PowerPoint.", size=15, color=t.color("fg_secondary"), spacing=1.35)
    deck.materials.add_floating_product(s5, 0.90, 6.16, 1.12, 0.84, hero_png, tag="aether_hero", with_shadow=False)
    if not (use_com and is_powerpoint_available() and glb_path.is_file()):
        deck.materials.add_floating_product(s5, 6.7, 1.4, 5.2, 4.6, hero_png, tag="hub_3d_preview")
    deck.footer(s5)
    deck.add_morph(s5, dur=1100)
    deck.add_builds(s5, level=MotionLevel.FOCAL_REVEAL)

    # Slide 6: 3D Orbit View B
    s6 = deck.new_slide(notes="[⏸ 翻下页停1秒 · 原生 3D 模型旋转展示 B]")
    deck.glow(s6, 3.9, 3.9, 3.5, t.glow.secondary_color, alpha=24, slot=1)
    deck.eyebrow(s6, "THERMAL INTAKE", y=1.35, x=7.0, w=5.4)
    deck.title(s6, "360° bottom intake.", y=1.78, x=7.0, w=5.4, size=44, h=1.45)
    deck.text(s6, 7.0, 3.45, 5.3, 1.5, "Recessed plinth channels cool air quietly around the full perimeter.", size=15, color=t.color("fg_secondary"), spacing=1.35)
    deck.materials.add_floating_product(s6, 7.00, 6.16, 1.12, 0.84, hero_png, tag="aether_hero", with_shadow=False)
    if not (use_com and is_powerpoint_available() and glb_path.is_file()):
        deck.materials.add_floating_product(s6, 1.1, 1.4, 5.2, 4.6, exploded_png, tag="hub_3d_preview")
    deck.footer(s6)
    deck.add_morph(s6, dur=1150)
    deck.add_builds(s6, level=MotionLevel.FOCAL_REVEAL)

    # Slide 7: Device Showcase (Mobile Control UI + receding hardware companion)
    s7 = deck.render_layout(
        "device_showcase",
        {
            "eyebrow": "MOBILE TELEMETRY",
            "title": "Acoustic control in your hand.",
            "subtitle": "Adjust laminar output, inspect thermal deltas, and switch Studio profiles from a clean companion interface.",
            "image": str(mobile_png),
            "device_type": "phone",
            "tag": "aether_phone",
        },
        notes="[⏸ 翻下页停1秒 · 手机控制界面展示]",
    )
    deck.materials.add_floating_product(s7, 0.90, 5.05, 2.5, 1.88, hero_png, tag="aether_hero", with_shadow=False)
    deck.add_morph(s7, dur=1050)
    deck.add_builds(s7, level=MotionLevel.FOCAL_REVEAL)

    # Slide 8: Before / After (Demo Data; phone screen persists compactly into Bento handoff)
    s8 = deck.render_layout(
        "before_after",
        {
            "eyebrow": "ACOUSTIC BENCHMARK (DEMO DATA)",
            "title": "Whisper-quiet under sustained load.",
            "before": {"label": "CONVENTIONAL FAN (DEMO)", "metric": "38.2 dBA", "detail": "Audible blade-pass tone at 1 m desk distance."},
            "after": {"label": "AETHERONE LAMINAR (DEMO)", "metric": "21.4 dBA", "detail": "Broadband laminar profile below studio noise floor."},
        },
    )
    deck.phone(s8, 11.45, 5.25, 1.55, mobile_png, tag="aether_phone", bezel=0.035, r_frame=0.18, r_img=0.14)
    deck.rect(s8, 9.10, 5.85, 2.10, 0.65, fill=t.gradient("card_hi_grad"), line=t.color("border_highlight"), radius=0.12, name="!!aether_metric")
    deck.text(s8, 9.20, 6.00, 1.90, 0.35, "21.4 dBA", size=14, bold=True, color=t.color("accent"), align="c")
    deck.add_morph(s8, dur=950)
    deck.add_builds(s8, level=MotionLevel.STANDARD_SWITCH)

    # Slide 9: Bento Summary (merges phone + hardware anchor + metric)
    s9 = deck.render_layout(
        "bento_grid",
        {
            "eyebrow": "AT A GLANCE",
            "title": "AetherOne in five dimensions.",
            "tiles": [
                ("Grade-5 Titanium", "Machined monolithic shell with damped elastomer base."),
                ("21.4 dBA Floor", "Illustrative demo acoustic measurement at 1 m."),
                ("-4.8 °C Delta", "Demo thermal headroom improvement."),
                ("360° Laminar Flow", "Zero directional hot spots across desk workspace."),
                ("Companion App", "Live curve tuning"),
            ],
            "strip": "AetherOne Demo Deck · All benchmark figures shown are illustrative demo data",
        },
        notes="[⏸ 翻下页停1秒 · Apple Bento 全景总结]",
    )
    deck.phone(s9, 10.32, 2.95, 2.95, mobile_png, tag="aether_phone", bezel=0.055, r_frame=0.28, r_img=0.22)
    deck.rect(s9, 4.95, 2.15, 2.25, 0.68, fill=t.gradient("card_hi_grad"), line=t.color("border_highlight"), radius=0.12, name="!!aether_metric")
    deck.text(s9, 5.05, 2.31, 2.05, 0.35, "21.4 dBA Floor", size=13, bold=True, color=t.color("accent"), align="c")
    deck.materials.add_floating_product(s9, 10.65, 0.62, 1.85, 1.38, hero_png, tag="aether_hero", with_shadow=False)
    deck.add_morph(s9, dur=1100)
    deck.add_builds(s9, level=MotionLevel.SPATIAL_REFLOW)

    # Slide 10: Closing (hardware emblem arrives center above statement)
    s10 = deck.render_layout(
        "closing_statement",
        {
            "eyebrow": "AETHERONE",
            "title": "Engineered for calm.",
            "subtitle": "Built with apple-keynote-ppt v3.2.1 · Editable PPTX + Blender 3D",
        },
    )
    deck.materials.add_floating_product(s10, 5.46, 0.95, 2.4, 1.8, hero_png, tag="aether_hero", with_shadow=False)
    deck.add_morph(s10, dur=900)
    deck.add_builds(s10, level=MotionLevel.SUBTLE_ENTRANCE)

    raw_pptx = out_dir / "aetherone_launch_raw.pptx"
    final_pptx = out_dir / "aetherone_launch.pptx"
    deck.save(raw_pptx)

    if use_com and is_powerpoint_available():
        models_3d = []
        if glb_path.is_file():
            models_3d = [
                {"slide": 5, "path": str(glb_path), "name": "!!hub_3d", "left_pt": 465, "top_pt": 75, "width_pt": 435, "height_pt": 370, "rx": 22, "ry": -32, "rz": 0},
                {"slide": 6, "path": str(glb_path), "name": "!!hub_3d", "left_pt": 48, "top_pt": 75, "width_pt": 435, "height_pt": 370, "rx": -18, "ry": 142, "rz": 0},
            ]
        sfx = [{"slide": k, "path": str(sfx_wav)} for k in (3, 5, 6, 9)]
        run_com_pipeline(
            raw_pptx,
            output_pptx_path=final_pptx,
            export_png_dir=out_dir / "slides_png",
            png_width=1600,
            png_height=900,
            export_mp4_path=out_dir / "aetherone_launch_preview.mp4",
            default_slide_duration=2.4,
            mp4_resolution=720,
            mp4_fps=30,
            use_timings=True,
            models_3d=models_3d,
            sfx=sfx,
        )
    else:
        deck.save(final_pptx)
    return final_pptx


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--out-dir", type=Path, default=Path(__file__).resolve().parent / "output")
    ap.add_argument("--with-blender", action="store_true")
    ap.add_argument("--with-com", action="store_true")
    args = ap.parse_args()
    out = build_demo1(args.out_dir, use_blender=args.with_blender, use_com=args.with_com)
    print("Built Demo 1 ->", out)


if __name__ == "__main__":
    main()
