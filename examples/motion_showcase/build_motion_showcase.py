"""Flagship Demo: AeroCore S1 — 20-Beat Motion Continuity Showcase.

Demonstrates continuous subject handoffs, multi-stage Bridge Slides,
Blender 4.5 Cycles OptiX renders, native .glb 3D orbit (via COM),
physical OOXML timeline staggers, and interactive UI extraction/reintegration.
"""
from __future__ import annotations

import argparse
import json
import subprocess
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from PIL import Image, ImageDraw, ImageFont
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from scripts import (
    CopyMode,
    DeckBuilder,
    MotionIntensity,
    MotionLevel,
    audit_continuity,
)
from scripts.art_director import ArtDirector, PresentationBrief, SlideInput
from scripts.morph_engine import set_morph
from scripts.motion_timeline import EasingCurve, MotionTimeline, TimelineAction, TimelineStage, TimingRelation
from scripts.powerpoint_com import is_powerpoint_available, run_com_pipeline
from scripts.qa_runner import run_qa
from scripts.theme_engine import get_theme


def _font(pt: int):
    for fp in ("C:/Windows/Fonts/segoeui.ttf", "C:/Windows/Fonts/msyh.ttc", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
        if Path(fp).is_file():
            try:
                return ImageFont.truetype(fp, pt)
            except Exception:
                pass
    return ImageFont.load_default()


def _render_companion_ui(path: Path) -> Path:
    im = Image.new("RGB", (540, 960), (11, 14, 22))
    d = ImageDraw.Draw(im)
    d.text((38, 48), "AeroCore App", fill=(242, 245, 250), font=_font(30))
    d.text((38, 86), "Studio Acoustics  •  Online", fill=(86, 204, 255), font=_font(18))
    cx, cy = 270, 290
    d.ellipse([cx - 140, cy - 140, cx + 140, cy + 140], outline=(38, 175, 255), width=12)
    d.ellipse([cx - 120, cy - 120, cx + 120, cy + 120], fill=(20, 25, 38))
    d.text((cx - 82, cy - 50), "21.4", fill=(245, 247, 252), font=_font(68))
    d.text((cx - 32, cy + 36), "dBA", fill=(90, 200, 250), font=_font(24))
    for idx, (lbl, val, col) in enumerate(
        [
            ("Laminar Target", "48% Quiet Mode", (90, 200, 250)),
            ("Thermal Drift", "-4.8 °C Delta", (52, 211, 153)),
            ("M1 Power Draw", "4.2 W Idle", (168, 148, 255)),
        ]
    ):
        y0 = 490 + idx * 138
        d.rounded_rectangle([32, y0, 508, y0 + 114], radius=24, fill=(24, 29, 44), outline=(58, 72, 102), width=2)
        d.text((58, y0 + 20), lbl, fill=(160, 170, 192), font=_font(19))
        d.text((58, y0 + 54), val, fill=col, font=_font(30))
    path.parent.mkdir(parents=True, exist_ok=True)
    im.save(path)
    return path


def _render_widget_card(path: Path) -> Path:
    im = Image.new("RGBA", (620, 320), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle([8, 8, 612, 312], radius=34, fill=(20, 27, 42, 245), outline=(66, 185, 255, 230), width=4)
    d.text((42, 34), "LAMINAR FLOW TELEMETRY (DEMO)", fill=(96, 204, 255, 255), font=_font(22))
    d.text((42, 84), "48% Velocity  •  21.4 dBA", fill=(245, 248, 255, 255), font=_font(44))
    d.text((42, 154), "Active Stator Phase Cancellation", fill=(165, 175, 195, 255), font=_font(24))
    pts = [(42 + i * 48, 260 - int(22 * ((i * 7 % 5) / 4.0))) for i in range(11)]
    d.line(pts, fill=(52, 211, 153, 255), width=6)
    path.parent.mkdir(parents=True, exist_ok=True)
    im.save(path)
    return path


def _render_chart_card(path: Path) -> Path:
    im = Image.new("RGBA", (920, 480), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle([8, 8, 912, 472], radius=28, fill=(18, 22, 34, 240), outline=(60, 74, 108, 200), width=3)
    d.text((44, 34), "ACOUSTIC FLOOR COMPARISON (dBA @ 1m, Demo Data)", fill=(200, 212, 232, 255), font=_font(24))
    bars = [
        ("Conventional DC Fan", 36.2, (110, 120, 140, 255)),
        ("Gen-1 Hub", 29.8, (120, 150, 195, 255)),
        ("AeroCore S1 (M1)", 21.4, (41, 165, 255, 255)),
    ]
    for i, (lbl, val, col) in enumerate(bars):
        y0 = 110 + i * 112
        d.text((44, y0), lbl, fill=(228, 234, 246, 255), font=_font(23))
        bw = int((val / 40.0) * 560)
        d.rounded_rectangle([44, y0 + 38, 44 + bw, y0 + 78], radius=12, fill=col)
        d.text((58 + bw, y0 + 40), f"{val:.1f} dBA", fill=(245, 248, 255, 255), font=_font(24))
    path.parent.mkdir(parents=True, exist_ok=True)
    im.save(path)
    return path


def _ensure_blender_renders(assets_dir: Path, blender_exe: Path | None) -> dict[str, Path]:
    script = Path(__file__).resolve().parent / "build_aerocore_3d.py"
    req_files = [
        "hero_studio_dark.png",
        "hero_three_quarter.png",
        "top_control_closeup.png",
        "side_profile_port.png",
        "macro_impeller_louver.png",
        "exploded_layers.png",
        "pcb_m1_chip.png",
    ]
    missing = [f for f in req_files if not (assets_dir / f).is_file()]
    if missing and blender_exe and blender_exe.is_file():
        subprocess.run([sys.executable, str(script), "--prepare-textures", "--out-dir", str(assets_dir)], check=True)
        subprocess.run(
            [
                str(blender_exe),
                "--background",
                "--factory-startup",
                "--python",
                str(script),
                "--",
                "--out-dir",
                str(assets_dir),
                "--samples",
                "48",
                "--width",
                "1200",
                "--height",
                "900",
            ],
            check=True,
        )
    out = {k.replace(".png", ""): assets_dir / k for k in req_files}
    for key, fp in out.items():
        if not fp.is_file():
            im = Image.new("RGBA", (960, 720), (16, 18, 26, 255) if "dark" in key else (0, 0, 0, 0))
            dr = ImageDraw.Draw(im)
            dr.ellipse([220, 120, 740, 600], fill=(32, 38, 52, 255), outline=(66, 185, 255, 230), width=6)
            dr.text((340, 340), f"AeroCore S1 ({key})", fill=(240, 245, 255, 255), font=_font(26))
            fp.parent.mkdir(parents=True, exist_ok=True)
            im.save(fp)
    return {**out, "glb": assets_dir / "aerocore_s1.glb"}


def _pic(slide, img_path: Path, x: float, y: float, w: float, h: float, name: str):
    pic = slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), Inches(w), Inches(h))
    pic.name = name
    return pic


def _labeled_rect(
    slide,
    name: str,
    left: float,
    top: float,
    w: float,
    h: float,
    fill_rgb: RGBColor,
    *,
    text: str = "",
    font_pt: int = 16,
    text_rgb: RGBColor | None = None,
    border_rgb: RGBColor | None = None,
    radius: float = 0.14,
):
    sp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(w), Inches(h))
    sp.name = name
    sp.fill.solid()
    sp.fill.fore_color.rgb = fill_rgb
    if border_rgb is not None:
        sp.line.color.rgb = border_rgb
        sp.line.width = Pt(1.25)
    else:
        sp.line.fill.background()
    if sp.adjustments:
        sp.adjustments[0] = radius
    sp.shadow.inherit = False
    if text:
        tf = sp.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = text
        run.font.size = Pt(font_pt)
        run.font.bold = True
        run.font.color.rgb = text_rgb or RGBColor(242, 245, 250)
    return sp


def build_showcase(out_dir: Path, *, use_com: bool = False, use_blender: bool = True) -> dict[str, object]:
    out_dir.mkdir(parents=True, exist_ok=True)
    blender_dir = out_dir / "assets" / "blender"
    ui_dir = out_dir / "assets" / "ui"
    blender_exe = Path(r"C:\Program Files\Blender Foundation\Blender 4.5\blender.exe") if use_blender else None
    renders = _ensure_blender_renders(blender_dir, blender_exe)
    phone_ui = _render_companion_ui(ui_dir / "companion_app.png")
    widget_png = _render_widget_card(ui_dir / "airflow_widget.png")
    chart_png = _render_chart_card(ui_dir / "acoustic_chart.png")

    th = get_theme("keynote_dark")
    deck = DeckBuilder(
        "AeroCore S1 — Motion Continuity Showcase",
        theme="keynote_dark",
        copy_mode=CopyMode.PRODUCT_LAUNCH,
        motion_level=MotionLevel.HERO_LAUNCH,
        motion_intensity=MotionIntensity.SHOWCASE,
        allow_bridge_slides=True,
        cache_dir=out_dir / ".cache",
    )
    art_plan = ArtDirector().design(
        PresentationBrief(
            goal="Showcase AeroCore S1 hardware-to-silicon-to-software continuity",
            product_type="hardware",
            target_slides=20,
            motion_intensity=MotionIntensity.SHOWCASE,
            slides_input=[
                SlideInput(
                    title=f"Beat {i:02d}",
                    summary=f"Stage {i}",
                    content_kind="cover"
                    if i == 1
                    else (
                        "closing"
                        if i == 20
                        else "architecture"
                        if i in (5, 7, 9)
                        else "device"
                        if i in (4, 13, 17)
                        else "data"
                        if i in (15, 16)
                        else "feature"
                    ),
                )
                for i in range(1, 21)
            ],
        )
    )
    beats = art_plan.storyboard

    fg_hex = th.color("fg")
    muted_hex = th.color("fg_secondary")
    accent_hex = th.color("accent")
    cyan_hex = th.color("accent_2", "5AC8FA")

    DARK_CARD = RGBColor(20, 25, 38)
    ACCENT = RGBColor.from_string(accent_hex)
    CYAN = RGBColor.from_string(cyan_hex)
    GREEN = RGBColor(52, 211, 153)

    def add_header(sl, eyebrow: str, headline: str, x: float = 0.85, y: float = 0.55, w: float = 11.4, size: int = 34, align: str = "l"):
        deck.eyebrow(sl, eyebrow, y=y, x=x, w=w, align=align)
        hdr_h = 1.35 if w < 5.2 else 0.88
        deck.text(sl, x, y + 0.34, w, hdr_h, headline, size=size, bold=True, color=fg_hex, align=align)

    def add_spec_card(sl, title: str, body: str, x: float, y: float, w: float, h: float, name: str):
        deck.rect(sl, x, y, w, h, fill=th.gradient("card_grad"), line=th.color("border"), radius=0.16, name=name)
        deck.text(sl, x + 0.24, y + 0.20, w - 0.48, 0.36, title, size=17, bold=True, color=fg_hex)
        deck.text(sl, x + 0.24, y + 0.62, w - 0.48, h - 0.72, body, size=13, color=muted_hex, spacing=1.25)

    def _stagger_names(sl, idx_num: int, names: list[str], *, base_delay: int = 200, stagger: int = 110, dur: int = 500, stage=TimelineStage.CONTENT_ENTRANCE):
        by_name = {sp.name: sp.shape_id for sp in sl.shapes}
        tl = MotionTimeline(slide_index=idx_num)
        for i, nm in enumerate(names):
            sid = by_name.get(nm)
            if sid is not None:
                tl.add_action(
                    TimelineAction(
                        shape_id=sid,
                        stage=stage,
                        relation=TimingRelation.WITH_PREVIOUS if i == 0 else TimingRelation.STAGGER,
                        duration=dur,
                        delay=base_delay if i == 0 else 0,
                        stagger_interval=stagger,
                        easing=EasingCurve.DECELERATED_GLIDE,
                    )
                )
        tl.apply_to_slide(sl)

    # ------------------------------------------------------------------
    # BEAT 01: Product Debut in Obsidian Studio
    # ------------------------------------------------------------------
    s01 = deck.new_slide(notes="Slide 01: AeroCore S1 enters from obsidian studio with quiet authority.")
    deck.glow(s01, 6.666, 4.25, 4.4, accent_hex, alpha=32, slot=1)
    _pic(s01, renders["hero_three_quarter"], 3.15, 1.55, 7.0, 5.25, "!!aerocore_hero")
    deck.eyebrow(s01, "AEROCORE S1  •  PRECISION DESKTOP AIRFLOW", y=0.52, x=1.2, w=10.9, align="c")
    deck.text(s01, 1.2, 0.88, 10.9, 0.75, "Whisper quiet. Machined alive.", size=42, bold=True, color=fg_hex, align="c", name="hero_headline_01")
    deck.text(s01, 1.2, 6.95, 10.9, 0.32, "Demo telemetry & procedural Blender 4.5 industrial renders", size=11, color=muted_hex, align="c")
    _stagger_names(s01, 1, ["hero_headline_01"], base_delay=120, stagger=180, dur=550, stage=TimelineStage.CONTENT_ENTRANCE)

    # ------------------------------------------------------------------
    # BEAT 02: Hero To Feature (Chassis glides left, acoustic cards stagger right)
    # ------------------------------------------------------------------
    s02 = deck.new_slide(notes="Slide 02: Hero chassis moves left; 21.4 dBA acoustic chamber specs emerge from behind.")
    deck.glow(s02, 3.4, 3.9, 3.1, cyan_hex, alpha=22, slot=1)
    _pic(s02, renders["hero_three_quarter"], 0.65, 1.85, 5.6, 4.2, "!!aerocore_hero")
    add_header(s02, "01 / ACOUSTIC ARCHITECTURE", "21.4 dBA laminar quietness", x=6.7, y=0.95, w=5.8, size=34)
    add_spec_card(s02, "Dual-Chamber Stator", "9-blade swept carbon impeller tuned below whisper threshold.", 6.7, 2.45, 5.6, 1.55, "spec_acoustics_02")
    add_spec_card(s02, "CNC Titanium Collar", "Single-billet upper ring seals acoustic resonance.", 6.7, 4.22, 5.6, 1.55, "spec_chassis_02")
    set_morph(s02, dur=1050)
    _stagger_names(s02, 2, ["spec_acoustics_02", "spec_chassis_02"], base_delay=260, stagger=120, dur=480)

    # ------------------------------------------------------------------
    # BEAT 03: Infinite Push In -> Top Control Dial & Circular OLED
    # ------------------------------------------------------------------
    s03 = deck.new_slide(notes="Slide 03: Camera pushes into top knurled bezel and circular sapphire OLED.")
    _pic(s03, renders["hero_three_quarter"], -2.6, 4.6, 3.2, 2.4, "!!aerocore_hero")
    _pic(s03, renders["top_control_closeup"], 1.55, 1.15, 7.2, 5.4, "!!oled_face")
    add_header(s03, "02 / TACTILE CONTROL", "48-notch knurled dial. OLED heart.", x=8.65, y=2.1, w=4.0, size=29)
    deck.text(s03, 8.65, 3.8, 4.0, 1.6, "Rotate for stepless airflow.\nTap glass to cycle Studio profiles.", size=17, color=muted_hex, name="dial_copy_03")
    set_morph(s03, dur=1150)

    # ------------------------------------------------------------------
    # BEAT 04 + Bridge Slide: Device/OLED To Fullscreen Telemetry Canvas
    # ------------------------------------------------------------------
    b04 = deck.add_bridge_slide(after_logical_slide=3, transition_id="device_to_fullscreen", morph_dur_ms=420, adv_tm_ms=50)
    _pic(b04, renders["top_control_closeup"], 0.35, -0.45, 12.6, 9.45, "!!oled_face")

    s04 = deck.new_slide(notes="Slide 04: OLED telemetry fills frame; 4 module anchors seed cleanly from center.")
    _pic(s04, renders["top_control_closeup"], 2.9, 0.72, 7.53, 5.65, "!!oled_face")
    deck.eyebrow(s04, "03 / LIVE TELEMETRY SURFACE", y=0.38, x=0.9, w=11.5, align="c")
    _labeled_rect(s04, "!!mod_acoustic", 5.45, 2.75, 2.4, 0.88, DARK_CARD, text="21.4 dBA", font_pt=14, border_rgb=CYAN)
    _labeled_rect(s04, "!!mod_laminar", 5.45, 2.75, 2.4, 0.88, DARK_CARD, text="48% Flow", font_pt=14, border_rgb=ACCENT)
    _labeled_rect(s04, "!!mod_thermal", 5.45, 2.75, 2.4, 0.88, DARK_CARD, text="-4.8 °C", font_pt=14, border_rgb=GREEN)
    _labeled_rect(s04, "!!mod_rf", 5.45, 2.75, 2.4, 0.88, DARK_CARD, text="Thread / BLE", font_pt=14, border_rgb=CYAN)
    oled_sp = [sp for sp in s04.shapes if sp.name == "!!oled_face"][0]
    s04.shapes._spTree.remove(oled_sp._element)
    s04.shapes._spTree.append(oled_sp._element)
    deck.text(s04, 1.5, 6.65, 10.3, 0.35, "Real-time acoustic & thermal telemetry rendered on sapphire glass", size=12, color=muted_hex, align="c")
    set_morph(s04, dur=900)

    # ------------------------------------------------------------------
    # BEAT 05: Radial Explode (OLED shrinks to hub center -> 4 subsystem cards explode radially)
    # ------------------------------------------------------------------
    s05 = deck.new_slide(notes="Slide 05: Radial explode splits OLED control node into 4 telemetry subsystems.")
    _labeled_rect(s05, "!!mod_acoustic", 1.15, 1.35, 3.25, 1.45, DARK_CARD, text="Acoustics\n21.4 dBA Floor", font_pt=16, border_rgb=CYAN)
    _labeled_rect(s05, "!!mod_laminar", 8.93, 1.35, 3.25, 1.45, DARK_CARD, text="Laminar Matrix\n48% Stepped Flow", font_pt=16, border_rgb=ACCENT)
    _labeled_rect(s05, "!!mod_thermal", 1.15, 4.75, 3.25, 1.45, DARK_CARD, text="Copper Sink\n-4.8 °C Drift", font_pt=16, border_rgb=GREEN)
    _labeled_rect(s05, "!!mod_rf", 8.93, 4.75, 3.25, 1.45, DARK_CARD, text="Radio Link\nThread / BLE 5.4", font_pt=16, border_rgb=CYAN)
    _pic(s05, renders["top_control_closeup"], 5.15, 2.65, 3.03, 2.27, "!!oled_face")
    add_header(s05, "04 / RADIAL SUBSYSTEM SPLIT", "Four closed-loop control domains", x=0.85, y=0.38, w=11.6, size=30, align="c")
    set_morph(s05, dur=1150)

    # ------------------------------------------------------------------
    # BEAT 06: Focus Shift -> Modules orbit perimeter while AeroCore M1 Chip takes spotlight
    # ------------------------------------------------------------------
    s06 = deck.new_slide(notes="Slide 06: Subsystems step aside; AeroCore M1 custom PCB silicon takes center focus.")
    _pic(s06, renders["pcb_m1_chip"], 3.25, 1.65, 6.8, 5.1, "!!m1_silicon")
    _labeled_rect(s06, "!!mod_acoustic", 0.55, 1.85, 2.35, 0.92, DARK_CARD, text="Acoustics", font_pt=13, border_rgb=CYAN)
    _labeled_rect(s06, "!!mod_laminar", 10.43, 1.85, 2.35, 0.92, DARK_CARD, text="Laminar Flow", font_pt=13, border_rgb=ACCENT)
    _labeled_rect(s06, "!!mod_thermal", 0.55, 5.25, 2.35, 0.92, DARK_CARD, text="Thermal ADC", font_pt=13, border_rgb=GREEN)
    _labeled_rect(s06, "!!mod_rf", 10.43, 5.25, 2.35, 0.92, DARK_CARD, text="Thread RF", font_pt=13, border_rgb=CYAN)
    add_header(s06, "05 / SILICON CORE", "AeroCore M1 drives all four loops", x=0.85, y=0.40, w=11.6, size=32, align="c")
    set_morph(s06, dur=1050)

    # ------------------------------------------------------------------
    # BEAT 07: Grid To Architecture -> Structured Signal-Path Diagram
    # ------------------------------------------------------------------
    s07 = deck.new_slide(notes="Slide 07: Modules and M1 silicon snap into a clean horizontal architecture pipeline.")
    _pic(s07, renders["pcb_m1_chip"], 5.15, 2.60, 3.0, 2.25, "!!m1_silicon")
    _labeled_rect(s07, "!!mod_acoustic", 0.95, 2.15, 2.85, 1.15, DARK_CARD, text="MEMS Mic Array\n200 Hz Sampling", font_pt=14, border_rgb=CYAN)
    _labeled_rect(s07, "!!mod_thermal", 0.95, 4.10, 2.85, 1.15, DARK_CARD, text="Thermal Bridge\n0.05°C Precision", font_pt=14, border_rgb=GREEN)
    _labeled_rect(s07, "!!mod_laminar", 9.53, 2.15, 2.85, 1.15, DARK_CARD, text="FOC Motor Driver\n9-Blade Impeller", font_pt=14, border_rgb=ACCENT)
    _labeled_rect(s07, "!!mod_rf", 9.53, 4.10, 2.85, 1.15, DARK_CARD, text="Matter / Thread\nWeb & iOS Sync", font_pt=14, border_rgb=CYAN)
    add_header(s07, "06 / SIGNAL ARCHITECTURE", "Sensor to stator in 2.4 milliseconds", x=0.85, y=0.48, w=11.6, size=32, align="c")
    set_morph(s07, dur=1050)

    # ------------------------------------------------------------------
    # BEAT 08: Architecture To Product (Converge magnetically -> Hero re-emerges)
    # ------------------------------------------------------------------
    s08 = deck.new_slide(notes="Slide 08: Architecture nodes converge cleanly into unified AeroCore S1 industrial form.")
    _labeled_rect(s08, "!!mod_acoustic", 5.2, 3.2, 2.8, 1.0, DARK_CARD, text="Acoustics", font_pt=12, border_rgb=CYAN)
    _labeled_rect(s08, "!!mod_thermal", 5.2, 3.2, 2.8, 1.0, DARK_CARD, text="Thermal", font_pt=12, border_rgb=GREEN)
    _labeled_rect(s08, "!!mod_laminar", 5.2, 3.2, 2.8, 1.0, DARK_CARD, text="FOC", font_pt=12, border_rgb=ACCENT)
    _labeled_rect(s08, "!!mod_rf", 5.2, 3.2, 2.8, 1.0, DARK_CARD, text="Thread", font_pt=12, border_rgb=CYAN)
    _pic(s08, renders["pcb_m1_chip"], 5.45, 3.05, 2.4, 1.8, "!!m1_silicon")
    _pic(s08, renders["hero_three_quarter"], 3.35, 1.45, 6.6, 4.95, "!!aerocore_hero")
    add_header(s08, "07 / MAGNETIC CONVERGENCE", "Every subsystem folded inside 128 mm", x=0.85, y=0.45, w=11.6, size=32, align="c")
    set_morph(s08, dur=1150)

    # ------------------------------------------------------------------
    # BEAT 09: Layer Separation (Assembled Hero shifts left -> Vertical Exploded Assembly)
    # ------------------------------------------------------------------
    s09 = deck.new_slide(notes="Slide 09: Vertical exploded stack shows titanium cap, impeller, heatsink, and M1 PCB.")
    _pic(s09, renders["hero_three_quarter"], 0.55, 2.25, 3.8, 2.85, "!!aerocore_hero")
    _pic(s09, renders["exploded_layers"], 4.45, 1.62, 5.75, 5.20, "!!aerocore_exploded")
    add_header(s09, "08 / LAYER SEPARATION", "Five serviceable CNC assemblies", x=0.85, y=0.42, w=11.6, size=32)
    layer_notes = [
        ("01 Sapphire + Knurled Ring", 1.75),
        ("02 9-Blade Carbon Impeller", 2.95),
        ("03 Micro-Fin Copper Core", 4.15),
        ("04 AeroCore M1 Silicon PCB", 5.35),
    ]
    for idx, (lbl, y_pos) in enumerate(layer_notes):
        deck.text(s09, 10.65, y_pos, 2.3, 0.5, lbl, size=14, bold=True, color=cyan_hex if idx % 2 == 0 else fg_hex, name=f"layer_lbl_{idx}")
    set_morph(s09, dur=1100)

    # ------------------------------------------------------------------
    # BEAT 10: Infinite Push In -> Macro Impeller & Louver Vanes
    # ------------------------------------------------------------------
    s10 = deck.new_slide(notes="Slide 10: Camera zooms into brushed stator blades and anodized intake louver ring.")
    _pic(s10, renders["exploded_layers"], -3.2, 0.8, 3.2, 2.9, "!!aerocore_exploded")
    _pic(s10, renders["macro_impeller_louver"], 0.95, 1.45, 7.2, 5.4, "!!aerocore_macro")
    add_header(s10, "09 / AERO STATOR GEOMETRY", "28 intake vanes kill turbulence", x=8.35, y=1.8, w=4.3, size=30)
    add_spec_card(s10, "Swept Pitch Profile", "Maintains laminar exhaust beyond 1.4 m while cutting blade-pass tone.", 8.35, 3.45, 4.2, 2.1, "card_stator_10")
    set_morph(s10, dur=1100)

    # ------------------------------------------------------------------
    # BEAT 11: Continuous Horizontal Pan -> Side Profile & USB-C Port
    # ------------------------------------------------------------------
    s11 = deck.new_slide(notes="Slide 11: Horizontal pan across recessed anodized USB-C collar and copper sink.")
    _pic(s11, renders["macro_impeller_louver"], -5.5, 1.7, 4.8, 3.6, "!!aerocore_macro")
    _pic(s11, renders["side_profile_port"], 1.2, 1.65, 7.4, 5.55, "!!aerocore_side")
    add_header(s11, "10 / CONTINUOUS PAN", "Single-cable USB-C PD + Thread bridge", x=8.6, y=2.15, w=4.1, size=29)
    _labeled_rect(s11, "!!rf_badge", 8.6, 4.15, 3.85, 1.35, DARK_CARD, text="Zero Bricks.\nUSB-C PD 15W Max", font_pt=16, border_rgb=CYAN)
    set_morph(s11, dur=1050)

    # ------------------------------------------------------------------
    # BEAT 12: Phone & Hub Dual Handoff (Side rotates into Hero Hub left, phone enters right)
    # ------------------------------------------------------------------
    s12 = deck.new_slide(notes="Slide 12: Side profile rotates into 3/4 Hero Hub on left while companion phone enters right.")
    _pic(s12, renders["side_profile_port"], -5.8, 1.9, 4.8, 3.6, "!!aerocore_side")
    _pic(s12, renders["hero_three_quarter"], 0.85, 1.95, 5.6, 4.2, "!!aerocore_hero")
    _labeled_rect(s12, "!!phone_shell", 8.05, 1.15, 3.05, 5.75, RGBColor(30, 34, 46), border_rgb=RGBColor(135, 148, 175), radius=0.14)
    _pic(s12, phone_ui, 8.22, 1.42, 2.71, 5.21, "!!phone_ui")
    add_header(s12, "11 / COMPANION HANDOFF", "Physical hub meets pocketsize glass", x=0.85, y=0.45, w=11.5, size=32)
    set_morph(s12, dur=1100)

    # ------------------------------------------------------------------
    # BEAT 13: Device To Fullscreen (App UI expands stage center, bezel clears out)
    # ------------------------------------------------------------------
    s13 = deck.new_slide(notes="Slide 13: Phone UI screen takes spotlight center-stage; device frame glides off right.")
    _pic(s13, renders["hero_three_quarter"], -4.5, 2.4, 3.2, 2.4, "!!aerocore_hero")
    _labeled_rect(s13, "!!phone_shell", 13.9, 1.15, 3.05, 5.75, RGBColor(30, 34, 46), radius=0.14)
    _pic(s13, phone_ui, 4.65, 0.92, 4.03, 6.15, "!!phone_ui")
    add_header(s13, "12 / DEVICE TO FULLSCREEN", "Unified acoustic telemetry canvas", x=0.75, y=2.55, w=3.6, size=27)
    _pic(s13, widget_png, 4.95, 3.88, 3.42, 1.76, "!!airflow_widget")
    set_morph(s13, dur=1100)

    # ------------------------------------------------------------------
    # BEAT 14: UI Element Extraction (Airflow widget extracts & enlarges right)
    # ------------------------------------------------------------------
    s14 = deck.new_slide(notes="Slide 14: Laminar flow card extracts out of companion UI for detailed inspection.")
    _pic(s14, phone_ui, 1.25, 1.45, 3.2, 5.2, "!!phone_ui")
    _pic(s14, widget_png, 5.15, 1.95, 7.35, 3.80, "!!airflow_widget")
    add_header(s14, "13 / UI ELEMENT EXTRACTION", "Micro-telemetry without clutter", x=0.85, y=0.45, w=11.6, size=32)
    deck.text(s14, 5.15, 5.95, 7.2, 0.65, "Phase cancellation tracks rotor RPM within ±2°.", size=18, color=muted_hex, name="extract_note_14")
    set_morph(s14, dur=1000)

    # ------------------------------------------------------------------
    # BEAT 15: UI Widget Hands Off to Data Comparison Chart (Number To Chart)
    # ------------------------------------------------------------------
    s15 = deck.new_slide(notes="Slide 15: Widget telemetry scales cleanly beside benchmark acoustic comparison chart.")
    _pic(s15, widget_png, 0.85, 2.25, 4.2, 2.17, "!!airflow_widget")
    _labeled_rect(s15, "!!perf_metric", 5.35, 1.55, 2.45, 0.65, ACCENT, text="21.4 dBA", font_pt=18, radius=0.22)
    _pic(s15, chart_png, 5.35, 2.38, 7.0, 3.65, "!!perf_chart")
    add_header(s15, "14 / BENCHMARK TELEMETRY", "Measured acoustic floor across classes (Demo)", x=0.85, y=0.42, w=11.6, size=31)
    set_morph(s15, dur=1050)

    # ------------------------------------------------------------------
    # BEAT 16: Chart To Metric (Extract Giant Headline Metric from Chart)
    # ------------------------------------------------------------------
    s16 = deck.new_slide(notes="Slide 16: 21.4 dBA metric expands into full-canvas hero number while chart steps back.")
    _labeled_rect(s16, "!!perf_metric", 1.85, 1.55, 9.6, 2.55, DARK_CARD, text="21.4 dBA   •   -41% Acoustic Energy", font_pt=38, border_rgb=CYAN, radius=0.16)
    _pic(s16, chart_png, 4.65, 4.48, 4.0, 2.08, "!!perf_chart")
    add_header(s16, "15 / CHART TO METRIC", "Engineered below ambient room noise", x=0.85, y=0.42, w=11.6, size=31, align="c")
    deck.text(s16, 1.2, 6.88, 10.9, 0.35, "Simulated comparison figures clearly labeled as demonstration data", size=11, color=muted_hex, align="c")
    set_morph(s16, dur=1100)

    # ------------------------------------------------------------------
    # BEAT 17: Fullscreen To Device (App UI docks cleanly back into smartphone beside hardware)
    # ------------------------------------------------------------------
    s17 = deck.new_slide(notes="Slide 17: Performance metric docks near phone & quadrant modules stage cleanly for Bento merge.")
    _pic(s17, renders["hero_three_quarter"], 1.35, 2.15, 4.8, 3.60, "!!aerocore_hero")
    _labeled_rect(s17, "!!phone_shell", 7.85, 1.48, 2.85, 5.38, RGBColor(30, 34, 46), border_rgb=RGBColor(135, 148, 175), radius=0.14)
    _pic(s17, phone_ui, 8.01, 1.73, 2.53, 4.87, "!!phone_ui")
    _labeled_rect(s17, "!!perf_metric", 5.65, 6.12, 2.0, 0.65, DARK_CARD, text="21.4 dBA", font_pt=14, border_rgb=CYAN)
    _labeled_rect(s17, "!!mod_acoustic", 0.35, 1.48, 2.15, 0.68, DARK_CARD, text="21.4 dBA", font_pt=13, border_rgb=CYAN)
    _labeled_rect(s17, "!!mod_laminar", 10.92, 1.48, 2.05, 0.68, DARK_CARD, text="48% Laminar", font_pt=13, border_rgb=ACCENT)
    _labeled_rect(s17, "!!mod_thermal", 0.35, 6.18, 2.15, 0.68, DARK_CARD, text="-4.8 °C", font_pt=13, border_rgb=GREEN)
    _labeled_rect(s17, "!!mod_rf", 10.92, 6.18, 2.05, 0.68, DARK_CARD, text="Thread 1.3", font_pt=13, border_rgb=CYAN)
    add_header(s17, "16 / FULLSCREEN TO DEVICE", "Seamless control across hub & mobile", x=0.85, y=0.38, w=11.6, size=30)
    set_morph(s17, dur=1050)

    # ------------------------------------------------------------------
    # BEAT 18: Bento Magnetic Merge (Quadrant modules snap into crisp 2x2 Bento + Hero Hub)
    # ------------------------------------------------------------------
    s18 = deck.new_slide(notes="Slide 18: Subsystems snap magnetically into a 2x2 Bento architecture overview.")
    _pic(s18, renders["hero_three_quarter"], 0.75, 1.85, 4.4, 3.3, "!!aerocore_hero")
    _labeled_rect(s18, "!!mod_acoustic", 5.55, 1.55, 3.35, 2.35, DARK_CARD, text="21.4 dBA\nZero-Whine Stator", font_pt=20, border_rgb=CYAN)
    _labeled_rect(s18, "!!mod_laminar", 9.15, 1.55, 3.35, 2.35, DARK_CARD, text="48% Laminar\nStepless Control", font_pt=20, border_rgb=ACCENT)
    _labeled_rect(s18, "!!mod_thermal", 5.55, 4.15, 3.35, 2.35, DARK_CARD, text="-4.8 °C Delta\nCopper Micro-Fin", font_pt=20, border_rgb=GREEN)
    _labeled_rect(s18, "!!mod_rf", 9.15, 4.15, 3.35, 2.35, DARK_CARD, text="Thread + BLE\nWeb & Mobile Ready", font_pt=20, border_rgb=CYAN)
    add_header(s18, "17 / BENTO MAGNETIC MERGE", "Every dimension at a glance", x=0.85, y=0.42, w=11.5, size=31)
    set_morph(s18, dur=1100)

    # ------------------------------------------------------------------
    # BEAT 19: Product Re-Center & Native 3D Orbit Stage
    # ------------------------------------------------------------------
    s19 = deck.new_slide(notes="Slide 19: AeroCore S1 returns to stage center (with live .glb 3D orbit injected in PowerPoint).")
    deck.glow(s19, 6.666, 3.8, 3.4, accent_hex, alpha=22, slot=1)
    _pic(s19, renders["hero_three_quarter"], 0.55, 5.25, 2.0, 1.50, "!!aerocore_hero")
    add_header(s19, "18 / UNIFIED FORM FACTOR", "128 mm machined titanium cylinder", x=0.85, y=0.45, w=11.6, size=32, align="c")
    deck.text(s19, 1.2, 6.82, 10.9, 0.35, "Includes Blender 4.5 procedural GLB 3D model on Windows PowerPoint", size=11, color=muted_hex, align="c")
    set_morph(s19, dur=1150)

    # ------------------------------------------------------------------
    # BEAT 20: Minimal Closing Statement (Hero recedes to refined emblem)
    # ------------------------------------------------------------------
    s20 = deck.new_slide(notes="Slide 20: Minimal closing frame — AeroCore S1 recedes above clean final mark.")
    _pic(s20, renders["hero_three_quarter"], 5.35, 1.15, 2.6, 1.95, "!!aerocore_hero")
    deck.text(s20, 1.5, 3.45, 10.3, 0.95, "AeroCore S1", size=56, bold=True, color=fg_hex, align="c", name="closing_title_20")
    deck.text(s20, 1.5, 4.48, 10.3, 0.6, "Calm precision. Engineered inside.", size=22, color=cyan_hex, align="c", name="closing_sub_20")
    set_morph(s20, dur=1050)
    _stagger_names(s20, 20, ["closing_title_20", "closing_sub_20"], base_delay=220, stagger=140, dur=500)

    raw_pptx = out_dir / "aerocore_s1_motion_showcase_raw.pptx"
    final_pptx = out_dir / "aerocore_s1_motion_showcase.pptx"
    deck.save(raw_pptx)

    models_3d = []
    if renders["glb"].is_file():
        models_3d.append(
            {
                "slide": len(deck.prs.slides) - 1,
                "path": str(renders["glb"]),
                "name": "!!aerocore_3d",
                "left_pt": 255.6,
                "top_pt": 111.6,
                "width_pt": 446.4,
                "height_pt": 334.8,
                "rx": 14.0,
                "ry": -24.0,
                "rz": 0.0,
            }
        )

    com_rep: dict[str, object] | None = None
    if use_com and is_powerpoint_available():
        com_rep = run_com_pipeline(
            raw_pptx,
            output_pptx_path=final_pptx,
            export_png_dir=out_dir / "renders" / "slides_png",
            export_mp4_path=out_dir / "renders" / "aerocore_s1_motion_showcase.mp4",
            default_slide_duration=2.1,
            use_timings=True,
            verify_slideshow=True,
            models_3d=models_3d if models_3d else None,
        )
    else:
        final_pptx.write_bytes(raw_pptx.read_bytes())

    cont = audit_continuity(final_pptx, profile="showcase", out_json=out_dir / "continuity_audit.json")
    qa = run_qa(
        final_pptx,
        out_dir=out_dir / "qa",
        png_dir=(out_dir / "renders" / "slides_png") if (out_dir / "renders" / "slides_png").is_dir() else None,
        mp4_path=(out_dir / "renders" / "aerocore_s1_motion_showcase.mp4") if (out_dir / "renders" / "renders").is_file() else (out_dir / "renders" / "aerocore_s1_motion_showcase.mp4") if (out_dir / "renders" / "aerocore_s1_motion_showcase.mp4").is_file() else None,
        export_com=False,
        export_clips=True,
        continuity_profile="showcase",
    )
    (out_dir / "manifest.json").write_text(
        json.dumps(
            {
                "deck_title": deck.deck_title,
                "logical_map": deck.logical_page_manifest(),
                "storyboard_beats": len(beats),
                "com_report": com_rep,
                "continuity": cont,
                "qa_status": qa["status"],
            },
            indent=2,
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    return {"pptx": str(final_pptx), "continuity": cont, "qa": qa, "com_report": com_rep}


def main() -> None:
    ap = argparse.ArgumentParser(description="Build 20-beat AeroCore S1 Motion Continuity Showcase.")
    ap.add_argument("--out-dir", type=Path, default=Path(__file__).resolve().parent)
    ap.add_argument("--no-com", action="store_true")
    ap.add_argument("--no-blender", action="store_true")
    args = ap.parse_args()
    res = build_showcase(args.out_dir.resolve(), use_com=not args.no_com, use_blender=not args.no_blender)
    c = res["continuity"]
    print(f"[Showcase] passed={c['passed']} metrics={c['metrics']} qa={res['qa']['status']}")
    if not c["passed"]:
        print("[Showcase Checks]", c["showcase_checks"])


if __name__ == "__main__":
    main()
