"""RELAY v3.3.1 Demo Suite: AeroCore S1 (6-slide review, 20-slide live/recorded) + Software UI demo."""
from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parent.parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

import numpy as np
from PIL import Image, ImageDraw, ImageFont
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from examples.motion_showcase.build_motion_showcase import (
    _ensure_blender_renders,
    _render_chart_card,
    _render_companion_ui,
    _render_widget_card,
)
from scripts import (
    CopyMode,
    DeckBuilder,
    MotionIntensity,
    MotionLevel,
    add_canvas_glide_chapter,
    add_optical_scan_slide,
    add_quiet_ambient_glow,
    add_specular_sheen,
    apply_relay_entrance,
    apply_type_relay,
    audit_continuity,
    verify_saved_relay_pptx,
)
from scripts.assembly import PLATES, add_assembly
from scripts.morph_engine import set_morph, set_slide_dwell
from scripts.powerpoint_com import is_powerpoint_available, run_com_pipeline
from scripts.strata_native import inject_scene3d
from scripts.theme_engine import get_theme


def _font(pt: int):
    for fp in ("C:/Windows/Fonts/segoeui.ttf", "C:/Windows/Fonts/msyh.ttc", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
        if Path(fp).is_file():
            try:
                return ImageFont.truetype(fp, pt)
            except Exception:
                pass
    return ImageFont.load_default()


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


def _add_12_to_17_relay_chapter(
    deck: DeckBuilder,
    *,
    hub_asset_fn,
    renders: dict[str, Path],
    phone_ui: Path,
    widget_png: Path,
    chart_clean_png: Path,
    is_standalone_6slide: bool,
    reduced_motion: bool,
) -> list[Any]:
    """Build the core 6-beat 12->17 RELAY eye-line chapter (used identically in 6-slide cut & 20-slide deck)."""
    th = deck.theme
    fg_hex = th.color("fg")
    muted_hex = th.color("fg_secondary")
    accent_hex = th.color("accent")
    cyan_hex = th.color("accent_2", "5AC8FA")

    DARK_CARD = RGBColor(20, 25, 38)
    ACCENT = RGBColor.from_string(accent_hex)
    CYAN = RGBColor.from_string(cyan_hex)
    GREEN = RGBColor(52, 211, 153)

    def hdr(sl, eyebrow: str, headline: str, x: float = 0.85, y: float = 0.42, w: float = 11.4, size: int = 31, align: str = "l"):
        deck.eyebrow(sl, eyebrow, y=y, x=x, w=w, align=align)
        hdr_h = 1.25 if w < 5.0 else 0.82
        deck.text(sl, x, y + 0.34, w, hdr_h, headline, size=size, bold=True, color=fg_hex, align=align)

    def phone(slide, x, y, w, h, *, widget=True):
        _pic(slide, phone_ui, x, y, w, h, "!!phone_ui")
        if widget:
            _pic(slide, widget_png, x + w * 32 / 540, y + h * 490 / 960,
                 w * 476 / 540, h * 246 / 960, "!!airflow_widget")

    created = []

    # Beat 12: Hub + Companion Phone (Phone UI card anchor sits inside right phone mockup)
    s12 = deck.new_slide(notes="Logical 12: AeroCore S1 hub left, phone UI anchored cleanly inside bezel on right.")
    add_quiet_ambient_glow(deck, s12, 9.5, 4.0, 4.2, accent_hex, alpha=14, reduced_motion=reduced_motion)
    hub_asset_fn(s12)
    _labeled_rect(s12, "!!phone_shell", 8.05, 1.15, 3.05, 5.75, RGBColor(30, 34, 46), border_rgb=RGBColor(135, 148, 175), radius=0.14)
    phone(s12, 8.16, 1.50, 2.83, 5.03)
    hdr(s12, "11 / COMPANION HANDOFF", "Control from your phone", x=0.85, y=0.45, w=11.5, size=32)
    if not is_standalone_6slide:
        if reduced_motion:
            deck.set_transition(s12, kind="fade", dur=320)
        else:
            set_morph(s12, dur=1180)
    created.append(s12)

    # Beat 13 (~800ms): Phone UI expands cleanly center-stage; bezel recedes quietly (zero sideways shell fling)
    s13 = deck.new_slide(notes="Logical 13: Phone UI screen expands center-stage while outer shell fades cleanly in place.")
    add_quiet_ambient_glow(deck, s13, 6.66, 3.8, 4.6, cyan_hex, alpha=14, reduced_motion=reduced_motion)
    phone(s13, 4.93, 0.68, 3.46, 6.15)
    hdr(s13, "12 / DEVICE TO WORKSPACE", "Airflow at a glance", x=0.75, y=2.55, w=3.6, size=27)
    if not reduced_motion:
        set_morph(s13, dur=800, option="byObject")
    else:
        deck.set_transition(s13, kind="fade", dur=320)
    created.append(s13)

    # Beat 14 (~650ms): Airflow card lifts laterally from phone slot; phone and widget are independent on all three pages
    s14 = deck.new_slide(notes="Logical 14: Airflow widget lifts laterally from its phone slot; neighbor callout follows.")
    add_quiet_ambient_glow(deck, s14, 8.8, 3.9, 4.4, cyan_hex, alpha=14, reduced_motion=reduced_motion)
    phone(s14, 1.32, 1.76, 2.92, 5.19, widget=False)
    _pic(s14, widget_png, 6.15, 2.35, 5.10, 2.63, "!!airflow_widget")
    add_specular_sheen(s14, (6.15, 2.35, 5.10, 2.63), alpha=16, enabled=not reduced_motion, name="!!glow_sheen_14")
    hdr(s14, "13 / UI ELEMENT EXTRACTION", "Inside quiet mode", x=0.85, y=0.45, w=11.6, size=31)
    note14 = deck.text(s14, 6.15, 5.22, 5.4, 0.65, "The controller adjusts blade speed as the load changes.", size=18, color=muted_hex, name="extract_note_14")
    if not reduced_motion:
        set_morph(s14, dur=650, option="byObject")
        apply_relay_entrance(s14, [note14.shape_id], slide_index=14, delay_ms=40, dur_ms=420, distance_px=16, mode="preserve")
    else:
        deck.set_transition(s14, kind="fade", dur=320)
    created.append(s14)

    # Beat 15 (~750ms): Horizontal Canvas Glide to benchmark chart; editable 21.4 dBA owns bar #3 tip cleanly
    s15 = deck.new_slide(notes="Logical 15: Card glides horizontally left to chart; editable 21.4 dBA owns bar #3 tip.")
    add_quiet_ambient_glow(deck, s15, 9.2, 4.0, 4.6, accent_hex, alpha=14, reduced_motion=reduced_motion)
    _pic(s15, widget_png, 0.72, 2.25, 4.45, 2.30, "!!airflow_widget")
    _pic(s15, chart_clean_png, 5.42, 2.32, 7.00, 3.65, "!!perf_chart")
    # Bar #3 tip: x = 5.42 + (357/920)*7.0 = 8.14", y = 2.32 + (366/480)*3.65 = 5.10"
    deck.text(s15, 8.15, 4.98, 2.05, 0.48, "21.4 dBA", size=19, bold=True, color="F5F8FF", align="l", name="!!perf_metric")
    hdr(s15, "14 / BENCHMARK TELEMETRY", "Sound levels at one meter", x=0.85, y=0.42, w=11.6, size=31)
    if not reduced_motion:
        set_morph(s15, dur=750, option="byObject")
    else:
        deck.set_transition(s15, kind="fade", dur=320)
    created.append(s15)

    # Beat 16 (~950ms): Editable Type Relay lifts "21.4 dBA" intact; sub-copy in separate staggered box
    s16 = deck.new_slide(notes="Logical 16: Editable 21.4 dBA expands intact into headline; secondary copy in separate box.")
    add_quiet_ambient_glow(deck, s16, 6.66, 3.1, 5.0, cyan_hex, alpha=16, reduced_motion=reduced_motion)
    deck.text(s16, 1.85, 1.75, 9.60, 1.45, "21.4 dBA", size=72, bold=True, color=cyan_hex, align="c", name="!!perf_metric")
    sub16 = deck.text(
        s16, 1.85, 3.28, 9.60, 0.62, "14.8 dBA below the conventional fan",
        size=24, bold=True, color=fg_hex, align="c", name="slide16_sub_copy",
    )
    _pic(s16, chart_clean_png, 4.65, 4.48, 4.00, 2.08, "!!perf_chart")
    hdr(s16, "15 / CHART TO METRIC", "Quiet mode at one meter", x=0.85, y=0.42, w=11.6, size=31, align="c")
    deck.text(s16, 1.2, 6.88, 10.9, 0.35, "Simulated sound levels at 1 m · Demo data", size=11, color=muted_hex, align="c")
    if not reduced_motion:
        # Word matching also pairs words in unrelated captions across the slide.
        apply_type_relay(s15, s16, preferred_option="byObject", dur_ms=950)
        apply_relay_entrance(s16, [sub16.shape_id], slide_index=16, delay_ms=45, dur_ms=460, distance_px=16, mode="preserve")
    else:
        deck.set_transition(s16, kind="fade", dur=320)
    created.append(s16)

    # Beat 17 (~620ms): Single primary "21.4 dBA" readout settles on summary card; other modules hold distinct KPIs
    s17 = deck.new_slide(notes="Logical 17: Sole primary 21.4 dBA readout docks in summary; siblings carry distinct specs.")
    add_quiet_ambient_glow(deck, s17, 3.7, 3.9, 4.2, cyan_hex, alpha=14, reduced_motion=reduced_motion)
    _pic(s17, renders["hero_three_quarter"], 0.15, 2.11, 5.10, 3.825, "!!aerocore_hero")
    _labeled_rect(s17, "!!phone_shell", 7.85, 1.48, 2.85, 5.38, RGBColor(30, 34, 46), border_rgb=RGBColor(135, 148, 175), radius=0.14)
    phone(s17, 7.97, 1.78, 2.60, 4.62)
    # Sole primary numeric acoustic readout
    _labeled_rect(s17, "!!perf_metric", 5.55, 1.48, 2.05, 0.72, DARK_CARD, text="21.4 dBA", font_pt=16, border_rgb=CYAN)
    # Non-duplicate sibling modules
    m_lam = _labeled_rect(s17, "!!mod_laminar", 10.92, 1.48, 2.05, 0.68, DARK_CARD, text="48% Laminar", font_pt=13, border_rgb=ACCENT)
    m_thm = _labeled_rect(s17, "!!mod_thermal", 5.55, 6.18, 2.05, 0.68, DARK_CARD, text="-4.8 °C Delta", font_pt=13, border_rgb=GREEN)
    m_rf = _labeled_rect(s17, "!!mod_rf", 10.92, 6.18, 2.05, 0.68, DARK_CARD, text="Thread 1.3", font_pt=13, border_rgb=CYAN)
    hdr(s17, "16 / FULLSCREEN TO DEVICE", "Control on the hub and phone", x=0.85, y=0.38, w=11.6, size=30)
    if not reduced_motion:
        set_morph(s17, dur=620, option="byObject")
        apply_relay_entrance(
            s17, [m_lam.shape_id, m_thm.shape_id, m_rf.shape_id],
            slide_index=17, delay_ms=40, dur_ms=440, distance_px=14, stagger_ms=45, scale_cue=0.98, mode="preserve",
        )
    else:
        deck.set_transition(s17, kind="fade", dur=320)
    created.append(s17)
    return created


def build_aerocore_6slide_cut(out_dir: Path, *, reduced_motion: bool = False) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    renders = _ensure_blender_renders(out_dir / "assets" / "blender", None)
    ui_dir = out_dir / "assets" / "ui"
    phone_ui = _render_companion_ui(ui_dir / "relay_app.png", relay=True)
    widget_png = _render_widget_card(ui_dir / "relay_flow.png", relay=True)
    chart_clean_png = _render_chart_card(ui_dir / "acoustic_chart_clean.png", omit_bar_indices=(2,))

    deck = DeckBuilder(
        "AeroCore S1 — RELAY 6-Slide Chapter (12->17)",
        theme="keynote_dark",
        copy_mode=CopyMode.PRODUCT_LAUNCH,
        motion_level=MotionLevel.HERO_LAUNCH,
        motion_intensity=MotionIntensity.SHOWCASE,
        allow_bridge_slides=False,
        reduced_motion=reduced_motion,
        cache_dir=out_dir / ".cache",
    )
    _add_12_to_17_relay_chapter(
        deck,
        hub_asset_fn=lambda sl: add_assembly(sl, "hub", center=(3.55, 4.12), width=6.35),
        renders=renders,
        phone_ui=phone_ui,
        widget_png=widget_png,
        chart_clean_png=chart_clean_png,
        is_standalone_6slide=True,
        reduced_motion=reduced_motion,
    )
    dest = out_dir / ("aerocore_s1_6slide_relay_reduced.pptx" if reduced_motion else "aerocore_s1_6slide_relay_live.pptx")
    deck.save(dest)
    return dest


def build_aerocore_20slide_relay(
    out_dir: Path,
    *,
    recorded: bool = False,
    use_blender: bool = False,
    reduced_motion: bool = False,
) -> Path:
    """Build full 20-slide AeroCore S1 RELAY deck (live or recorded) with native transitions."""
    out_dir.mkdir(parents=True, exist_ok=True)
    blender_exe = Path(r"C:\Program Files\Blender Foundation\Blender 4.5\blender.exe") if use_blender else None
    renders = _ensure_blender_renders(out_dir / "assets" / "blender", blender_exe)
    ui_dir = out_dir / "assets" / "ui"
    phone_ui = _render_companion_ui(ui_dir / "relay_app.png", relay=True)
    widget_png = _render_widget_card(ui_dir / "relay_flow.png", relay=True)
    chart_clean_png = _render_chart_card(ui_dir / "acoustic_chart_clean.png", omit_bar_indices=(2,))

    # Use the actual assembly plate so the window can reveal the same board in the stack.
    pcb_bright = PLATES / "plate_board.png"
    pcb_dim_path = ui_dir / "pcb_m1_chip_dim.png"
    with Image.open(pcb_bright) as im:
        im.convert("RGB").point(lambda value: value * 0.30).save(pcb_dim_path)

    th = get_theme("keynote_dark")
    fg_hex = th.color("fg")
    muted_hex = th.color("fg_secondary")
    accent_hex = th.color("accent")
    cyan_hex = th.color("accent_2", "5AC8FA")
    DARK_CARD = RGBColor(20, 25, 38)
    ACCENT = RGBColor.from_string(accent_hex)
    CYAN = RGBColor.from_string(cyan_hex)
    GREEN = RGBColor(52, 211, 153)

    deck = DeckBuilder(
        f"AeroCore S1 — RELAY {'Recorded' if recorded else 'Live'} (20 Beats)",
        theme="keynote_dark",
        copy_mode=CopyMode.PRODUCT_LAUNCH,
        motion_level=MotionLevel.HERO_LAUNCH,
        motion_intensity=MotionIntensity.SHOWCASE,
        allow_bridge_slides=False,
        reduced_motion=reduced_motion,
        cache_dir=out_dir / ".cache",
    )

    def add_header(sl, eyebrow: str, headline: str, x: float = 0.85, y: float = 0.55, w: float = 11.4, size: int = 34, align: str = "l"):
        deck.eyebrow(sl, eyebrow, y=y, x=x, w=w, align=align)
        hdr_h = 1.35 if w < 5.2 else 0.88
        deck.text(sl, x, y + 0.34, w, hdr_h, headline, size=size, bold=True, color=fg_hex, align=align)

    def add_spec_card(sl, title: str, body: str, x: float, y: float, w: float, h: float, name: str):
        sp = deck.rect(sl, x, y, w, h, fill=th.gradient("card_grad"), line=th.color("border"), radius=0.16, name=name)
        deck.text(sl, x + 0.24, y + 0.20, w - 0.48, 0.36, title, size=17, bold=True, color=fg_hex)
        deck.text(sl, x + 0.24, y + 0.62, w - 0.48, h - 0.72, body, size=13, color=muted_hex, spacing=1.25)
        return sp

    def m(sl, dur: int, *, opt: str = "byObject"):
        if reduced_motion:
            deck.set_transition(sl, kind="fade", dur=min(350, dur))
        else:
            set_morph(sl, dur=dur, option=opt)

    # Beats 1-3: Debut, Acoustic Architecture, OLED Tactile Dial (varied timing 720..1240ms)
    s01 = deck.new_slide(notes="Slide 01: AeroCore S1 debut.")
    add_quiet_ambient_glow(deck, s01, 6.66, 4.25, 4.4, accent_hex, alpha=18, reduced_motion=reduced_motion)
    _pic(s01, renders["hero_three_quarter"], 3.15, 1.55, 7.0, 5.25, "!!aerocore_hero")
    deck.eyebrow(s01, "AEROCORE S1  •  PRECISION DESKTOP AIRFLOW", y=0.52, x=1.2, w=10.9, align="c")
    h01 = deck.text(s01, 1.2, 0.88, 10.9, 0.75, "AeroCore S1", size=42, bold=True, color=fg_hex, align="c", name="hero_headline_01")
    deck.text(s01, 1.2, 6.95, 10.9, 0.32, "Demo telemetry & industrial renders", size=11, color=muted_hex, align="c")
    if recorded and not reduced_motion:
        apply_relay_entrance(s01, [h01.shape_id], slide_index=1, delay_ms=50, dur_ms=480, distance_px=16, mode="replace")

    s02 = deck.new_slide(notes="Slide 02: Chassis glides left; spec cards stagger right.")
    add_quiet_ambient_glow(deck, s02, 3.4, 3.9, 3.4, cyan_hex, alpha=16, reduced_motion=reduced_motion)
    _pic(s02, renders["hero_three_quarter"], 0.65, 1.85, 5.6, 4.2, "!!aerocore_hero")
    add_header(s02, "01 / ACOUSTIC ARCHITECTURE", "21.4 dBA in quiet mode", x=6.7, y=0.95, w=5.8, size=34)
    c02a = add_spec_card(s02, "Dual-Chamber Stator", "9-blade swept carbon impeller tuned below whisper threshold.", 6.7, 2.45, 5.6, 1.55, "spec_acoustics_02")
    c02b = add_spec_card(s02, "CNC Titanium Collar", "Single-billet upper ring seals acoustic resonance.", 6.7, 4.22, 5.6, 1.55, "spec_chassis_02")
    m(s02, 740)
    if recorded and not reduced_motion:
        apply_relay_entrance(s02, [c02a.shape_id, c02b.shape_id], slide_index=2, delay_ms=40, dur_ms=440, distance_px=14, mode="preserve")

    s03 = deck.new_slide(notes="Slide 03: Push into knurled control dial & OLED face.")
    _pic(s03, renders["hero_three_quarter"], 8.65, 4.88, 2.85, 2.14, "!!aerocore_hero")
    _pic(s03, renders["top_control_closeup"], 1.05, 1.15, 7.2, 5.4, "!!oled_face")
    add_header(s03, "02 / TACTILE CONTROL", "Knurled dial. OLED display.", x=8.65, y=2.1, w=4.0, size=29)
    deck.text(s03, 8.65, 3.8, 4.0, 1.6, "Rotate for stepless airflow.\nTap glass to cycle Studio profiles.", size=17, color=muted_hex)
    m(s03, 1240)

    # Beat 4-8: Break 4->9 choreography cluster with distinct Silicon lateral handoff + Optical Scan
    s04 = deck.new_slide(notes="Slide 04: OLED surface fills center; 4 subsystem anchors seed cleanly.")
    _pic(s04, renders["top_control_closeup"], 2.9, 0.72, 7.53, 5.65, "!!oled_face")
    deck.eyebrow(s04, "03 / LIVE TELEMETRY SURFACE", y=0.38, x=0.9, w=11.5, align="c")
    _labeled_rect(s04, "!!mod_acoustic", 5.45, 2.75, 2.4, 0.88, DARK_CARD, text="21.4 dBA", font_pt=14, border_rgb=CYAN)
    _labeled_rect(s04, "!!mod_laminar", 5.45, 2.75, 2.4, 0.88, DARK_CARD, text="48% Flow", font_pt=14, border_rgb=ACCENT)
    _labeled_rect(s04, "!!mod_thermal", 5.45, 2.75, 2.4, 0.88, DARK_CARD, text="-4.8 °C", font_pt=14, border_rgb=GREEN)
    _labeled_rect(s04, "!!mod_rf", 5.45, 2.75, 2.4, 0.88, DARK_CARD, text="Thread / BLE", font_pt=14, border_rgb=CYAN)
    oled_sp = [sp for sp in s04.shapes if sp.name == "!!oled_face"][0]
    s04.shapes._spTree.remove(oled_sp._element)
    s04.shapes._spTree.append(oled_sp._element)
    m(s04, 880)

    s05 = deck.new_slide(notes="Slide 05: Radial subsystem split around compact OLED core.")
    _labeled_rect(s05, "!!mod_acoustic", 1.15, 1.35, 3.25, 1.45, DARK_CARD, text="Acoustics\n21.4 dBA Floor", font_pt=16, border_rgb=CYAN)
    _labeled_rect(s05, "!!mod_laminar", 8.93, 1.35, 3.25, 1.45, DARK_CARD, text="Laminar Matrix\n48% Stepped Flow", font_pt=16, border_rgb=ACCENT)
    _labeled_rect(s05, "!!mod_thermal", 1.15, 4.75, 3.25, 1.45, DARK_CARD, text="Copper Sink\n-4.8 °C Drift", font_pt=16, border_rgb=GREEN)
    _labeled_rect(s05, "!!mod_rf", 8.93, 4.75, 3.25, 1.45, DARK_CARD, text="Radio Link\nThread / BLE 5.4", font_pt=16, border_rgb=CYAN)
    _pic(s05, renders["top_control_closeup"], 5.15, 2.65, 3.03, 2.27, "!!oled_face")
    add_header(s05, "04 / RADIAL SUBSYSTEM SPLIT", "Four closed-loop control domains", x=0.85, y=0.38, w=11.6, size=30, align="c")
    m(s05, 1180)

    # Beat 6 & 7: M1 Silicon continuity + Optical Scan across PCB core!
    s06 = deck.new_slide(notes="Slide 06: M1 custom PCB glides left as subsystems dock; Optical Scan starts on power loop.")
    add_optical_scan_slide(
        s06, pcb_dim_path, base_box=(0.65, 1.6, 7.35, 4.41), top_image=pcb_bright,
        base_crop=(0.16, 0.30, 0.68, 0.544),
        scan_box=(1.18, 2.27, 2.5, 2.5), actor="pcb_scan", geometry="ellipse",
        callout=(1.18, 5.42, 2.7, 0.4, "FOC Phase Loop"), deck=deck,
    )
    # Keep the dial visible as the board opens up beside it.
    _pic(s06, renders["top_control_closeup"], 8.35, 5.10, 2.25, 1.6875, "!!oled_face")
    add_header(s06, "05 / SILICON CORE", "Inside AeroCore M1", x=8.35, y=2.25, w=4.3, size=30)
    deck.text(s06, 8.35, 3.7, 4.3, 1.2, "The motor controller regulates the current through each winding.", size=16, color=muted_hex)
    m(s06, 680)

    s07 = deck.new_slide(notes="Slide 07: Optical Scan glides across M1 die to MEMS acoustic DSP bridge.")
    add_optical_scan_slide(
        s07, pcb_dim_path, base_box=(0.65, 1.6, 7.35, 4.41), top_image=pcb_bright,
        base_crop=(0.16, 0.30, 0.68, 0.544),
        scan_box=(4.85, 2.65, 2.5, 2.5), actor="pcb_scan", geometry="ellipse",
        callout=(4.85, 5.47, 2.5, 0.4, "200 Hz MEMS DSP"), deck=deck,
    )
    add_header(s07, "06 / SENSOR TELEMETRY", "Sound feedback", x=8.35, y=2.25, w=4.3, size=30)
    deck.text(s07, 8.35, 3.7, 4.3, 1.2, "The signal processor feeds acoustic measurements back to the controller.", size=16, color=muted_hex)
    m(s07, 940)

    # Beat 8-11: Assembly integration, 6-layer explode, rotor closeup, enclosure reassembly
    s08 = deck.new_slide(notes="Slide 08: Unified machined titanium assembly.")
    add_assembly(s08, "hub", center=(6.67, 4.25), width=7.35)
    add_header(s08, "07 / INTEGRATION", "Every subsystem inside 128 mm", y=0.45, size=32, align="c")
    m(s08, 1280)

    s09 = deck.new_slide(notes="Slide 09: Exploded six-layer internal stack.")
    add_quiet_ambient_glow(deck, s09, 7.1, 3.8, 5.0, "32567D", alpha=18, reduced_motion=reduced_motion)
    add_assembly(s09, "hub", "exploded")
    add_header(s09, "08 / ASSEMBLY", "Six layers, one axis", y=0.6, w=7.4, size=34)
    deck.text(s09, 8.1, 5.45, 4.5, 0.95, "Base  /  PCB  /  Copper core\nImpeller  /  Grille  /  Dial", size=17, color=cyan_hex, align="r", spacing=1.35)
    m(s09, 1450)

    s10 = deck.new_slide(notes="Slide 10: Nine-blade rotor focus.")
    add_quiet_ambient_glow(deck, s10, 8.9, 3.8, 5.0, "32567D", alpha=18, reduced_motion=reduced_motion)
    add_assembly(s10, "hub", "focus", center=(8.95, 4.58), width=11.4)
    add_header(s10, "09 / IMPELLER", "Nine blades", y=2.45, w=4.3, size=34)
    deck.text(s10, 0.86, 4.12, 3.85, 1.0, "Blade pitch tapers smoothly from hub to tip.", size=17, color=muted_hex)
    m(s10, 1120)

    s11 = deck.new_slide(notes="Slide 11: Enclosure reassembly around rotor.")
    add_quiet_ambient_glow(deck, s11, 4.1, 3.8, 5.0, "32567D", alpha=18, reduced_motion=reduced_motion)
    add_assembly(s11, "hub", center=(4.15, 3.96), width=7.95)
    add_header(s11, "10 / ENCLOSURE", "56 side acoustic vents", x=8.2, y=2.55, w=4.65, size=30)
    deck.text(s11, 8.22, 3.97, 4.3, 1.1, "Machined grille exhausts laminar airflow laterally.", size=17, color=muted_hex)
    m(s11, 1340)

    # Beats 12-17: Exact verified RELAY chapter
    _add_12_to_17_relay_chapter(
        deck,
        hub_asset_fn=lambda sl: add_assembly(sl, "hub", center=(3.55, 4.12), width=6.35),
        renders=renders,
        phone_ui=phone_ui,
        widget_png=widget_png,
        chart_clean_png=chart_clean_png,
        is_standalone_6slide=False,
        reduced_motion=reduced_motion,
    )

    # The moving crop becomes the actual inner layer. Avoid a second copy
    # behind the assembled product and keep the same actor through all poses.
    for page in list(deck.prs.slides)[7:12]:
        for shape in page.shapes:
            if shape.name == "!!hub::board":
                shape.name = "!!pcb_scan::scan_win"

    # Beat 18: Bento summary merge (2x2 clean grid + hero hub left, carrying !!aerocore_hero into 19)
    s18 = deck.new_slide(notes="Slide 18: Bento 2x2 summary grid.")
    add_quiet_ambient_glow(deck, s18, 2.87, 4.0, 3.65, accent_hex, alpha=16, reduced_motion=reduced_motion)
    _pic(s18, renders["hero_three_quarter"], 0.10, 2.14, 5.30, 3.975, "!!aerocore_hero")
    _labeled_rect(s18, "!!perf_metric", 5.55, 1.55, 3.35, 2.35, DARK_CARD, text="21.4 dBA\nAcoustic Floor", font_pt=20, border_rgb=CYAN)
    _labeled_rect(s18, "!!mod_laminar", 9.15, 1.55, 3.35, 2.35, DARK_CARD, text="48% Laminar\nStepless Control", font_pt=20, border_rgb=ACCENT)
    _labeled_rect(s18, "!!mod_thermal", 5.55, 4.15, 3.35, 2.35, DARK_CARD, text="-4.8 °C Delta\nCopper Micro-Fin", font_pt=20, border_rgb=GREEN)
    _labeled_rect(s18, "!!mod_rf", 9.15, 4.15, 3.35, 2.35, DARK_CARD, text="Thread + BLE\nWeb & Mobile Sync", font_pt=20, border_rgb=CYAN)
    add_header(s18, "17 / BENTO SUMMARY", "Every subsystem at a glance", x=0.85, y=0.42, w=11.5, size=31)
    m(s18, 920)

    # Beat 19 & 20: Orbit focus -> STRATA verified native <a:scene3d> continuous spatial turn (same sha1, fixed bounds, z=0!)
    s19 = deck.new_slide(notes="Slide 19: STRATA native 3D scene front pose.")
    add_quiet_ambient_glow(deck, s19, 6.66, 3.9, 4.2, accent_hex, alpha=18, reduced_motion=reduced_motion)
    p19 = _pic(s19, renders["hero_three_quarter"], 3.15, 1.55, 7.0, 5.25, "!!aerocore_hero")
    if not reduced_motion:
        inject_scene3d(p19, yaw_deg=0.0, pitch_deg=0.0)
    add_header(s19, "18 / SPATIAL FORM", "128 mm machined titanium", y=0.45, size=32, align="c")
    m(s19, 860)

    s20 = deck.new_slide(notes="Slide 20: STRATA native <a:scene3d> continuous perspective turn + closing headline.")
    add_quiet_ambient_glow(deck, s20, 6.66, 3.9, 4.2, cyan_hex, alpha=18, reduced_motion=reduced_motion)
    p20 = _pic(s20, renders["hero_three_quarter"], 3.15, 1.55, 7.0, 5.25, "!!aerocore_hero")
    if not reduced_motion:
        inject_scene3d(p20, yaw_deg=26.0, pitch_deg=8.0)
    deck.text(s20, 0.85, 0.52, 11.6, 0.85, "AeroCore S1  •  Quiet by design.", size=36, bold=True, color=fg_hex, align="c", name="closing_title_20")
    m(s20, 1680)

    if recorded:
        # Recorded edition assigns clean reading holds without touching the live edition
        dwells = [2200] + [1800 if idx in (13, 14, 15, 16) else 2000 for idx in range(2, 20)] + [2600]
        # Keep the dial handoff on a clean export boundary in desktop PowerPoint.
        # Transfer reading time to the close-up without changing the total hold.
        dwells[2:4] = [1600, 2400]
        for slide, ms in zip(deck.prs.slides, dwells):
            set_slide_dwell(slide, ms)

    tag = ("reduced_" if reduced_motion else "") + ("recorded" if recorded else "live")
    dest = out_dir / f"aerocore_s1_relay_{tag}.pptx"
    deck.save(dest)
    return dest


def build_software_ui_relay_demo(out_dir: Path, *, reduced_motion: bool = False) -> Path:
    """Self-contained 5-slide Software UI RELAY walkthrough sharing zero AeroCore assets."""
    out_dir.mkdir(parents=True, exist_ok=True)
    ui_assets = out_dir / "software_ui_assets"
    ui_assets.mkdir(parents=True, exist_ok=True)

    # Render crisp self-contained Relay Studio console screenshot + dimmed base
    w, h = 1920, 1080
    bright = Image.new("RGB", (w, h), (13, 16, 25))
    d = ImageDraw.Draw(bright)
    d.rounded_rectangle([40, 40, 390, 1040], radius=24, fill=(21, 26, 40), outline=(58, 76, 112), width=2)
    d.text((76, 82), "Relay Console", fill=(244, 247, 252), font=_font(34))
    for i, nav in enumerate(("Workspace", "Live Telemetry", "OTA Rollout", "Audit Logs")):
        y0 = 175 + i * 74
        if i == 1:
            d.rounded_rectangle([62, y0, 368, y0 + 54], radius=12, fill=(38, 98, 162))
        d.text((88, y0 + 12), nav, fill=(228, 236, 250), font=_font(22))
    d.rounded_rectangle([425, 40, 1880, 500], radius=26, fill=(20, 25, 38), outline=(66, 88, 130), width=2)
    d.text((466, 78), "P99 Frame Latency Across Clusters", fill=(240, 245, 255), font=_font(32))
    pts = [(470 + i * 64, 395 - int(170 * (0.45 + 0.45 * np.sin(i * 0.48)))) for i in range(21)]
    d.line(pts, fill=(90, 200, 250), width=5)
    for px, py in pts[::3]:
        d.ellipse([px - 7, py - 7, px + 7, py + 7], fill=(255, 224, 90))
    for i, (ttl, kpi, col) in enumerate([("Cluster Latency", "14.2 ms", (90, 200, 250)), ("Dropped Frames", "0.02%", (52, 211, 153)), ("Active Nodes", "128", (168, 148, 255))]):
        x0 = 425 + i * 494
        d.rounded_rectangle([x0, 535, x0 + 468, 1040], radius=24, fill=(21, 27, 42), outline=(62, 82, 120), width=2)
        d.text((x0 + 36, 578), ttl, fill=(172, 186, 212), font=_font(22))
        if i:  # Latency moves out of the UI as one native text object.
            d.text((x0 + 36, 642), kpi, fill=col, font=_font(54))
    bright_p = ui_assets / "console_bright.png"
    bright.save(bright_p, "PNG")
    dim_p = ui_assets / "console_dim.png"
    Image.fromarray((np.asarray(bright, dtype=np.float32) * 0.28).astype(np.uint8), mode="RGB").save(dim_p, "PNG")

    deck = DeckBuilder(
        "Relay Console — Software Walkthrough",
        theme="wwdc_developer",
        allow_bridge_slides=False,
        reduced_motion=reduced_motion,
        cache_dir=out_dir / ".cache",
    )
    # 1. Optical Scan Start (waveform region)
    s1 = deck.new_slide(notes="Software 1: Optical Scan focuses P99 frame waveform.")
    add_optical_scan_slide(
        s1, dim_p, top_image=bright_p, scan_box=(3.2, 0.85, 3.8, 3.8), actor="soft_scan",
        geometry="ellipse", callout=(7.28, 1.12, 3.8, 0.42, "P99 Waveform"), deck=deck,
    )
    # 2. Optical Scan Glide to Latency KPI
    s2 = deck.new_slide(notes="Software 2: Scan glides cleanly to Cluster Latency card.")
    add_optical_scan_slide(
        s2, dim_p, top_image=bright_p, scan_box=(2.74, 3.43, 3.8, 3.8), actor="soft_scan",
        geometry="ellipse", callout=(3.1, 3.05, 3.8, 0.42, "Cluster latency"), deck=deck,
    )
    if not reduced_motion:
        set_morph(s2, dur=820, option="byObject")
    else:
        deck.set_transition(s2, kind="fade", dur=320)

    # 3-4. Canvas Glide Chapter across shared UI canvas -> level rest (Morph cleanly from s2)
    glides = add_canvas_glide_chapter(
        deck, bright_p,
        [
            {"focus": (0.432, 0.65), "zoom": 1.54, "tilt_deg": 2.8, "eyebrow": "UI GLIDE 01", "title": "Cluster Diagnostics", "caption": "Latency and dropped frames across the fleet", "duration_ms": 740},
            {"focus": (0.602, 0.68), "zoom": 1.25, "tilt_deg": 0.0, "at_rest": True, "eyebrow": "UI GLIDE 02", "title": "Fleet health", "caption": "128 active nodes · 0.02% dropped frames", "duration_ms": 920},
        ],
        actor="soft_glide", reduced_motion=reduced_motion,
    )
    # Expand the actual scan picture. A hidden seed behind an opaque canvas
    # would make the structural match invisible in PowerPoint.
    for slide in glides:
        slide.shapes[0].name = "!!soft_scan::scan_win"
    if not reduced_motion:
        set_morph(glides[0], dur=780, option="byObject")
    else:
        deck.set_transition(glides[0], kind="fade", dur=320)
    # Project the same editable readout into the source card through crop and tilt.
    from scripts.audit_structure import flatten_slide_shapes
    from scripts.relay_engine import resolve_anchor_to_slide

    for page in (s1, s2, *glides):
        canvas = flatten_slide_shapes(page)[0]
        pt = resolve_anchor_to_slide(canvas, (659 / w, 688 / h))
        scale = canvas.w / (deck.sw * canvas.crop_w)
        label = deck.text(page, pt["x"] - 1.49 * scale, pt["y"] - 0.29 * scale, 2.98 * scale, 0.58 * scale,
                          "14.2 ms", size=round(26 * scale), bold=True, color="50829C" if page is s1 else "5AC8FA",
                          align="c", anchor="m", name="!!soft_kpi")
        label.rotation = canvas.rotation_deg

    # 5. Editable Type Relay headline promotion (shared numeric readout + separate staggered sub-copy)
    s5 = deck.new_slide(notes="Software 5: Editable Type Relay headline promotion.")
    deck.eyebrow(s5, "P99 FRAME LATENCY  /  DEMO DATA", y=1.35, x=1.5, w=10.3, align="c")
    deck.text(s5, 1.5, 2.35, 10.3, 1.5, "14.2 ms", size=68, bold=True, color=deck.theme.color("accent"), align="c", name="!!soft_kpi")
    sub5 = deck.text(s5, 1.5, 4.15, 10.3, 0.75, "99% of frames arrived within 14.2 milliseconds", size=22, color=deck.theme.color("fg_secondary"), align="c", name="soft_sub_5")
    if not reduced_motion:
        apply_type_relay(deck.prs.slides[-2], s5, preferred_option="byWord", dur_ms=660)
        apply_relay_entrance(s5, [sub5.shape_id], slide_index=5, delay_ms=45, dur_ms=440, distance_px=16, mode="preserve")
    else:
        deck.set_transition(s5, kind="fade", dur=320)

    dest = out_dir / ("software_relay_reduced.pptx" if reduced_motion else "software_relay_demo.pptx")
    deck.save(dest)
    return dest


def build_aerocore_relay_suite(
    out_dir: Path,
    *,
    use_com: bool = False,
    use_blender: bool = False,
    reduced_motion: bool = False,
    proof_dir: Path | None = None,
) -> dict[str, Any]:
    out_dir.mkdir(parents=True, exist_ok=True)
    six = build_aerocore_6slide_cut(out_dir, reduced_motion=reduced_motion)
    live = build_aerocore_20slide_relay(out_dir, recorded=False, use_blender=use_blender, reduced_motion=reduced_motion)
    rec = build_aerocore_20slide_relay(out_dir, recorded=True, use_blender=use_blender, reduced_motion=reduced_motion)
    soft = build_software_ui_relay_demo(out_dir, reduced_motion=reduced_motion)

    audits = {}
    verified = {}
    com_reports = {}
    for name, path in (("six_slide_live", six), ("full_20_live", live), ("full_20_recorded", rec), ("software_demo", soft)):
        audits[name] = audit_continuity(path, profile="showcase" if "full_20" in name else "standard")
        verified[name] = verify_saved_relay_pptx(path)
        if use_com and is_powerpoint_available():
            target_proof = proof_dir or (out_dir / "com_exports")
            target_proof.mkdir(parents=True, exist_ok=True)
            mp4_out = target_proof / f"{path.stem}_ppt.mp4"
            rep = run_com_pipeline(
                path,
                export_png_dir=target_proof / f"{path.stem}_png",
                png_width=1920,
                png_height=1080,
                export_mp4_path=mp4_out,
                default_slide_duration=1.6,
                mp4_resolution=1080,
                mp4_fps=60,
                use_timings=True,
                verify_slideshow=True,
                video_timeout_sec=360,
            )
            com_reports[name] = rep
            from scripts.relay_qa import measure_all_transitions_pts

            rep["motion_windows"] = measure_all_transitions_pts(path, mp4_out)

    summary = {
        "paths": {"six_slide_live": str(six), "full_20_live": str(live), "full_20_recorded": str(rec), "software_demo": str(soft)},
        "advisories": {k: v["advisories"] for k, v in audits.items() if "measured" not in k},
        "local_advisories": {k: v["local_advisories"] for k, v in audits.items() if "measured" not in k},
        "metrics": {k: v["metrics"] for k, v in audits.items() if "measured" not in k},
        "unique_sha1_counts": {k: v["unique_image_sha1_count"] for k, v in verified.items()},
        "slideshow_checks": {k: v.get("slideshow_verification", {}) for k, v in com_reports.items()},
        "motion_windows": {k: v["motion_windows"] for k, v in com_reports.items()},
        "com_reports": com_reports,
    }
    (out_dir / "relay_demos_summary.json").write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")
    return summary


if __name__ == "__main__":
    import argparse

    ap = argparse.ArgumentParser(description="Build Stage P3 RELAY showcase and software walkthrough decks.")
    ap.add_argument("--out-dir", type=Path, default=REPO_ROOT / "build" / "330-review" / "candidate")
    ap.add_argument("--proof-dir", type=Path, default=REPO_ROOT / "build" / "330-review" / "proof")
    ap.add_argument("--no-com", action="store_true")
    ap.add_argument("--no-blender", action="store_true")
    ap.add_argument("--reduced-motion", action="store_true")
    args = ap.parse_args()
    res = build_aerocore_relay_suite(
        args.out_dir.resolve(),
        use_com=not args.no_com,
        use_blender=not args.no_blender,
        reduced_motion=args.reduced_motion,
        proof_dir=args.proof_dir.resolve(),
    )
    print(json.dumps({k: v for k, v in res.items() if k not in ("com_reports", "motion_windows")}, indent=2, ensure_ascii=False))
