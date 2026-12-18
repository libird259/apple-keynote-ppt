"""Stage P1 Real PowerPoint Calibration Lab for RELAY (Optical Scan, Canvas Glide, Type Relay)."""
from __future__ import annotations

import json
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

import numpy as np
from PIL import Image, ImageDraw, ImageFont
from pptx.util import Inches

from scripts import (
    DeckBuilder,
    add_canvas_glide_chapter,
    add_optical_scan_slide,
    apply_type_relay,
    measure_optical_scan_drift,
)
from scripts.frame_scan import iter_frames
from scripts.morph_engine import set_morph
from scripts.powerpoint_com import is_powerpoint_available, run_com_pipeline
from scripts.strata_native import inject_scene3d


def _font(pt: int):
    for fp in ("C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/segoeui.ttf"):
        if Path(fp).is_file():
            try:
                return ImageFont.truetype(fp, pt)
            except Exception:
                pass
    return ImageFont.load_default()


def make_crosshair_grid(out_bright: Path, out_dim: Path) -> tuple[Path, Path, list[tuple[int, int]]]:
    """Build 1920x1080 numbered grid with crisp 2px crosshairs across the horizontal scan corridor."""
    w, h = 1920, 1080
    im = Image.new("RGB", (w, h), (16, 20, 30))
    d = ImageDraw.Draw(im)
    f = _font(20)
    for x in range(0, w, 120):
        d.line([(x, 0), (x, h)], fill=(48, 62, 86), width=2)
    for y in range(0, h, 120):
        d.line([(0, y), (w, y)], fill=(48, 62, 86), width=2)
    for gx in range(1, w // 120):
        for gy in range(1, h // 120):
            d.text((gx * 120 + 8, gy * 120 + 8), f"C{gx:02d},{gy:02d}", fill=(120, 150, 190), font=f)

    crosshairs = [(560, 540), (720, 540), (880, 540), (1040, 540), (1200, 540), (1360, 540)]
    for cx, cy in crosshairs:
        # High-contrast target ring + crisp 2px crosshair
        d.ellipse([cx - 26, cy - 26, cx + 26, cy + 26], outline=(90, 200, 250), width=2)
        d.line([(cx - 18, cy), (cx + 18, cy)], fill=(255, 224, 90), width=2)
        d.line([(cx, cy - 18), (cx, cy + 18)], fill=(255, 224, 90), width=2)
        d.rectangle([cx - 2, cy - 2, cx + 2, cy + 2], fill=(255, 255, 255))

    out_bright.parent.mkdir(parents=True, exist_ok=True)
    im.save(out_bright, "PNG")
    dim = Image.fromarray((np.asarray(im, dtype=np.float32) * 0.30).astype(np.uint8), mode="RGB")
    dim.save(out_dim, "PNG")
    return out_bright, out_dim, crosshairs


def make_dense_ui_pair(out_bright: Path, out_dim: Path) -> tuple[Path, Path]:
    """Generate a clean 1920x1080 software dashboard screenshot and dimmed base without external deps."""
    w, h = 1920, 1080
    im = Image.new("RGB", (w, h), (13, 16, 24))
    d = ImageDraw.Draw(im)
    f_h = _font(34)
    f_b = _font(22)
    f_s = _font(17)
    d.rounded_rectangle([40, 40, 380, 1040], radius=24, fill=(22, 27, 40), outline=(55, 70, 100), width=2)
    d.text((76, 82), "Relay Studio", fill=(242, 246, 252), font=f_h)
    for idx, label in enumerate(("Overview", "Acoustic Map", "Laminar Tuner", "Firmware OTA", "Export Logs")):
        y0 = 170 + idx * 72
        if idx == 1:
            d.rounded_rectangle([64, y0, 356, y0 + 54], radius=12, fill=(36, 94, 152))
        d.text((86, y0 + 12), label, fill=(226, 234, 248), font=f_b)

    d.rounded_rectangle([416, 40, 1880, 480], radius=26, fill=(20, 26, 39), outline=(62, 82, 120), width=2)
    d.text((460, 78), "Real-Time Acoustic & Rotor Telemetry", fill=(240, 245, 255), font=f_h)
    pts = [(470 + i * 62, 370 - int(150 * np.sin(i * 0.42) ** 2)) for i in range(22)]
    d.line(pts, fill=(90, 200, 250), width=5)
    for px, py in pts[::3]:
        d.ellipse([px - 7, py - 7, px + 7, py + 7], fill=(255, 224, 90))

    cards = [
        ("Quiet Floor", "21.4 dBA", (90, 200, 250)),
        ("Flow Duty", "48% Stepped", (168, 148, 255)),
        ("Thermal Delta", "-4.8 °C", (52, 211, 153)),
    ]
    for i, (ttl, val, col) in enumerate(cards):
        x0 = 416 + i * 498
        d.rounded_rectangle([x0, 516, x0 + 468, 1040], radius=24, fill=(22, 28, 42), outline=(62, 82, 120), width=2)
        d.text((x0 + 36, 560), ttl, fill=(166, 180, 206), font=f_b)
        d.text((x0 + 36, 624), val, fill=col, font=_font(52))
        d.text((x0 + 36, 720), "Precision Anchor Lock • Grid Verified", fill=(180, 194, 218), font=f_s)
        d.rounded_rectangle([x0 + 36, 790, x0 + 432, 980], radius=16, fill=(16, 20, 31), outline=col, width=2)
        d.text((x0 + 58, 865), f"CH-{i+1} ACTIVE  //  OK", fill=(235, 240, 250), font=f_b)

    im.save(out_bright, "PNG")
    dim = Image.fromarray((np.asarray(im, dtype=np.float32) * 0.28).astype(np.uint8), mode="RGB")
    dim.save(out_dim, "PNG")
    return out_bright, out_dim


def save_strip_7(mp4_path: Path, out_png: Path, title: str) -> None:
    frames = [rgb for _, _, rgb in iter_frames(mp4_path, width=640)]
    if len(frames) < 7:
        return
    arr = [f.astype(np.float32) for f in frames]
    mads = [float(np.mean(np.abs(b - a))) for a, b in zip(arr, arr[1:])]
    active = [i for i, m in enumerate(mads) if m > 0.8]
    t0 = max(0, (active[0] - 1) if active else 0)
    t1 = min(len(frames) - 1, (active[-1] + 2) if active else len(frames) - 1)
    pcts = [0.0, 0.10, 0.25, 0.50, 0.75, 0.90, 1.0]
    tw, th = 320, 180
    strip = Image.new("RGB", (tw * 7, th + 38), (12, 14, 20))
    d = ImageDraw.Draw(strip)
    f = _font(15)
    d.text((10, 8), f"{title}  [frames {t0}..{t1}]", fill=(235, 240, 250), font=f)
    for idx, p in enumerate(pcts):
        fi = min(len(frames) - 1, max(0, round(t0 + p * (t1 - t0))))
        tile = Image.fromarray(frames[fi]).resize((tw, th), Image.Resampling.BILINEAR)
        strip.paste(tile, (idx * tw, 36))
        d.text((idx * tw + 8, 42), f"{int(p*100)}% (f{fi})", fill=(255, 224, 90), font=f)
    out_png.parent.mkdir(parents=True, exist_ok=True)
    strip.save(out_png)


def run_p1_lab(review_root: Path, *, skip_scan: bool = False) -> dict[str, object]:
    assets = review_root / "candidate" / "p1_assets"
    cand = review_root / "candidate"
    proof = review_root / "proof" / "p1_calibration"
    reports = review_root / "reports"
    for d in (assets, cand, proof, reports):
        d.mkdir(parents=True, exist_ok=True)

    bright_grid, dim_grid, crosshairs = make_crosshair_grid(assets / "grid_bright.png", assets / "grid_dim.png")
    ui_bright, ui_dim = make_dense_ui_pair(assets / "ui_bright.png", assets / "ui_dim.png")
    rep_file = reports / "p1_calibration_results.json"
    results: dict[str, object] = json.loads(rep_file.read_text(encoding="utf-8")) if (skip_scan and rep_file.is_file()) else {}

    if not skip_scan:
        # 1A. Optical Scan Calibration: both ellipse and rect
        for geom in ("ellipse", "rect"):
            deck = DeckBuilder("Optical Scan Calibration", theme="keynote_dark")
            s1 = deck.new_slide(notes="Optical Scan Left Stop")
            add_optical_scan_slide(
                s1, dim_grid, top_image=bright_grid, scan_box=(2.0, 1.95, 3.6, 3.6),
                actor="calib", geometry=geom, callout=(2.0, 5.72, 3.6, 0.42, f"LEFT STOP ({geom})"), deck=deck,
            )
            s2 = deck.new_slide(notes="Optical Scan Right Stop")
            add_optical_scan_slide(
                s2, dim_grid, top_image=bright_grid, scan_box=(7.73, 1.95, 3.6, 3.6),
                actor="calib", geometry=geom, callout=(7.73, 5.72, 3.6, 0.42, f"RIGHT STOP ({geom})"), deck=deck,
            )
            set_morph(s2, dur=1150, option="byObject")
            pptx = cand / f"p1_optical_scan_calib_{geom}.pptx"
            deck.save(pptx)
            if is_powerpoint_available():
                mp4 = proof / f"p1_optical_scan_calib_{geom}_ppt.mp4"
                com_rep = run_com_pipeline(
                    pptx, export_mp4_path=mp4, export_png_dir=proof / f"calib_{geom}_png",
                    png_width=1920, png_height=1080, default_slide_duration=1.4,
                    mp4_resolution=1080, mp4_fps=60, use_timings=True, verify_slideshow=True,
                )
                drift = measure_optical_scan_drift(
                    mp4, bright_grid, crosshairs, dim_base_image=dim_grid, window_radius_px=259.0, margin_px=28.0
                )
                save_strip_7(mp4, proof / f"p1_optical_scan_calib_{geom}_strip.png", f"Optical Scan ({geom})")
                results[f"optical_scan_{geom}"] = {
                    "pptx": str(pptx),
                    "mp4": str(mp4),
                    "drift": drift,
                    "slideshow_errors": com_rep.get("slideshow_verification", {}).get("errors", []),
                }

        # 1A-2. Real UI Optical Scan reveal example (software UI dimmed base -> crisp scan window)
        ui_deck = DeckBuilder("Optical Scan Software UI", theme="keynote_dark")
        for idx, (box, lbl) in enumerate([
            ((3.1, 0.85, 3.9, 3.9), "Acoustic Waveform Scan"),
            ((6.3, 3.45, 3.9, 3.9), "Telemetry Metric Cards"),
        ]):
            sl = ui_deck.new_slide()
            add_optical_scan_slide(
                sl, ui_dim, top_image=ui_bright, scan_box=box, actor="ui_scan",
                geometry="ellipse", callout=(box[0], min(6.95, box[1] + box[3] + 0.14), box[2], 0.4, lbl), deck=ui_deck,
            )
            if idx:
                set_morph(sl, dur=950, option="byObject")
        ui_pptx = cand / "p1_optical_scan_ui_demo.pptx"
        ui_deck.save(ui_pptx)
        if is_powerpoint_available():
            ui_mp4 = proof / "p1_optical_scan_ui_demo_ppt.mp4"
            com_ui = run_com_pipeline(
                ui_pptx, export_mp4_path=ui_mp4, default_slide_duration=1.4,
                mp4_resolution=1080, mp4_fps=60, use_timings=True, verify_slideshow=True,
            )
            save_strip_7(ui_mp4, proof / "p1_optical_scan_ui_demo_strip.png", "Optical Scan Software UI")
            results["optical_scan_ui_demo"] = {"pptx": str(ui_pptx), "mp4": str(ui_mp4), "errors": com_ui.get("slideshow_verification", {}).get("errors", [])}

    # 1B. Canvas Glide (3 adjacent stops + tilt + settle + separate native scene3d turn)
    cg_deck = DeckBuilder("Canvas Glide Calibration", theme="keynote_dark")
    add_canvas_glide_chapter(
        cg_deck,
        ui_bright,
        [
            {"focus": (0.28, 0.35), "zoom": 1.35, "tilt_deg": 0.0, "at_rest": True, "eyebrow": "CANVAS GLIDE 01", "title": "Shared Spatial Workspace", "caption": "Stop 1 — Navigation & Waveform Reference", "duration_ms": 800},
            {"focus": (0.62, 0.38), "zoom": 1.48, "tilt_deg": 3.0, "eyebrow": "CANVAS GLIDE 02", "title": "Telemetry Peak Corridor", "caption": "Stop 2 — Subtle 3.0° Glide Tilt Across Adjacent Landmarks", "duration_ms": 820},
            {"focus": (0.72, 0.72), "zoom": 1.42, "tilt_deg": 0.0, "at_rest": True, "eyebrow": "CANVAS GLIDE 03", "title": "Settled At Reading Plane (0°)", "caption": "Stop 3 — Level Return & Corner Integrity", "duration_ms": 780},
        ],
        actor="glide",
    )
    # Add clean native scene3d turn at the end with fixed bounds & same sha1
    s_rot1 = cg_deck.new_slide()
    p_rot1 = s_rot1.shapes.add_picture(str(ui_bright), Inches(2.0), Inches(1.2), Inches(9.333), Inches(5.25))
    p_rot1.name = "!!ui_turn"
    inject_scene3d(p_rot1, yaw_deg=0.0, pitch_deg=0.0)
    s_rot2 = cg_deck.new_slide()
    p_rot2 = s_rot2.shapes.add_picture(str(ui_bright), Inches(2.0), Inches(1.2), Inches(9.333), Inches(5.25))
    p_rot2.name = "!!ui_turn"
    inject_scene3d(p_rot2, yaw_deg=26.0, pitch_deg=8.0)
    set_morph(s_rot2, dur=1050)
    cg_pptx = cand / "p1_canvas_glide_chapter.pptx"
    cg_deck.save(cg_pptx)
    if is_powerpoint_available():
        cg_mp4 = proof / "p1_canvas_glide_chapter_ppt.mp4"
        com_cg = run_com_pipeline(
            cg_pptx, export_mp4_path=cg_mp4, default_slide_duration=1.4,
            mp4_resolution=1080, mp4_fps=60, use_timings=True, verify_slideshow=True,
        )
        save_strip_7(cg_mp4, proof / "p1_canvas_glide_chapter_strip.png", "Canvas Glide")
        results["canvas_glide"] = {"pptx": str(cg_pptx), "mp4": str(cg_mp4), "errors": com_cg.get("slideshow_verification", {}).get("errors", [])}

    # 1C. Type Relay 7-case calibration deck
    tr_deck = DeckBuilder("Type Relay Calibration", theme="keynote_dark")
    cases = [
        ("1. EN Repeated Letters", "Laminar Flow", "Minimal Flow", "byChar"),
        ("2. CJK Shared Chars", "精准静音风道系统", "静音风道智能控制", "byChar"),
        ("3. Mixed CJK+Latin", "AeroCore S1 静音架构", "AeroCore S1 声学核心", "byWord"),
        ("4. Decimal + Unit Guard", "29.8 dBA", "21.4 dBA", "byChar"),
        ("5. Line Wrap Guard", "Low resonance chamber\nwith dual stator ring", "Engineered below ambient\nnoise floor in Studio mode", "byChar"),
        ("6. Zero Overlap Guard", "Night Light Studio", "Quantum Telemetry Grid", "byChar"),
        ("7. Product Code Guard", "AeroCore S1 M1", "AeroCore S1 Pro", "byChar"),
    ]
    tr_report = []
    for idx, (label, txt_a, txt_b, pref) in enumerate(cases):
        sa = tr_deck.new_slide(notes=f"{label} — Start")
        sb = tr_deck.new_slide(notes=f"{label} — End")
        for sl, tx, y in ((sa, txt_a, 2.3), (sb, txt_b, 3.1)):
            tr_deck.eyebrow(sl, label, x=1.0, y=0.8, w=11.3)
            tr_deck.text(sl, 1.0, y, 11.3, 1.6, tx, size=44, bold=True, align="c", name=f"!!relay_case_{idx}")
        res = apply_type_relay(sa, sb, preferred_option=pref, dur_ms=850)
        tr_report.append({"case": label, "text_a": txt_a, "text_b": txt_b, "preferred": pref, "decision": res["selected_option"], "reason": res["reason"]})
    tr_pptx = cand / "p1_type_relay_7cases.pptx"
    tr_deck.save(tr_pptx)
    if is_powerpoint_available():
        tr_mp4 = proof / "p1_type_relay_7cases_ppt.mp4"
        com_tr = run_com_pipeline(
            tr_pptx, export_mp4_path=tr_mp4, default_slide_duration=1.2,
            mp4_resolution=1080, mp4_fps=60, use_timings=True, verify_slideshow=True,
        )
        save_strip_7(tr_mp4, proof / "p1_type_relay_7cases_strip.png", "Type Relay Case 1 (EN byChar)")
        results["type_relay"] = {"pptx": str(tr_pptx), "mp4": str(tr_mp4), "cases": tr_report, "errors": com_tr.get("slideshow_verification", {}).get("errors", [])}

    (reports / "p1_calibration_results.json").write_text(json.dumps(results, indent=2, ensure_ascii=False), encoding="utf-8")
    return results


if __name__ == "__main__":
    import argparse

    ap = argparse.ArgumentParser()
    ap.add_argument("--skip-scan", action="store_true")
    args = ap.parse_args()
    out = run_p1_lab(REPO_ROOT / "build" / "330-review", skip_scan=args.skip_scan)
    print(json.dumps(out, indent=2, ensure_ascii=False))
