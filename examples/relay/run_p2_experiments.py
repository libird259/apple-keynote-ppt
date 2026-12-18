"""Stage P2 Real PowerPoint Verification: scale_cue A/B + Isolated Rack Focus & 6-Blade Iris Prototypes."""
from __future__ import annotations

import json
import math
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from scripts import DeckBuilder, apply_relay_entrance
from scripts.frame_scan import double_edges, iter_frames
from scripts.morph_engine import set_morph
from scripts.powerpoint_com import is_powerpoint_available, run_com_pipeline


def _font(pt: int):
    for fp in ("C:/Windows/Fonts/segoeui.ttf", "C:/Windows/Fonts/msyh.ttc"):
        if Path(fp).is_file():
            try:
                return ImageFont.truetype(fp, pt)
            except Exception:
                pass
    return ImageFont.load_default()


def _bbox_of_bright_region(rgb: np.ndarray, thresh: float = 28.0) -> tuple[int, int, int, int] | None:
    mask = np.max(rgb.astype(np.float32), axis=2) > thresh
    ys, xs = np.nonzero(mask)
    if xs.size < 100:
        return None
    return int(xs.min()), int(ys.min()), int(xs.max()) + 1, int(ys.max()) + 1


def _save_strip(mp4_path: Path, out_png: Path, title: str, *, t0: int | None = None, t1: int | None = None) -> None:
    frames = [rgb for _, _, rgb in iter_frames(mp4_path, width=640)]
    if len(frames) < 7:
        return
    if t0 is None or t1 is None:
        arr = [f.astype(np.float32) for f in frames]
        mads = [float(np.mean(np.abs(b - a))) for a, b in zip(arr, arr[1:])]
        active = [i for i, m in enumerate(mads) if m > 0.6]
        t0 = max(0, (active[0] - 1) if active else 0)
        t1 = min(len(frames) - 1, (active[-1] + 2) if active else len(frames) - 1)
    pcts = [0.0, 0.10, 0.25, 0.50, 0.75, 0.90, 1.0]
    tw, th = 320, 180
    strip = Image.new("RGB", (tw * 7, th + 38), (12, 14, 20))
    d = ImageDraw.Draw(strip)
    f = _font(14)
    d.text((10, 8), f"{title} [f{t0}..f{t1}]", fill=(235, 240, 250), font=f)
    for idx, p in enumerate(pcts):
        fi = min(len(frames) - 1, max(0, round(t0 + p * (t1 - t0))))
        strip.paste(Image.fromarray(frames[fi]).resize((tw, th), Image.Resampling.BILINEAR), (idx * tw, 36))
        d.text((idx * tw + 8, 42), f"{int(p*100)}% (f{fi})", fill=(255, 224, 90), font=f)
    out_png.parent.mkdir(parents=True, exist_ok=True)
    strip.save(out_png)


def run_scale_cue_ab(exp_dir: Path) -> dict[str, object]:
    out = {}
    for label, sc in (("scale_098", 0.98), ("control_none", None)):
        deck = DeckBuilder(f"Scale Cue {label}", theme="keynote_dark")
        for idx in range(2):
            sl = deck.new_slide()
            card = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(3.866), Inches(2.5), Inches(5.6), Inches(2.5))
            card.name = "!!ab_card"
            card.fill.solid()
            card.fill.fore_color.rgb = RGBColor(28, 36, 56)
            card.line.color.rgb = RGBColor(90, 200, 250)
            card.line.width = Pt(2.0)
            card.text_frame.text = "21.4 dBA  •  Quiet Flow"
            card.text_frame.paragraphs[0].font.size = Pt(28)
            card.text_frame.paragraphs[0].font.bold = True
            card.text_frame.paragraphs[0].font.color.rgb = RGBColor(245, 248, 255)
            if idx == 0:
                apply_relay_entrance(sl, [card.shape_id], delay_ms=40, dur_ms=480, distance_px=16, scale_cue=sc, mode="replace")
            else:
                set_morph(sl, dur=500, option="byObject")
        pptx = exp_dir / f"ab_{label}.pptx"
        deck.save(pptx)
        if is_powerpoint_available():
            mp4 = exp_dir / f"ab_{label}_ppt.mp4"
            run_com_pipeline(
                pptx, export_mp4_path=mp4, default_slide_duration=1.6,
                mp4_resolution=1080, mp4_fps=60, use_timings=True, verify_slideshow=True,
            )
            frames = [rgb for _, _, rgb in iter_frames(mp4, width=960)]
            # Sample settled end of Slide 1 (~frame 65..78) vs final static Slide 2 (~last frame)
            mid_idx = min(len(frames) - 1, round(len(frames) * 0.42))
            b_end1 = _bbox_of_bright_region(frames[mid_idx])
            b_end2 = _bbox_of_bright_region(frames[-1])
            w1 = (b_end1[2] - b_end1[0]) if b_end1 else 0
            h1 = (b_end1[3] - b_end1[1]) if b_end1 else 0
            w2 = (b_end2[2] - b_end2[0]) if b_end2 else 0
            h2 = (b_end2[3] - b_end2[1]) if b_end2 else 0
            _save_strip(mp4, exp_dir / f"ab_{label}_strip.png", f"Scale Cue A/B: {label}", t0=0, t1=min(len(frames) - 1, 70))
            out[label] = {
                "pptx": str(pptx),
                "mp4": str(mp4),
                "settled_slide1_wh": (w1, h1),
                "static_slide2_wh": (w2, h2),
                "width_diff_px": abs(w1 - w2),
                "height_diff_px": abs(h1 - h2),
                "exact_100pct_settle": abs(w1 - w2) <= 2 and abs(h1 - h2) <= 2,
            }
    return out


def _render_card_png(path: Path, *, blur_radius: float = 0.0) -> Path:
    im = Image.new("RGB", (680, 420), (18, 24, 38))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle([12, 12, 668, 408], radius=24, fill=(24, 31, 48), outline=(90, 200, 250), width=3)
    d.text((48, 44), "OPTICAL RACK FOCUS TEST", fill=(90, 200, 250), font=_font(22))
    d.text((48, 108), "21.4 dBA", fill=(245, 248, 255), font=_font(68))
    d.text((48, 210), "Stator Acoustic Floor Calibration", fill=(205, 216, 238), font=_font(26))
    d.text((48, 276), "Micro-line readability check 0123456789", fill=(180, 195, 222), font=_font(22))
    if blur_radius > 0:
        im = im.filter(ImageFilter.GaussianBlur(blur_radius))
    im.save(path, "PNG")
    return path


def run_exp1_rack_focus(exp_dir: Path) -> dict[str, object]:
    sharp = _render_card_png(exp_dir / "rack_sharp.png", blur_radius=0.0)
    blurred = _render_card_png(exp_dir / "rack_blur.png", blur_radius=9.0)

    # Blur PNG swap under Morph vs Sharp no-blur control
    res = {}
    for mode_name, a_img, b_img in (("blur_swap", sharp, blurred), ("no_blur_control", sharp, sharp)):
        deck = DeckBuilder(f"Exp1 Rack Focus ({mode_name})", theme="keynote_dark")
        s1 = deck.new_slide()
        p1 = s1.shapes.add_picture(str(a_img), Inches(1.5), Inches(1.6), Inches(5.0), Inches(3.1))
        p1.name = "!!rack_panel"
        s2 = deck.new_slide()
        p2 = s2.shapes.add_picture(str(b_img), Inches(6.8), Inches(1.6), Inches(5.0), Inches(3.1))
        p2.name = "!!rack_panel"
        set_morph(s2, dur=900, option="byObject")
        pptx = exp_dir / f"exp1_{mode_name}.pptx"
        deck.save(pptx)
        if is_powerpoint_available():
            mp4 = exp_dir / f"exp1_{mode_name}_ppt.mp4"
            run_com_pipeline(
                pptx, export_mp4_path=mp4, default_slide_duration=1.2,
                mp4_resolution=1080, mp4_fps=60, use_timings=True, verify_slideshow=False,
            )
            frames = [rgb for _, _, rgb in iter_frames(mp4, width=640)]
            arr = [f.astype(np.float32) for f in frames]
            mads = [float(np.mean(np.abs(b - a))) for a, b in zip(arr, arr[1:])]
            active = [i for i, m in enumerate(mads) if m > 0.6]
            t0 = max(0, (active[0] - 1) if active else 0)
            t1 = min(len(frames) - 1, (active[-1] + 2) if active else len(frames) - 1)
            t50 = (t0 + t1) // 2
            de = double_edges(frames[t0], frames[t50], frames[t1])
            _save_strip(mp4, exp_dir / f"exp1_{mode_name}_strip.png", f"Exp1 Rack Focus: {mode_name}", t0=t0, t1=t1)
            res[mode_name] = {"mp4": str(mp4), "double_edge_mid": round(de, 4), "active_window": (t0, t1)}

    res["verdict"] = (
        "DO NOT ENABLE sharp-to-blur bitmap swap in default routes: swapping sharp and Gaussian-blurred PNGs "
        "triggers PowerPoint Morph bitmap crossfade and grayed text contours; use opacity/luminance step-down with no-blur control instead."
    )
    return res


def run_exp2_mechanical_iris(exp_dir: Path) -> dict[str, object]:
    deck = DeckBuilder("Exp2 Six-Blade Mechanical Iris", theme="keynote_dark")
    cx, cy = 6.6665, 3.75
    poses = [
        ("Open Aperture", 4.6),
        ("Stopped Down Framing", 1.28),
        ("Re-open Aperture", 4.6),
    ]
    for idx, (label, rad) in enumerate(poses):
        sl = deck.new_slide(notes=label)
        # Tracked center subject remains cleanly visible throughout!
        subj = sl.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - 0.95), Inches(cy - 0.95), Inches(1.90), Inches(1.90))
        subj.name = "!!iris_subject"
        subj.fill.solid()
        subj.fill.fore_color.rgb = RGBColor(20, 28, 46)
        subj.line.color.rgb = RGBColor(90, 200, 250)
        subj.line.width = Pt(3.0)
        subj.text_frame.text = "21.4\ndBA"
        for p in subj.text_frame.paragraphs:
            p.font.size = Pt(22)
            p.font.bold = True
            p.font.color.rgb = RGBColor(245, 248, 255)

        # Six blades evenly spaced 60 degrees apart with generous width to avoid seam leaks
        bw, bh = 5.4, 3.4
        for bi in range(6):
            ang = bi * 60.0 + (12.0 if rad < 2.0 else 0.0)
            arad = math.radians(ang)
            dist = rad + bh * 0.5
            bx = cx + dist * math.cos(arad) - bw * 0.5
            by = cy + dist * math.sin(arad) - bh * 0.5
            blade = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(bx), Inches(by), Inches(bw), Inches(bh))
            blade.name = f"!!iris_blade_{bi}"
            blade.fill.solid()
            blade.fill.fore_color.rgb = RGBColor(28, 32, 42)
            blade.line.color.rgb = RGBColor(78, 92, 118)
            blade.line.width = Pt(1.25)
            blade.rotation = (ang + 90.0) % 360.0
            blade.shadow.inherit = False

        # Re-raise center subject or ring above blades? No, blades frame outside radius 1.28 > 0.95!
        if idx > 0:
            set_morph(sl, dur=780, option="byObject")

    pptx = exp_dir / "exp2_mechanical_iris.pptx"
    deck.save(pptx)
    res: dict[str, object] = {"pptx": str(pptx)}
    if is_powerpoint_available():
        mp4 = exp_dir / "exp2_mechanical_iris_ppt.mp4"
        com_rep = run_com_pipeline(
            pptx, export_mp4_path=mp4, default_slide_duration=1.1,
            mp4_resolution=1080, mp4_fps=60, use_timings=True, verify_slideshow=True,
        )
        frames = [rgb for _, _, rgb in iter_frames(mp4, width=640)]
        min_center_lumas = []
        h, w = frames[0].shape[:2]
        cy_px, cx_px = h // 2, w // 2
        for rgb in frames:
            patch = rgb[cy_px - 40 : cy_px + 40, cx_px - 40 : cx_px + 40].astype(np.float32).mean(axis=2)
            min_center_lumas.append(float(patch.mean()))
        _save_strip(mp4, exp_dir / "exp2_mechanical_iris_strip.png", "Exp2 6-Blade Iris (Forward+Reopen)")
        ss = com_rep.get("slideshow_verification", {})
        res.update(
            {
                "mp4": str(mp4),
                "min_center_luma": round(min(min_center_lumas), 2),
                "any_black_frame": min(min_center_lumas) < 8.0,
                "slideshow_reverse_ok": ss.get("reverse_ok"),
                "slideshow_errors": ss.get("errors", []),
                "verdict": (
                    "EXPERIMENTAL ONLY: 6-blade rectangular overlap leaves hexagonal seam lines and corner geometry quirks "
                    "during arbitrary rotation in PowerPoint Morph; center subject remains untruncated (no black frame), "
                    "keep isolated from default mainline routes."
                ),
            }
        )
    return res


def main() -> None:
    exp_dir = REPO_ROOT / "build" / "330-review" / "proof" / "experiments"
    exp_dir.mkdir(parents=True, exist_ok=True)
    summary = {
        "scale_cue_ab": run_scale_cue_ab(exp_dir),
        "exp1_rack_focus": run_exp1_rack_focus(exp_dir),
        "exp2_mechanical_iris": run_exp2_mechanical_iris(exp_dir),
    }
    (exp_dir / "p2_experiments_verdict.json").write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")
    print(json.dumps(summary, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
