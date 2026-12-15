"""Build and verify all 3 official demos, 8-theme showcase, and CJK title ghosting A/B proof."""
from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from PIL import Image, ImageDraw, ImageFont

from examples.demo1_hardware_launch.build_demo import build_demo1
from examples.demo2_software_launch.build_demo import build_demo2
from examples.demo3_academic_defense.build_demo import build_demo3
from scripts import DeckBuilder, list_themes
from scripts.audit_motion import decode_video_frames
from scripts.audit_visual import make_contact_sheets
from scripts.powerpoint_com import is_powerpoint_available, run_com_pipeline
from scripts.qa_runner import run_qa


def _font(size: int = 18):
    for fp in ("C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/segoeui.ttf"):
        if Path(fp).is_file():
            try:
                return ImageFont.truetype(fp, size)
            except Exception:
                pass
    return ImageFont.load_default()


def _build_theme_gallery(work_dir: Path, previews_dir: Path) -> Path:
    deck = DeckBuilder("Apple Keynote PPT — 8 Built-In Themes", theme="keynote_dark")
    for idx, tname in enumerate(list_themes()):
        from scripts import get_theme

        th = get_theme(tname)
        b = DeckBuilder(f"Theme: {th.display_name}", theme=th)
        s = deck.new_slide(bg=th.color("bg"))
        # Temporarily bind theme colors cleanly on the slide
        deck.glow(s, 9.6, 3.8, 3.6, th.glow.primary_color, alpha=th.glow.default_alpha, slot=1)
        deck.text(s, 0.9, 0.85, 6.0, 0.4, f"THEME {idx + 1:02d} · {th.name.upper()}", size=13, bold=True, grad=th.gradient("accent_grad"), char_sp=200)
        deck.text(s, 0.9, 1.38, 8.0, 1.2, th.display_name, size=48, bold=True, color=th.color("fg"))
        deck.text(s, 0.9, 2.55, 7.6, 1.2, th.description, size=16, color=th.color("fg_secondary"), spacing=1.3)
        deck.rect(s, 0.9, 4.15, 5.4, 2.2, fill=th.gradient("card_hi_grad"), line=th.color("border_highlight"), radius=th.radius.card)
        deck.text(s, 1.2, 4.45, 4.8, 0.45, "Primary Surface & Typography", size=18, bold=True, color=th.color("fg"))
        deck.text(s, 1.2, 5.00, 4.8, 1.0, f"Mode: {th.mode} · Latin: {th.fonts.latin_primary} · CJK: {th.fonts.cjk_bold}", size=13, color=th.color("fg_muted"))
        deck.rect(s, 6.7, 4.15, 5.7, 2.2, fill=th.gradient("accent_grad"), line=None, radius=th.radius.card)
        deck.text(s, 7.0, 4.65, 5.1, 1.1, "98.4%", size=54, bold=True, color="FFFFFF" if th.mode == "light" else "050507", align="c")
        _ = b

    pptx_p = work_dir / "themes_8.pptx"
    deck.save(pptx_p)
    png_dir = work_dir / "themes_png"
    run_com_pipeline(pptx_p, export_png_dir=png_dir, png_width=1280, png_height=720)
    sheets = make_contact_sheets(png_dir, previews_dir / "themes_preview_raw", cols=4, rows_per_sheet=2)
    out = previews_dir / "themes_preview.png"
    shutil.move(sheets[0], out)
    return out


def _build_title_ghosting_ab_proof(work_dir: Path, previews_dir: Path) -> Path:
    def render_ab(force_same_name: bool, tag: str) -> list[Image.Image]:
        d = DeckBuilder("Title Morph A/B", theme="keynote_dark")
        s1 = d.new_slide()
        d.text(s1, 0.9, 1.4, 11.5, 1.2, "风随指动，毫秒级无线响应。", size=46, bold=True, name="!!title" if force_same_name else "title_s01")
        d.rect(s1, 0.9, 3.2, 3.8, 2.2, fill="1F1F24", line="7465FF", name="!!card_focus")
        s2 = d.new_slide()
        d.text(s2, 0.9, 1.4, 11.5, 1.2, "双核协同架构，稳态降噪十一分贝。", size=46, bold=True, name="!!title" if force_same_name else "title_s02")
        d.rect(s2, 8.6, 3.2, 3.8, 2.2, fill="242233", line="2997FF", name="!!card_focus")
        d.add_morph(s2, dur=1050)
        d.add_builds(s2)

        pptx_p = work_dir / f"ab_{tag}.pptx"
        mp4_p = work_dir / f"ab_{tag}.mp4"
        d.save(pptx_p)
        run_com_pipeline(pptx_p, export_mp4_path=mp4_p, default_slide_duration=1.8, mp4_resolution=720, mp4_fps=30)
        frames, _ = decode_video_frames(mp4_p, target_width=640)
        mids = []
        import numpy as np
        mads = [float(np.mean(np.abs(frames[i].astype(np.float32) - frames[i - 1].astype(np.float32)))) for i in range(1, len(frames))]
        active = [i + 1 for i, v in enumerate(mads) if v > 0.25]
        t0 = active[0] - 1 if active else len(frames) // 3
        t1 = active[-1] if active else (2 * len(frames)) // 3
        picks = [t0, t0 + (t1 - t0) // 4, t0 + (t1 - t0) // 2, t0 + (3 * (t1 - t0)) // 4, t1]
        for idx in picks:
            idx_c = max(0, min(len(frames) - 1, idx))
            # Crop upper 58% to highlight headline region + card start clearly
            im = Image.fromarray(frames[idx_c]).crop((0, 0, 640, 240)).resize((320, 120), Image.Resampling.LANCZOS)
            mids.append(im)
        return mids

    v1_imgs = render_ab(True, "v1_ghost")
    v2_imgs = render_ab(False, "v2_clean")

    w_tile, h_tile = 320, 120
    pad_l, pad_top, row_gap = 20, 44, 52
    canvas = Image.new("RGB", (pad_l * 2 + w_tile * 5, pad_top + h_tile * 2 + row_gap + 28), (12, 13, 17))
    draw = ImageDraw.Draw(canvas)
    f = _font(16)
    labels = ["t00 (Start)", "t25", "t50 (Mid-Transition)", "t75", "t100 (Settle)"]
    draw.text((pad_l, 12), "v1 (Forced !!title -> CJK Morph Stroke Ghosting)", fill=(255, 110, 120), font=f)
    for i, (im, lbl) in enumerate(zip(v1_imgs, labels)):
        x = pad_l + i * w_tile
        canvas.paste(im, (x, pad_top))
        draw.text((x + 8, pad_top + h_tile + 6), lbl, fill=(175, 180, 192), font=_font(13))

    y2 = pad_top + h_tile + row_gap
    draw.text((pad_l, y2 - 28), "v2 (SmartTextMatcher -> Clean Exit + Crisp Micro-Glide Entrance)", fill=(72, 225, 145), font=f)
    for i, im in enumerate(v2_imgs):
        x = pad_l + i * w_tile
        canvas.paste(im, (x, y2))

    out = previews_dir / "title_ghosting_ab.png"
    canvas.save(out)
    return out


def _compose_banner(demo1_pngs: Path, demo2_pngs: Path, demo3_pngs: Path, out_path: Path) -> None:
    picks = [
        sorted(demo1_pngs.glob("*.png"))[0],
        sorted(demo1_pngs.glob("*.png"))[2],
        sorted(demo2_pngs.glob("*.png"))[1],
        sorted(demo2_pngs.glob("*.png"))[3],
        sorted(demo3_pngs.glob("*.png"))[0],
        sorted(demo3_pngs.glob("*.png"))[5],
    ]
    tw, th, gap = 460, 259, 18
    canvas = Image.new("RGB", (tw * 3 + gap * 4, th * 2 + gap * 3), (8, 9, 12))
    for i, p in enumerate(picks):
        col, row = i % 3, i // 3
        with Image.open(p) as im:
            tile = im.convert("RGB").resize((tw, th), Image.Resampling.LANCZOS)
        canvas.paste(tile, (gap + col * (tw + gap), gap + row * (th + gap)))
    canvas.save(out_path)


def main() -> None:
    if not is_powerpoint_available():
        raise RuntimeError("Windows PowerPoint COM is required to render full official proofs.")

    ap = argparse.ArgumentParser(description="Build 3 official demos, 8-theme showcase, and CJK A/B proof.")
    ap.add_argument("--work-dir", type=Path, default=REPO_ROOT / "build" / "proofs")
    args = ap.parse_args()

    work = args.work_dir.resolve()
    work.mkdir(parents=True, exist_ok=True)
    previews = REPO_ROOT / "docs" / "previews"
    previews.mkdir(parents=True, exist_ok=True)

    d1_out = work / "demo1_work"
    d2_out = work / "demo2_work"
    d3_out = work / "demo3_work"

    p1 = build_demo1(d1_out, use_blender=True, use_com=True)
    p2 = build_demo2(d2_out, use_com=True)
    p3 = build_demo3(d3_out, use_com=True)

    # Copy clean reproducible PPTX outputs & rendered PNG previews into examples/ and release staging
    shutil.copy2(p1, work / "demo1_aetherone_hardware_launch.pptx")
    shutil.copy2(p2, work / "demo2_lumenflow_software_launch.pptx")
    shutil.copy2(p3, work / "demo3_academic_defense.pptx")
    shutil.copy2(d1_out / "aetherone_launch_preview.mp4", work / "demo1_aetherone_hardware_launch.mp4")
    shutil.copy2(d2_out / "lumenflow_launch_preview.mp4", work / "demo2_lumenflow_software_launch.mp4")
    shutil.copy2(d3_out / "thermal_defense_preview.mp4", work / "demo3_academic_defense.mp4")

    # Run full 3-tier QA on all 3 official demos using real rendered PNGs & MP4s!
    for label, ppath, wd, mp4n in (
        ("demo1", p1, d1_out, "aetherone_launch_preview.mp4"),
        ("demo2", p2, d2_out, "lumenflow_launch_preview.mp4"),
        ("demo3", p3, d3_out, "thermal_defense_preview.mp4"),
    ):
        rep = run_qa(
            ppath,
            out_dir=wd / "qa_full",
            png_dir=wd / "slides_png",
            mp4_path=wd / mp4n,
            auto_fix=False,
        )
        print(
            f"[QA {label}] passed={rep['passed']} T1=({rep['tier1']['errors']},{rep['tier1']['warnings']}) "
            f"T2=({rep['tier2']['errors']},{rep['tier2']['warnings']}) "
            f"T3=({rep['tier3']['errors']},{rep['tier3']['warnings']})"
        )
        shutil.copy2(wd / "qa_full" / "contact_sheet_1.png", previews / f"{label}_preview.png")

    _compose_banner(d1_out / "slides_png", d2_out / "slides_png", d3_out / "slides_png", previews / "banner.png")
    _build_theme_gallery(work / "themes_work", previews)
    _build_title_ghosting_ab_proof(work / "ab_work", previews)

    # Create compact real animated GIF from Demo 1 rendered MP4
    gif_out = previews / "motion_preview.gif"
    subprocess.run(
        [
            "ffmpeg",
            "-y",
            "-ss",
            "1.5",
            "-t",
            "8.0",
            "-i",
            str(d1_out / "aetherone_launch_preview.mp4"),
            "-vf",
            "fps=12,scale=640:-1:flags=lanczos,split[s0][s1];[s0]palettegen=max_colors=128[p];[s1][p]paletteuse",
            str(gif_out),
        ],
        check=True,
        capture_output=True,
    )
    print("All proofs & previews generated ->", previews)


if __name__ == "__main__":
    main()
