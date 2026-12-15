"""36-Transition Standalone Gallery & Category Contact Sheet Builder (`apple-keynote-ppt` v2.1.1)."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from PIL import Image, ImageDraw, ImageFont

from scripts import DeckBuilder, MotionIntensity, audit_continuity, get_transition_spec, list_transitions
from scripts.audit_structure import audit_structure
from scripts.powerpoint_com import is_powerpoint_available, run_com_pipeline

CATEGORIES = [
    ("A_subject_handoff", "Category A — Subject Handoff (01–06)", "transitions_cat_A.png"),
    ("B_assembly", "Category B — Assembly & Disassembly (07–12)", "transitions_cat_B.png"),
    ("C_camera_continuity", "Category C — Camera Continuity (13–20)", "transitions_cat_C.png"),
    ("D_ui_device", "Category D — UI & Device Handoff (21–26)", "transitions_cat_D.png"),
    ("E_data_structure", "Category E — Data & Structure Relay (27–32)", "transitions_cat_E.png"),
    ("F_advanced_reveal", "Category F — Advanced Reveal (33–36)", "transitions_cat_F.png"),
]


def _font(pt: int):
    for fp in ("C:/Windows/Fonts/segoeui.ttf", "C:/Windows/Fonts/msyh.ttc", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
        if Path(fp).is_file():
            try:
                return ImageFont.truetype(fp, pt)
            except Exception:
                pass
    return ImageFont.load_default()


def _assemble_category_sheet(title: str, pairs: list[tuple[str, list[Path]]], out_png: Path) -> None:
    """Create a 2-row per transition visual sheet from real PowerPoint-rendered slide PNGs."""
    tile_w, tile_h = 360, 202
    gap_x, gap_y = 14, 18
    pad_x, pad_top = 24, 56
    cols = 4
    tiles: list[tuple[str, Path]] = []
    for label, pngs in pairs:
        if len(pngs) >= 2:
            tiles.append((f"{label} (Start)", pngs[0]))
            tiles.append((f"{label} (End)", pngs[-1]))
    rows = max(1, (len(tiles) + cols - 1) // cols)
    w = pad_x * 2 + cols * tile_w + (cols - 1) * gap_x
    h = pad_top + rows * (tile_h + 24 + gap_y) + 18
    canvas = Image.new("RGB", (w, h), (13, 15, 21))
    draw = ImageDraw.Draw(canvas)
    draw.text((pad_x, 16), title, fill=(242, 246, 252), font=_font(22))
    f_cap = _font(13)

    for idx, (cap, fp) in enumerate(tiles):
        r, c = divmod(idx, cols)
        x0 = pad_x + c * (tile_w + gap_x)
        y0 = pad_top + r * (tile_h + 24 + gap_y)
        im = Image.open(fp).convert("RGB").resize((tile_w, tile_h), Image.Resampling.LANCZOS)
        canvas.paste(im, (x0, y0))
        draw.text((x0 + 4, y0 + tile_h + 4), cap, fill=(180, 198, 220), font=f_cap)

    out_png.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(out_png)


def _rel_path(p: Path, out_dir: Path) -> str:
    if p.is_relative_to(REPO_ROOT):
        return str(p.relative_to(REPO_ROOT)).replace("\\", "/")
    if p.is_relative_to(out_dir):
        return str(p.relative_to(out_dir)).replace("\\", "/")
    return p.as_posix()


def build_gallery(out_dir: Path, *, use_com: bool = False) -> dict[str, object]:
    out_dir.mkdir(parents=True, exist_ok=True)
    standalone_dir = out_dir / "standalone"
    standalone_dir.mkdir(parents=True, exist_ok=True)
    previews_dir = REPO_ROOT / "docs" / "previews"
    previews_dir.mkdir(parents=True, exist_ok=True)

    manifest_items: list[dict[str, object]] = []
    master = DeckBuilder("Apple Keynote PPT v2.1.1 — 36-Transition Gallery", theme="keynote_dark", motion_intensity=MotionIntensity.SHOWCASE, cache_dir=out_dir / ".cache")
    com_ok = use_com and is_powerpoint_available()

    master_slide_spans: list[tuple[str, str, int, int]] = []

    for tid in list_transitions():
        spec = get_transition_spec(tid)
        d = DeckBuilder(f"Transition {spec.number:02d} — {spec.display_name}", theme="keynote_dark", motion_intensity=MotionIntensity.SHOWCASE, cache_dir=out_dir / ".cache")
        d.transition(
            effect=tid,
            actor=f"g{spec.number:02d}",
            title_a=f"{spec.number:02d}. {spec.display_name} — Before",
            title_b=f"{spec.number:02d}. {spec.display_name} — After",
        )
        pptx_path = standalone_dir / f"{spec.number:02d}_{tid}.pptx"
        d.save(pptx_path)

        # Also add into master combined gallery deck and record exact slide indices (1-based)
        start_idx = len(master.prs.slides) + 1
        master.transition(
            effect=tid,
            actor=f"m{spec.number:02d}",
            title_a=f"{spec.number:02d}. {spec.display_name} (Start)",
            title_b=f"{spec.number:02d}. {spec.display_name} (After)",
        )
        end_idx = len(master.prs.slides)
        master_slide_spans.append((spec.category, f"{spec.number:02d} {spec.display_name}", start_idx, end_idx))

        st = audit_structure(pptx_path)
        cont = audit_continuity(pptx_path)

        manifest_items.append(
            {
                **spec.to_dict(),
                "pptx": _rel_path(pptx_path, out_dir),
                "tier1_passed": st["passed"],
                "continuity_matches": cont["metrics"]["6_morph_subject_matches"],
                "master_slides": [start_idx, end_idx],
            }
        )

    master_pptx = out_dir / "transition_gallery_36.pptx"
    master.save(master_pptx)
    master_cont = audit_continuity(master_pptx)

    generated_sheets: list[str] = []
    if com_ok:
        rdir = out_dir / "renders" / "master_png"
        run_com_pipeline(
            master_pptx,
            export_png_dir=rdir,
            png_width=960,
            png_height=540,
            export_mp4_path=out_dir / "renders" / "transition_gallery_36.mp4",
            default_slide_duration=1.6,
            mp4_resolution=720,
            mp4_fps=30,
            use_timings=True,
        )
        cat_pairs: dict[str, list[tuple[str, list[Path]]]] = {c[0]: [] for c in CATEGORIES}
        for cat_id, label, s0, s1 in master_slide_spans:
            p0 = rdir / f"s{s0:02d}.png"
            p1 = rdir / f"s{s1:02d}.png"
            if p0.is_file() and p1.is_file():
                cat_pairs[cat_id].append((label, [p0, p1]))

        for cat_id, cat_title, sheet_name in CATEGORIES:
            if cat_pairs[cat_id]:
                sp = previews_dir / sheet_name
                _assemble_category_sheet(cat_title, cat_pairs[cat_id], sp)
                generated_sheets.append(_rel_path(sp, out_dir))

    manifest = {
        "total_transitions": len(manifest_items),
        "master_pptx": _rel_path(master_pptx, out_dir),
        "master_continuity": master_cont["metrics"],
        "category_sheets": generated_sheets,
        "transitions": manifest_items,
    }
    (out_dir / "gallery_manifest.json").write_text(json.dumps(manifest, indent=2, ensure_ascii=False), encoding="utf-8")
    return manifest


def main() -> None:
    ap = argparse.ArgumentParser(description="Build standalone 36-transition gallery and contact sheets.")
    ap.add_argument("--out-dir", type=Path, default=Path(__file__).resolve().parent)
    ap.add_argument("--no-com", action="store_true")
    args = ap.parse_args()
    m = build_gallery(args.out_dir.resolve(), use_com=not args.no_com)
    print(f"[Gallery] built {m['total_transitions']} standalone specs; sheets={len(m['category_sheets'])}; matches={m['master_continuity']['6_morph_subject_matches']}")


if __name__ == "__main__":
    main()
