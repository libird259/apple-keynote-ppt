"""Tier 2 Static Visual Auditor (rendered PNG contrast, clipping, alignment, whitespace & contact sheets)."""
from __future__ import annotations

import re
import sys
from pathlib import Path
from typing import Any

if not __package__:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
    __package__ = "scripts"

import numpy as np
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.oxml.ns import qn

from .audit_structure import EMU, AuditFinding, flatten_slide_shapes
from .theme_engine import wcag_contrast_ratio


def _load_font(size: int = 16):
    for fp in (
        "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/segoeui.ttf",
        "/System/Library/Fonts/PingFang.ttc",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ):
        if Path(fp).is_file():
            try:
                return ImageFont.truetype(fp, size)
            except Exception:
                pass
    return ImageFont.load_default()


def _natural_png_sort(png_dir: Path) -> list[Path]:
    return sorted(
        (p for p in png_dir.iterdir() if p.is_file() and p.suffix.lower() == ".png"),
        key=lambda p: [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", p.stem)],
    )


def make_contact_sheets(
    png_dir: str | Path,
    out_prefix: str | Path,
    cols: int = 3,
    rows_per_sheet: int = 4,
) -> list[str]:
    """Assemble labeled multi-page contact sheets from exported slide PNGs."""
    pdir = Path(png_dir)
    prefix = Path(out_prefix)
    prefix.parent.mkdir(parents=True, exist_ok=True)
    pngs = _natural_png_sort(pdir)
    if not pngs:
        return []

    tw, th, pad = 560, 315, 32
    per_page = cols * rows_per_sheet
    font = _load_font(16)
    outputs: list[str] = []

    for page_idx in range(0, len(pngs), per_page):
        batch = pngs[page_idx : page_idx + per_page]
        rows = (len(batch) + cols - 1) // cols
        canvas = Image.new("RGB", (cols * tw, rows * (th + pad)), (14, 15, 18))
        draw = ImageDraw.Draw(canvas)
        for i, fp in enumerate(batch):
            with Image.open(fp) as im:
                tile = im.convert("RGB").resize((tw, th), Image.Resampling.LANCZOS)
            x, y = (i % cols) * tw, (i // cols) * (th + pad)
            canvas.paste(tile, (x, y))
            draw.text((x + 10, y + th + 6), f"Slide {page_idx + i + 1:02d} ({fp.name})", fill=(215, 220, 228), font=font)
        out_file = prefix.parent / f"{prefix.name}_{page_idx // per_page + 1}.png"
        canvas.save(out_file)
        outputs.append(str(out_file))
    return outputs


def _extract_run_hex(run) -> str | None:
    try:
        if run.font.color and run.font.color.rgb is not None:
            return str(run.font.color.rgb)
    except Exception:
        pass
    rPr = run._r.find(qn("a:rPr"))
    if rPr is not None:
        srgb = rPr.find(".//" + qn("a:srgbClr"))
        if srgb is not None and srgb.get("val"):
            return srgb.get("val")
    return None


def _rgb_to_hex(rgb_arr: np.ndarray) -> str:
    r, g, b = [int(np.clip(round(v), 0, 255)) for v in rgb_arr]
    return f"{r:02X}{g:02X}{b:02X}"


def audit_visual(
    pptx_path: str | Path,
    png_dir: str | Path | None = None,
    out_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Run Tier 2 static visual audit on exported slide PNGs aligned with PPTX layout metadata."""
    p = Path(pptx_path).resolve()
    prs = Presentation(str(p))
    sw, sh = prs.slide_width / EMU, prs.slide_height / EMU
    findings: list[AuditFinding] = []

    if png_dir is None:
        return {
            "pptx": str(p),
            "tier": 2,
            "verification_level": "unverified",
            "skipped": True,
            "reason": "No rendered slide PNG directory provided.",
            "errors": 0,
            "warnings": 0,
            "passed": True,
            "contact_sheets": [],
            "findings": [],
        }

    pdir = Path(png_dir).resolve()
    pngs = _natural_png_sort(pdir) if pdir.is_dir() else []
    if not pngs:
        findings.append(AuditFinding(2, "NO_PNG_OUTPUTS", "error", "deterministic", None, f"No PNG files found in {pdir}"))
        return {
            "pptx": str(p),
            "tier": 2,
            "verification_level": "unverified",
            "skipped": False,
            "errors": 1,
            "warnings": 0,
            "passed": False,
            "contact_sheets": [],
            "findings": [f.to_dict() for f in findings],
        }

    expected = len(prs.slides)
    # Never pair slide N with the next available image after a missing export.
    indices = [re.search(r"(\d+)$", path.stem) for path in pngs]
    if len(pngs) != expected:
        findings.append(AuditFinding(
            2, "PNG_SLIDE_COUNT_MISMATCH", "error", "deterministic", None,
            f"Expected {expected} PNGs matching PPTX slides, found {len(pngs)}.",
        ))
    elif any(indices) and [int(m[1]) if m else None for m in indices] != list(range(1, expected + 1)):
        findings.append(AuditFinding(
            2, "PNG_SLIDE_INDEX_MISMATCH", "error", "deterministic", None,
            "Use a single numbered series starting at slide 1, without duplicates or gaps.",
        ))
    elif expected > 1 and not any(indices):
        findings.append(AuditFinding(
            2, "PNG_SLIDE_INDEX_MISSING", "error", "deterministic", None,
            "Multiple images need final slide numbers so their order can be verified.",
        ))
    if not findings:
        for i, path in enumerate(pngs, 1):
            try:
                with Image.open(path, formats=["PNG"]) as im:
                    im.load()
            except (OSError, ValueError, SyntaxError, Image.DecompressionBombError):
                findings.append(AuditFinding(
                    2, "PNG_UNREADABLE", "error", "deterministic", i, f"Cannot decode {path.name}.",
                ))
    if findings:
        return {
            "pptx": str(p), "tier": 2, "verification_level": "unverified", "skipped": False,
            "png_count": len(pngs), "expected_png_count": expected,
            "errors": len(findings), "warnings": 0, "passed": False, "contact_sheets": [],
            "findings": [f.to_dict() for f in findings],
        }

    contact_sheets: list[str] = []
    crops_dir: Path | None = None
    if out_dir is not None:
        odir = Path(out_dir).resolve()
        odir.mkdir(parents=True, exist_ok=True)
        contact_sheets = make_contact_sheets(pdir, odir / "contact_sheet")
        crops_dir = odir / "visual_crops"
        crops_dir.mkdir(parents=True, exist_ok=True)

    text_balance: list[dict[str, Any]] = []
    for idx, (sl, png_path) in enumerate(zip(prs.slides, pngs)):
        snum = idx + 1
        with Image.open(png_path) as im:
            rgb_im = im.convert("RGB")
            pw, ph = rgb_im.size
            arr = np.asarray(rgb_im, dtype=np.float32)

        # 1. Whitespace / visual density ratio
        corners = np.concatenate([arr[:10, :10].reshape(-1, 3), arr[:10, -10:].reshape(-1, 3)], axis=0)
        bg_med = np.median(corners, axis=0)
        ink_mask = np.linalg.norm(arr - bg_med, axis=-1) > 22.0
        ink_ratio = float(ink_mask.mean())
        if ink_ratio < 0.012:
            findings.append(
                AuditFinding(2, "NEAR_BLANK_SLIDE", "warning", "heuristic", snum, f"Slide {snum:02d}: only {ink_ratio:.1%} visual ink detected.")
            )
        elif ink_ratio > 0.88:
            findings.append(
                AuditFinding(2, "HIGH_VISUAL_DENSITY", "info", "heuristic", snum, f"Slide {snum:02d}: {ink_ratio:.1%} non-background pixels (verify intended full-bleed).")
            )

        flat = flatten_slide_shapes(sl)
        col_xs: list[float] = []
        vis_text_boxes: list[tuple[float, float, float, float, str]] = []
        has_media_or_table = any(
            (f.is_picture or getattr(f.shape, "has_table", False) or getattr(f.shape, "has_chart", False))
            and f.x + f.w > 0 and f.x < sw and f.y + f.h > 0 and f.y < sh
            for f in flat
        )

        for f in flat:
            # Reject fully staged text before clamping to a four-pixel sample.
            # Otherwise negative coordinates turn into a crop at the top left.
            if not f.is_text or f.x + f.w <= 0 or f.y + f.h <= 0:
                continue
            txt = (f.shape.text_frame.text or "").strip()
            px0 = max(0, int(round(f.x / sw * pw)))
            py0 = max(0, int(round(f.y / sh * ph)))
            px1 = min(pw, max(px0 + 4, int(round((f.x + f.w) / sw * pw))))
            py1 = min(ph, max(py0 + 4, int(round((f.y + f.h) / sh * ph))))

            # Skip off-canvas staged text
            if px1 <= 0 or px0 >= pw or py1 <= 0 or py0 >= ph:
                continue
            col_xs.append(f.x)
            if txt and not f.name.startswith(("!!foot", "foot", "num")):
                vis_text_boxes.append((f.x, f.y, f.x + f.w, f.y + f.h, f.name))

            # 2. Min font size & CJK orphan check
            run_sizes = []
            run_colors = []
            for para in f.shape.text_frame.paragraphs:
                for run in para.runs:
                    if run.font.size is not None:
                        run_sizes.append(run.font.size.pt)
                    hx = _extract_run_hex(run)
                    if hx:
                        run_colors.append(hx)
            min_pt = min(run_sizes) if run_sizes else 14.0
            if min_pt < 9.5 and not f.name.startswith(("!!foot", "foot", "num")):
                findings.append(
                    AuditFinding(2, "SMALL_FONT_SIZE", "warning", "deterministic", snum, f"Slide {snum:02d}: '{f.name}' uses {min_pt:.1f}pt (<9.5pt).", shapes=[f.name])
                )

            # CJK orphan line wrap heuristic (single trailing Han character after line break)
            if any("\u4e00" <= ch <= "\u9fff" for ch in txt) and len(txt) > 10:
                lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]
                if len(lines) > 1 and len(lines[-1]) == 1 and "\u4e00" <= lines[-1] <= "\u9fff":
                    findings.append(
                        AuditFinding(2, "CJK_ORPHAN_CHAR", "warning", "heuristic", snum, f"Slide {snum:02d}: trailing orphan CJK character '{lines[-1]}' in '{f.name}'.", shapes=[f.name])
                    )

            # 3. WCAG 2.1 contrast ratio against sampled rendered perimeter pixels
            if run_colors:
                margin_px = 6
                sx0, sy0 = max(0, px0 - margin_px), max(0, py0 - margin_px)
                sx1, sy1 = min(pw, px1 + margin_px), min(ph, py1 + margin_px)
                patch = arr[sy0:sy1, sx0:sx1]
                if patch.size > 0:
                    # Sample median outer border of the text region as true rendered backdrop color
                    border_samples = np.concatenate(
                        [patch[0, :, :], patch[-1, :, :], patch[:, 0, :], patch[:, -1, :]],
                        axis=0,
                    )
                    sampled_bg_hex = _rgb_to_hex(np.median(border_samples, axis=0))
                    fg_hex = run_colors[0]
                    ratio = wcag_contrast_ratio(fg_hex, sampled_bg_hex)
                    threshold = 3.0 if min_pt >= 18.0 else 4.5
                    if ratio < threshold:
                        findings.append(
                            AuditFinding(
                                2,
                                "LOW_WCAG_CONTRAST",
                                "error",
                                "deterministic",
                                snum,
                                f"Slide {snum:02d}: '{f.name}' contrast {ratio:.2f}:1 (#{fg_hex} on #{sampled_bg_hex}) below {threshold:.1f}:1.",
                                shapes=[f.name],
                                details={"ratio": round(ratio, 2), "fg": fg_hex, "bg": sampled_bg_hex},
                            )
                        )
                        if crops_dir is not None:
                            crop_fp = crops_dir / f"s{snum:02d}_{re.sub(r'[^a-zA-Z0-9_-]', '_', f.name)}_contrast.png"
                            rgb_im.crop((sx0, sy0, sx1, sy1)).save(crop_fp)

            # 4. Rendered bottom-edge text clip heuristic
            if py1 >= ph - 2 and not f.name.startswith(("!!foot", "foot", "num")):
                findings.append(
                    AuditFinding(2, "EDGE_CLIP_RISK", "warning", "heuristic", snum, f"Slide {snum:02d}: '{f.name}' touches bottom canvas edge.", shapes=[f.name])
                )

        # 5. Column alignment jitter check (0.04" .. 0.18" near-miss x coordinates)
        col_xs.sort()
        for i in range(len(col_xs) - 1):
            dx = col_xs[i + 1] - col_xs[i]
            if 0.04 <= dx <= 0.18:
                findings.append(
                    AuditFinding(2, "ALIGNMENT_JITTER", "info", "heuristic", snum, f"Slide {snum:02d}: left edges differ slightly by {dx:.2f}\" ({col_xs[i]:.2f} vs {col_xs[i+1]:.2f}).")
                )
                break

        # 6. Pure-text spatial balance & corner crowding check
        if vis_text_boxes and not has_media_or_table:
            ux0 = max(0.0, min(b[0] for b in vis_text_boxes))
            uy0 = max(0.0, min(b[1] for b in vis_text_boxes))
            ux1 = min(sw, max(b[2] for b in vis_text_boxes))
            uy1 = min(sh, max(b[3] for b in vis_text_boxes))
            x_cov = max(0.0, ux1 - ux0) / max(1e-6, sw)
            y_cov = max(0.0, uy1 - uy0) / max(1e-6, sh)
            tot_area = sum(max(0.0, b[2] - b[0]) * max(0.0, b[3] - b[1]) for b in vis_text_boxes)
            area_ratio = tot_area / max(1e-6, sw * sh)
            wsum = sum(max(0.05, (b[2] - b[0]) * (b[3] - b[1])) for b in vis_text_boxes)
            cx = sum(((b[0] + b[2]) / 2.0) * max(0.05, (b[2] - b[0]) * (b[3] - b[1])) for b in vis_text_boxes) / wsum / sw
            cy = sum(((b[1] + b[3]) / 2.0) * max(0.05, (b[2] - b[0]) * (b[3] - b[1])) for b in vis_text_boxes) / wsum / sh
            text_balance.append({
                "slide": snum,
                "text_count": len(vis_text_boxes),
                "x_coverage": round(x_cov, 3),
                "y_coverage": round(y_cov, 3),
                "area_ratio": round(area_ratio, 3),
                "centroid_x": round(cx, 3),
                "centroid_y": round(cy, 3),
                "ink_ratio": round(ink_ratio, 4),
            })
            in_left_top = ux1 <= sw * 0.52 and uy1 <= sh * 0.62
            in_right_top = ux0 >= sw * 0.48 and uy1 <= sh * 0.62
            off_center_narrow = abs(cx - 0.5) > 0.24 and x_cov < 0.42
            if len(vis_text_boxes) >= 2 and (in_left_top or in_right_top or off_center_narrow):
                findings.append(
                    AuditFinding(
                        2,
                        "TEXT_CORNER_CROWDING",
                        "warning",
                        "heuristic",
                        snum,
                        f"Slide {snum:02d}: pure-text content is crowded into one side/corner (x_cov={x_cov:.0%}, y_cov={y_cov:.0%}, cx={cx:.2f}).",
                        shapes=[b[4] for b in vis_text_boxes],
                    )
                )

    errors = sum(1 for f in findings if f.severity == "error")
    warnings = sum(1 for f in findings if f.severity == "warning")
    return {
        "pptx": str(p),
        "tier": 2,
        "verification_level": "rendered_png_frames",
        "skipped": False,
        "png_count": len(pngs),
        "png_files": [str(path) for path in pngs],
        "contact_sheets": contact_sheets,
        "text_balance": text_balance,
        "errors": errors,
        "warnings": warnings,
        "passed": errors == 0,
        "findings": [f.to_dict() for f in findings],
    }
