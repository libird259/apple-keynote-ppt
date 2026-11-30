#!/usr/bin/env python3
"""Automated Apple Keynote Morph & Layout Auditor + Contact Sheet Builder.

Audits any `.pptx` for subtle Morph & visual bugs in pure Python (no COM required):
1. Duplicate `!!` anchor names on the same slide (breaks deterministic 1-to-1 Morph matching)
2. Partially-bleeding off-canvas shapes (straddling [0, SW] x [0, SH] when meant to be staged outside)
3. Trajectory crossings among sibling `!!` hero cards morphing from Slide N -> Slide N+1
4. Missing Morph transition XML on slides that share hero `!!` anchors with the previous slide
5. Optional 3x4 contact sheet generation from exported slide PNGs
"""
from __future__ import annotations
from collections import Counter
from pathlib import Path
import argparse
import sys
from pptx import Presentation

EMU = 914400
CHROME_PREFIXES = ("!!glow", "!!foot", "!!num", "!!eyebrow", "!!title")


def bbox(sh) -> tuple[float, float, float, float]:
    x, y, w, h = sh.left / EMU, sh.top / EMU, sh.width / EMU, sh.height / EMU
    return x, y, x + w, y + h


def center(sh) -> tuple[float, float]:
    x0, y0, x1, y1 = bbox(sh)
    return (x0 + x1) * 0.5, (y0 + y1) * 0.5


def segments_intersect(p1, p2, q1, q2) -> bool:
    def ccw(a, b, c):
        return (c[1] - a[1]) * (b[0] - a[0]) > (b[1] - a[1]) * (c[0] - a[0])

    if max(min(p1[0], p2[0]), min(q1[0], q2[0])) > min(max(p1[0], p2[0]), max(q1[0], q2[0])):
        return False
    return (ccw(p1, q1, q2) != ccw(p2, q1, q2)) and (ccw(p1, p2, q1) != ccw(p1, p2, q2))


def audit_pptx(pptx_path: Path) -> int:
    prs = Presentation(str(pptx_path))
    sw, sh = prs.slide_width / EMU, prs.slide_height / EMU
    errors, warnings = [], []

    print(f"[Audit] {pptx_path.name} | {len(prs.slides)} slides | Canvas {sw:.3f}\" x {sh:.3f}\"")

    for idx, sl in enumerate(prs.slides):
        snum = idx + 1
        bang_names = [s.name for s in sl.shapes if s.name.startswith("!!")]
        dups = [k for k, cnt in Counter(bang_names).items() if cnt > 1]
        if dups:
            errors.append(f"Slide {snum:02d}: Duplicate !! names break Morph 1-to-1 matching: {dups}")

        # Check off-canvas staging hygiene (ignore intentional edge-peeking chips/portals/glows)
        for s in sl.shapes:
            if s.name.startswith(("!!glow", "!!hollow", "!!slice", "!!esp_chip", "!!wake_ring")):
                continue
            x0, y0, x1, y1 = bbox(s)
            outside = (x1 <= 0.0) or (x0 >= sw) or (y1 <= 0.0) or (y0 >= sh)
            inside = (x0 >= -0.05) and (x1 <= sw + 0.05) and (y0 >= -0.05) and (y1 <= sh + 0.05)
            if not outside and not inside:
                warnings.append(
                    f"Slide {snum:02d}: Shape '{s.name}' straddles canvas edge ({x0:.2f},{y0:.2f})-({x1:.2f},{y1:.2f}) — verify if intentional peek or leaky off-canvas staging"
                )

    # Audit consecutive Morph pairs & trajectory crossings
    for idx in range(len(prs.slides) - 1):
        s_a, s_b = prs.slides[idx], prs.slides[idx + 1]
        map_a = {s.name: s for s in s_a.shapes if s.name.startswith("!!")}
        map_b = {s.name: s for s in s_b.shapes if s.name.startswith("!!")}
        shared = sorted(set(map_a) & set(map_b))
        heroes = [n for n in shared if not n.startswith(CHROME_PREFIXES)]

        xml_b = s_b._element.xml
        has_morph = "morph" in xml_b

        if heroes:
            print(f"  Morph S{idx+1:02d}->S{idx+2:02d}: {len(heroes)} hero anchors ({', '.join(heroes[:8])}{'...' if len(heroes) > 8 else ''})")
            if not has_morph:
                errors.append(f"Slide {idx+2:02d}: Shares hero !! anchors {heroes} with Slide {idx+1:02d} but lacks <p159:morph> transition!")

            # Check crossing paths among non-overlapping sibling cards (e.g. !!pill1..5 or !!hw_*)
            moving = []
            for n in heroes:
                ca, cb = center(map_a[n]), center(map_b[n])
                dist = ((ca[0] - cb[0]) ** 2 + (ca[1] - cb[1]) ** 2) ** 0.5
                if dist > 0.6:
                    moving.append((n, ca, cb))

            for i in range(len(moving)):
                for j in range(i + 1, len(moving)):
                    n1, a1, b1 = moving[i]
                    n2, a2, b2 = moving[j]
                    # Skip concentric/stacked pairs starting from almost the same seed point
                    if ((a1[0] - a2[0]) ** 2 + (a1[1] - a2[1]) ** 2) ** 0.5 < 0.35:
                        continue
                    # Skip paired frame+pic of the same composite phone/device
                    if n1.rsplit("_", 1)[0] == n2.rsplit("_", 1)[0]:
                        continue
                    if segments_intersect(a1, b1, a2, b2):
                        warnings.append(f"Morph S{idx+1:02d}->S{idx+2:02d}: Crossing trajectories between '{n1}' and '{n2}' — consider clockwise/monotonic reassignment")

    for w in warnings:
        print("  [WARN]", w)
    for e in errors:
        print("  [ERROR]", e)

    if not errors:
        print(f"[Audit] PASSED ({len(warnings)} warnings, 0 errors)")
    return 1 if errors else 0


def make_contact_sheets(png_dir: Path, out_prefix: Path, cols: int = 3, rows_per_sheet: int = 4) -> None:
    from PIL import Image, ImageDraw, ImageFont
    import re

    pngs = sorted(png_dir.glob("*.png"), key=lambda p: [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", p.stem)])
    if not pngs:
        print(f"[Sheet] No PNGs found in {png_dir}")
        return
    tw, th, pad = 560, 315, 32
    per_page = cols * rows_per_sheet
    try:
        font = ImageFont.truetype("C:/Windows/Fonts/msyh.ttc", 16)
    except Exception:
        font = ImageFont.load_default()

    for page_idx in range(0, len(pngs), per_page):
        batch = pngs[page_idx: page_idx + per_page]
        rows = (len(batch) + cols - 1) // cols
        canvas = Image.new("RGB", (cols * tw, rows * (th + pad)), (14, 15, 18))
        draw = ImageDraw.Draw(canvas)
        for i, fp in enumerate(batch):
            im = Image.open(fp).convert("RGB").resize((tw, th), Image.Resampling.LANCZOS)
            x, y = (i % cols) * tw, (i // cols) * (th + pad)
            canvas.paste(im, (x, y))
            draw.text((x + 10, y + th + 6), f"Slide {page_idx + i + 1:02d} ({fp.name})", fill=(215, 220, 228), font=font)
        out_file = out_prefix.parent / f"{out_prefix.name}_{page_idx // per_page + 1}.png"
        canvas.save(out_file)
        print(f"[Sheet] Saved -> {out_file}")


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx", type=Path)
    ap.add_argument("--png-dir", type=Path, default=None)
    ap.add_argument("--contact-sheet", type=Path, default=None)
    args = ap.parse_args()
    rc = audit_pptx(args.pptx.resolve())
    if args.png_dir and args.contact_sheet:
        make_contact_sheets(args.png_dir.resolve(), args.contact_sheet.resolve())
    sys.exit(rc)


if __name__ == "__main__":
    main()
