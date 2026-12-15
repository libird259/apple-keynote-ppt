"""Backward-compatible CLI & module wrapper (`audit_pptx.py`) for v2 3-tier QA."""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

if not __package__:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
    __package__ = "scripts"

from .audit_structure import audit_structure
from .audit_visual import make_contact_sheets


def audit_pptx(pptx_path: Path) -> int:
    """Run Tier 1 structural & Morph audit, print summary, and return 0 on pass / 1 on error."""
    res = audit_structure(pptx_path)
    sw, sh = res.get("canvas_in", [13.333, 7.5])
    print(f"[Audit] {pptx_path.name} | {res.get('slides', 0)} slides | Canvas {sw:.3f}\" x {sh:.3f}\"")
    for mp in res.get("morph_pairs", []):
        heroes = mp["heroes"]
        print(f"  Morph S{mp['from']:02d}->S{mp['to']:02d}: {len(heroes)} hero anchors ({', '.join(heroes[:8])}{'...' if len(heroes) > 8 else ''})")
    for f in res.get("findings", []):
        tag = "[ERROR]" if f["severity"] == "error" else ("[WARN]" if f["severity"] == "warning" else "[INFO]")
        print(f"  {tag} {f['code']}: {f['message']}")
    if res["passed"]:
        print(f"[Audit] PASSED ({res['warnings']} warnings, 0 errors)")
        return 0
    return 1


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx", type=Path)
    ap.add_argument("--png-dir", type=Path, default=None)
    ap.add_argument("--contact-sheet", type=Path, default=None)
    args = ap.parse_args()
    rc = audit_pptx(args.pptx.resolve())
    if args.png_dir and args.contact_sheet:
        sheets = make_contact_sheets(args.png_dir.resolve(), args.contact_sheet.resolve())
        for s in sheets:
            print(f"[Sheet] Saved -> {s}")
    sys.exit(rc)


if __name__ == "__main__":
    main()
