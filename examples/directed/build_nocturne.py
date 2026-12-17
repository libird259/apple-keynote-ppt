"""Build a native title landing from a finished 16:9 NOCTURNE studio directory."""
import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from scripts import DeckBuilder
from scripts.powerpoint_com import run_com_pipeline


def build(studio, out, export=False):
    out.mkdir(exist_ok=True, parents=True)
    deck = DeckBuilder("NOCTURNE", bg="04070C")
    deck.studio_reveal(studio, "夜航\nNOCTURNE", auto_advance=True, hold_ms=2800,
                       notes="概念演示。镜头素材来自仓库内的三维模型。")
    pptx = out / "nocturne.pptx"
    deck.save(pptx)
    live = DeckBuilder("NOCTURNE", bg="04070C")
    live.studio_reveal(studio, "夜航\nNOCTURNE", notes="概念演示。镜头素材来自仓库内的三维模型。")
    live.save(out / "nocturne-live.pptx")
    still = DeckBuilder("NOCTURNE", reduced_motion=True)
    still.studio_reveal(studio, "夜航\nNOCTURNE")
    still.save(out / "nocturne-still.pptx")
    if export:
        run_com_pipeline(pptx, export_png_dir=out / "png", export_mp4_path=out / "office.mp4",
                         mp4_resolution=1080, mp4_fps=60, mp4_quality=96, use_timings=True)
    return pptx


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--studio", type=Path, required=True)
    parser.add_argument("--out-dir", type=Path, default=ROOT / "build" / "nocturne")
    parser.add_argument("--export", action="store_true")
    args = parser.parse_args()
    print(build(args.studio, args.out_dir, args.export))
