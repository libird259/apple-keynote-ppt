"""Rebuild the Sona native timing study, optionally including the Cycles insert."""

import argparse
import math
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from scripts import DeckBuilder
from scripts.morph_engine import set_slide_dwell
from scripts.powerpoint_com import run_com_pipeline
from scripts.product_stage import insert_studio_clip

AMBER = "FF933C"


def score(deck, relay):
    pages = []
    for head in (1.01, 6.64, 12.27) if relay else (12.27,):
        page = deck.new_slide()
        pages.append(page)
        for i in range(117):
            x = i / 116
            level = 0.15 + sum(
                a * math.exp(-(((x - u) / spread) ** 2))
                for u, a, spread in [
                    (0.18, 1.15, 0.06),
                    (0.32, 0.46, 0.1),
                    (0.48, 1.62, 0.08),
                    (0.65, 0.78, 0.05),
                    (0.83, 1.23, 0.067),
                ]
            )
            h = 0.085 + 1.65 * level * (0.68 + 0.19 * math.sin(i * 1.77) + 0.13 * math.cos(i * 0.81))
            deck.rect(page, 1.04 + 11.254 * x - 0.022, 3.75 - h / 2, 0.044, h, fill="989593", radius=0.5)
        playhead = deck.rect(page, head, 1.85, 0.054, 3.8, fill=AMBER, radius=0.5, name="!!playhead")
    if not relay:
        deck.sweep(page, playhead, [1.01, 6.64], [900, 900], highlights=list(page.shapes)[:-1], color="FF752D")
        set_slide_dwell(page, 2120)
        return
    set_slide_dwell(pages[0], 300)
    deck.carry_across(pages, "playhead", [900, 900], settle_ms=320)


def build(studio=None, relay=False):
    d = DeckBuilder("Sona Dial", bg="060606")
    title = d.new_slide()
    d.kinetic_title(title, "听见每一拍", style="tracking", size=88, accent=AMBER, stagger_ms=84)
    set_slide_dwell(title, 1850)
    score(d, relay)
    page = d.new_slide()
    d.kinetic_title(
        page,
        ["轻轻一转", "对准节拍"],
        box=(1, 2.29, 11.333, 2.92),
        style="spring",
        duration_ms=840,
        stagger_ms=265,
        size=75,
        accent=AMBER,
    )
    set_slide_dwell(page, 1980)
    if studio:
        insert_studio_clip(d, studio / "dolly.mp4", studio / "dolly_0000.png", milliseconds=4000)
        close = d.new_slide()
        close.shapes.add_picture(str(studio / "dolly_0239.png"), 0, 0, d.prs.slide_width, d.prs.slide_height)
        d.kinetic_title(
            close, ["Sona", "Dial"], box=(1.74, 2.51, 4.3, 2.48), size=72, align="l", accent=AMBER, stagger_ms=136
        )
        set_slide_dwell(close, 2090)
    return d


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--studio", type=Path, help="4 s dolly render directory, 240 frames at 60 fps")
    ap.add_argument("--out-dir", type=Path, default=ROOT / "build/sona")
    ap.add_argument("--relay", action="store_true", help="Use three physical poses for the playhead")
    ap.add_argument("--export", action="store_true")
    args = ap.parse_args()
    folder = args.out_dir.resolve()
    folder.mkdir(exist_ok=True, parents=True)
    stem = "sona" if args.studio else "sona-native"
    path = folder / (stem + ".pptx")
    if args.relay:
        path = folder / (stem + "-relay.pptx")
        stem += "-relay"
    build(args.studio, args.relay).save(path)
    print(path, flush=True)
    if args.export:
        run_com_pipeline(
            path,
            export_png_dir=folder / stem,
            png_width=1280,
            png_height=720,
            export_mp4_path=folder / (stem + "-office.mp4"),
            mp4_resolution=1080,
            mp4_fps=60,
            mp4_quality=96,
            use_timings=True,
        )
