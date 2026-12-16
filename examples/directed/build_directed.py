"""Three short films rendered through the public director API, with no per-page animation calls."""

import argparse
import json
import math
import sys
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))

from scripts import DeckBuilder, PresentationBrief, SlideInput, get_transition_spec, list_transitions
from scripts.assembly import PARTS
from scripts.audit_structure import audit_structure
from scripts.powerpoint_com import run_com_pipeline
from scripts.product_stage import GRAPHITE


def draw_screen(out):
    """Make the software example's source artwork in editable PowerPoint shapes."""
    deck = DeckBuilder(theme="liquid_glass", cache_dir=out / ".cache")
    s = deck.new_slide(bg="0B0D1C")
    deck.glow(s, 7.55, 3.85, 7, "5831BE", alpha=34, slot=1)
    deck.text(s, 0.74, 0.55, 4, 0.6, "Sona", size=26, bold=True)
    deck.text(s, 9.1, 0.68, 3.5, 0.4, "STEREO    /    48 kHz", size=13, color="BDBAD9", align="r")
    for i in range(125):
        x = 0.81 + i * 0.094
        t = i / 124
        h = (
            0.12
            + (1.95 + 1.66 * math.sin(t * math.pi * 3.4) ** 2)
            * (0.14 + 0.86 * math.cos(53 * t) ** 2)
            * math.sin(math.pi * t) ** 0.6
        )
        deck.rect(s, x, 3.57 - h / 2, 0.05, h, radius=0.025, fill=("9DF6FD", "8674FB") if i <= 68 else "504D77")
    deck.rect(s, 7.19, 1.67, 0.025, 3.84, radius=0, fill="FFFFFF")
    deck.text(s, 5.2, 5.83, 4, 0.7, "00:18.64", size=32, bold=True, align="c")
    deck.text(s, 5.2, 6.59, 4, 0.36, "NIGHT TRAIN", size=11, char_sp=300, color="BDBAD9", align="c")
    source = out / "screen.pptx"
    deck.save(source)
    run_com_pipeline(source, export_png_dir=out / "screen", png_width=1920, png_height=1080)
    return out / "screen/s01.png"


def briefs(screen):
    parts = [str(GRAPHITE / f"plate_{name}.png") for name in PARTS]
    hero = [str(GRAPHITE / "plate_whole.png")]
    hardware = [
        SlideInput("AeroCore S1", "风从哪里来？", assets=parts, content_kind="assembly"),
        SlideInput("六层结构", assets=parts, content_kind="architecture"),
        SlideInput("九片弧叶", "叶轮把空气向外推。", assets=[parts[3]], content_kind="feature"),
        SlideInput("铜鳍散热", "热量沿铜芯向外传导。", assets=[parts[2]], content_kind="product"),
        SlideInput(
            "环形出风",
            "空气穿过机身四周的格栅。",
            assets=hero,
            content_kind="detail",
            focus=(0.5, 0.63),
            detail_zoom=1.93,
        ),
        SlideInput("AeroCore S1", "石墨版概念设计", assets=hero, content_kind="product"),
    ]
    yield (
        "hardware",
        PresentationBrief(
            "AeroCore S1",
            duration_min=16 / 60,
            product_type="hardware",
            motion_intensity="cinematic",
            slides_input=hardware,
        ),
    )
    image = [str(screen)]
    software = [
        SlideInput("Sona", "用波形定位声音。", assets=image, content_kind="device"),
        SlideInput("", assets=image, content_kind="screen"),
        SlideInput("定位到瞬间", "拖动播放线，找到剪辑点。", assets=image, content_kind="detail", focus=(0.54, 0.53)),
        SlideInput("从这里剪开。", content_kind="closing"),
    ]
    yield (
        "software",
        PresentationBrief(
            "Sona", duration_min=9 / 60, product_type="software", motion_intensity="cinematic", slides_input=software
        ),
    )
    counts = Counter(get_transition_spec(t).duration_ms for t in list_transitions())
    mode, n = counts.most_common(1)[0]
    rows = [(f"{k / 1000:.2f} 秒", v) for k, v in sorted(counts.items())]
    research = [
        SlideInput("转场节奏有多集中？", f"样本为 {sum(counts.values())} 个预设的默认时长。", content_kind="cover"),
        SlideInput("默认转场时长分布", series=rows, unit="种", content_kind="data"),
        SlideInput(
            f"时长为 {mode / 1000:.2f} 秒的预设",
            metrics=[f"{n} 种"],
            metric_label=f"{mode / 1000:.2f} 秒",
            content_kind="metric",
        ),
        SlideInput(
            "怎么解读？",
            "这里统计的是预设时长。",
            points=["实际放映时长还受阅读停留和播放器影响。"],
            must_be_static=True,
            content_kind="closing",
        ),
    ]
    yield (
        "research",
        PresentationBrief(
            "预设时长分布",
            duration_min=12 / 60,
            occasion="academic_defense",
            product_type="research",
            slides_input=research,
        ),
    )


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--out-dir", type=Path, default=ROOT / "build/directed")
    ap.add_argument("--export", action="store_true")
    ap.add_argument("--redraw-screen", action="store_true")
    args = ap.parse_args()
    out = args.out_dir.resolve()
    out.mkdir(exist_ok=True, parents=True)
    screen = draw_screen(out) if args.redraw_screen else Path(__file__).with_name("sona.png")
    for name, brief in briefs(screen):
        timed = DeckBuilder.from_brief(brief, auto_advance=True, cache_dir=out / ".cache")
        deck = out / f"{name}.pptx"
        timed.save(deck)
        DeckBuilder.from_brief(brief, cache_dir=out / ".cache").save(out / f"{name}_live.pptx")
        report = timed.direction_plan.to_dict()
        (out / f"{name}.json").write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf8")
        assert audit_structure(deck)["passed"]
        print(name, report["rhythm_summary"], flush=True)
        if args.export:
            run_com_pipeline(
                deck,
                export_png_dir=out / name,
                png_width=1280,
                png_height=720,
                export_mp4_path=out / f"{name}.mp4",
                mp4_resolution=1080,
                mp4_fps=60,
                mp4_quality=96,
                use_timings=True,
            )


if __name__ == "__main__":
    main()
