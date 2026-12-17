"""Reproduce the 16-slide 3.1.1 regression demo with the bundled fan artwork."""

import argparse
import json
import sys
from pathlib import Path

repo = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(repo))
from scripts import DeckBuilder, PresentationBrief, audit_continuity
from scripts import SlideInput as S
from scripts.continuity_engine import save_live_copy

img = repo / "assets" / "assembly"
hero = img / "hero_three_quarter.png"
dial = img / "top_control_closeup.png"
parts = [img / ("plate_" + name + ".png") for name in ("foot", "board", "copper", "rotor", "grille", "dial")]


def view(title, kind, asset, **kw):
    return S(title, content_kind=kind, assets=asset if isinstance(asset, list) else [asset], **kw)


slides = [
    view("一台桌面风扇", "product", hero),
    view("侧面的进风口", "feature", hero),
    view("表盘上的数字", "detail", dial, focus=(0.47, 0.48), detail_zoom=1.06),
    view("把读数放大", "detail", dial, focus=(0.53, 0.48), detail_zoom=1.45),
    view("向左平移", "detail", dial, focus=(0.41, 0.48), detail_zoom=1.45),
    view("看清整个表盘", "detail", dial, focus=(0.47, 0.48), detail_zoom=1.06),
    view("从外壳到内部", "assembly", parts),
    view("六个部件", "architecture", parts),
    view("重新装回去", "assembly", parts),
    S(
        "三个档位的功耗",
        content_kind="data",
        series=[("低档", 2), ("中档", 4), ("高档", 7)],
        unit="W",
        summary="演示数据",
    ),
    S("低档功耗", content_kind="metric", metric_label="低档", metrics=["2 W"], summary="演示数据"),
    view("回到桌面", "closing", hero),
    S("从两步开始", content_kind="mechanism", points=["旋转外圈，调节风速。", "轻按表盘，确认当前档位。"]),
    S("手边的控制", content_kind="feature", points=["外圈调节风速", "表盘显示当前读数"]),
    S("三个操作要点", content_kind="summary", points=["转动外圈", "查看读数", "按下确认"]),
    S("一台桌面风扇", content_kind="closing", points=["可编辑的产品演示", "示例素材与数据仅用于动效测试"]),
]


def build(root):
    root.mkdir(exist_ok=True, parents=True)
    brief = PresentationBrief(
        "桌面风扇", product_type="hardware", motion_intensity="cinematic", duration_min=64 / 60, slides_input=slides
    )
    deck = DeckBuilder.from_brief(brief, auto_advance=True, cache_dir=root / ".cache")
    ppt = root / "fan.pptx"
    deck.save(ppt)
    save_live_copy(ppt, root / "fan-live.pptx")
    (root / "plan.json").write_text(
        json.dumps(deck.direction_plan.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print(audit_continuity(ppt)["metrics"])


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out-dir", type=Path, default=repo / "build" / "camera_demo")
    build(parser.parse_args().out_dir)
