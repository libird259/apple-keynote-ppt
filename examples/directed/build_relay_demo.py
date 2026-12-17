"""Build a 16-slide Chinese product launch with native photo, metric and phrase handoffs."""

import argparse
import json
import sys
from pathlib import Path

repo = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(repo))
from scripts import DeckBuilder, PresentationBrief, SlideInput, audit_continuity
from scripts.continuity_engine import save_live_copy


def build(root):
    root.mkdir(exist_ok=True, parents=True)
    img = repo / "assets" / "assembly"
    hero = img / "hero_three_quarter.png"
    dial = img / "top_control_closeup.png"
    plates = [img / f"plate_{p}.png" for p in ("foot", "board", "copper", "rotor", "grille", "dial")]

    def shot(title, kind, *images, **kw):
        return SlideInput(title, content_kind=kind, assets=list(images), **kw)

    sample = "概念产品 · 演示数据"
    low = dict(metrics=["2 W"], metric_label="低档", summary=sample)
    items = [
        shot("AEROCORE S1", "cover", hero, summary="桌面风扇概念设计"),
        shot("风，从侧面进来", "product", hero),
        shot("顶部，留给指尖", "handoff", hero, dial),
        shot("轻转外圈", "detail", dial, detail_zoom=1.02, focus=(0.49, 0.48)),
        shot("读数就在眼前", "detail", dial, detail_zoom=1.43, focus=(0.51, 0.48), summary=sample),
        shot("一眼看全", "detail", dial, detail_zoom=1.06, focus=(0.47, 0.48), summary="风速、温度和噪声"),
        shot("表盘之下", "assembly", *plates),
        shot("六个部件，逐层展开", "architecture", *plates),
        shot("合在一处", "assembly", *plates),
        shot("三档功耗", "data", series=[("低档", 2), ("中档", 4), ("高档", 7)], unit="W", summary=sample),
        shot("低档功耗", "metric", **low),
        shot("一缕轻风", "product", hero, **low),
        shot("指尖的控制", "feature", hero, points=["旋转调速", "轻按确认"]),
        shot("旋转调速", "mechanism", points=["轻转外圈", "看清当前档位"]),
        shot("日常操作", "summary", points=["旋转调速", "轻按确认", "让风留在手边"]),
        shot("让风留在手边", "closing", hero, summary="AEROCORE S1"),
    ]
    brief = PresentationBrief("AEROCORE S1", product_type="hardware", motion_intensity="cinematic",
                              duration_min=1, slides_input=items)
    deck = DeckBuilder.from_brief(brief, auto_advance=True, cache_dir=root / ".cache")
    ppt = root / "fan.pptx"
    deck.save(ppt)
    save_live_copy(ppt, root / "fan-live.pptx")
    (root / "plan.json").write_text(
        json.dumps(deck.direction_plan.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print(audit_continuity(ppt, out_json=root / "continuity.json")["metrics"])


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out-dir", type=Path, default=repo / "build" / "relay_demo")
    build(parser.parse_args().out_dir)
