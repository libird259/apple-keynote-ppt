"""AeroCore S1, Graphite. Generate the editable deck on any platform."""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

from scripts import DeckBuilder
from scripts.motion_timeline import MotionTimeline, TimelineAction, TimingRelation
from scripts.powerpoint_com import run_com_pipeline
from scripts.product_stage import GRAPHITE, insert_studio_clip, product_pose, stage_transition

BEATS = [
    ("hero", "AeroCore S1", "风从哪里来？", "AIRFLOW    /    01", .83, 2.52, 52),
    ("spread", "六层结构", "从底座到顶盖，逐层展开。", "ASSEMBLY    /    02", .83, .65, 42),
    ("impeller", "九片弧叶", "叶轮旋转，空气沿曲面向外流动。", "IMPELLER    /    03", .83, 2.53, 49),
    ("heat_sink", "铜芯散热", "48 片铜鳍，增加散热面积。", "THERMAL    /    04", 8.73, 2.54, 46),
    ("return", "环形出风", "56 道格栅，沿机身一圈排开。", "ENCLOSURE    /    05", 8.09, 2.54, 46),
]


def build(path, *, movie=True, reduced=False):
    deck = DeckBuilder("AeroCore S1 · 石墨", reduced_motion=reduced, allow_bridge_slides=False,
                       cache_dir=path.parent / ".cache")
    for i, (pose, headline, copy, label, x, y, size) in enumerate(BEATS):
        s = deck.new_slide(notes=f"{headline}。{copy} 本产品为工业设计概念演示。", bg="06090F")
        product_pose(deck, s, pose)
        tone = "FFB17C" if pose == "heat_sink" else "83C9F7"
        text = [
            deck.text(s, x, y, 4.4, .36, label, size=12, color=tone, char_sp=195,
                      bold=True, name=f"index_{i}"),
            deck.text(s, x, y+.45, min(5.4, deck.sw-x), 1.1, headline, size=size,
                      color="F3F6FC", bold=True, name=f"headline_{i}"),
            deck.text(s, x, y+1.60, min(5.1, deck.sw-x), .86, copy, size=18,
                      color="CCD6E5", name=f"caption_{i}"),
        ]
        stage_transition(deck, s, pose, text=text[1:] if i == 0 else text)
    if movie and not reduced:
        insert_studio_clip(deck, GRAPHITE / "arc.mp4", GRAPHITE / "lead.png", milliseconds=4000,
                           notes="Blender 三维运镜，自动播放四秒。")
    s = deck.new_slide(bg="06090F", notes="AeroCore S1。概念产品，屏幕读数仅为示例。")
    s.shapes.add_picture(str(GRAPHITE / "land.png"), 0, 0, deck.prs.slide_width, deck.prs.slide_height)
    title = deck.text(s, .84, 2.83, 5.28, 1.1, "AeroCore S1", size=52, color="F5F7FF", bold=True)
    sub = deck.text(s, .84, 4.04, 4.7, .55, "风，藏在细节里。", size=21, color="DBE7F5")
    if not movie or reduced:
        deck.set_transition(s, kind="fade", dur=350)
    if not reduced:
        tl = MotionTimeline(slide_index=deck._slide_num(s))
        for offset, shape in enumerate((title, sub)):
            tl.add_action(TimelineAction(shape.shape_id, duration=540, delay=135 if offset else 0,
                                         distance=.012, relation=TimingRelation.WITH_PREVIOUS))
        tl.apply_to_slide(s)
    path.parent.mkdir(parents=True, exist_ok=True)
    deck.save(path)
    return path


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--out-dir", type=Path, default=Path("build/graphite"))
    parser.add_argument("--native-only", action="store_true", help="Omit the Blender clip")
    parser.add_argument("--reduced", action="store_true", help="Use short fades without camera motion")
    parser.add_argument("--export", action="store_true", help="Render via Windows PowerPoint")
    args = parser.parse_args()
    stem = "graphite" + ("_reduced" if args.reduced else "_native" if args.native_only else "")
    src = build(args.out_dir / f"{stem}.pptx", movie=not args.native_only, reduced=args.reduced)
    if args.export:
        run_com_pipeline(src, export_png_dir=args.out_dir / f"{stem}_png",
                         export_mp4_path=src.with_suffix(".mp4"), default_slide_duration=1.45,
                         mp4_resolution=1080, mp4_fps=60, mp4_quality=96, use_timings=True)
    print(src)
