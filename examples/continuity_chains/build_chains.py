"""Continuity Chains Example: Demonstrating `deck.transition`, `deck.handoff`, and `deck.sequence`."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from scripts import DeckBuilder, MotionIntensity, audit_continuity
from scripts.powerpoint_com import is_powerpoint_available, run_com_pipeline
from scripts.qa_runner import run_qa


def build_chains(out_dir: Path, *, use_com: bool = False) -> dict[str, object]:
    out_dir.mkdir(parents=True, exist_ok=True)
    deck = DeckBuilder(
        "Continuity Chains API Demonstration",
        theme="keynote_dark",
        motion_intensity=MotionIntensity.CINEMATIC,
        allow_bridge_slides=True,
        cache_dir=out_dir / ".cache",
    )

    # 1. Multi-scene continuous sequence with auto-advancing Bridge Slide (`advance="single_click"`)
    scenes = deck.sequence(
        scenes=[
            {"title": "01 / Product Arrival", "actor": "core_unit", "effect": "hero_to_feature"},
            {"title": "02 / Internal View", "actor": "core_unit", "effect": "infinite_push_in"},
            {"title": "Bridge / Smooth Zoom", "actor": "core_unit", "effect": "device_to_fullscreen", "is_bridge": True, "duration_ms": 420},
            {"title": "03 / Fullscreen Canvas", "actor": "core_unit", "effect": "device_to_fullscreen"},
        ],
        mode="continuous",
        advance="single_click",
    )

    # 2. Direct 1-to-N radial handoff from last slide of sequence
    sa, sb, _ = deck.handoff(
        source_actor="core_unit",
        target_actors=["mic_array", "copper_sink", "stator_fan", "thread_rf"],
        effect="radial_explode",
        source_slide=scenes[-1],
        stagger_ms=65,
        title_a="03 / Fullscreen Canvas",
        title_b="04 / Subsystem Explode",
    )

    # 3. Converge back into unified device using explicit transition()
    deck.transition(
        source=sb,
        target=None,
        effect="magnetic_assembly",
        actor="core_unit",
        duration_ms=1100,
        title_a="04 / Subsystem Explode",
        title_b="05 / Magnetic Reassembly",
    )

    pptx_path = out_dir / "continuity_chains_demo.pptx"
    deck.save(pptx_path)

    com_rep = None
    png_dir = None
    mp4_path = None
    if use_com and is_powerpoint_available():
        png_dir = out_dir / "renders" / "slides_png"
        mp4_path = out_dir / "renders" / "continuity_chains_demo.mp4"
        com_rep = run_com_pipeline(
            pptx_path,
            export_png_dir=png_dir,
            export_mp4_path=mp4_path,
            default_slide_duration=2.0,
            use_timings=True,
            verify_slideshow=True,
        )

    cont = audit_continuity(pptx_path, out_json=out_dir / "continuity_audit.json")
    qa = run_qa(pptx_path, out_dir=out_dir / "qa", png_dir=png_dir, mp4_path=mp4_path)
    manifest = {
        "logical_map": deck.logical_page_manifest(),
        "continuity": cont,
        "qa_status": qa["status"],
        "com_report": com_rep,
    }
    (out_dir / "manifest.json").write_text(json.dumps(manifest, indent=2, ensure_ascii=False), encoding="utf-8")
    return manifest


def main() -> None:
    ap = argparse.ArgumentParser(description="Build Continuity Chains API demo.")
    ap.add_argument("--out-dir", type=Path, default=Path(__file__).resolve().parent)
    ap.add_argument("--no-com", action="store_true")
    args = ap.parse_args()
    res = build_chains(args.out_dir.resolve(), use_com=not args.no_com)
    print(f"[Chains] physical={res['logical_map']['physical_slide_count']} bridges={res['logical_map']['bridge_count']} rate={res['continuity']['metrics']['1_subject_continuity_rate']} qa={res['qa_status']}")


if __name__ == "__main__":
    main()
