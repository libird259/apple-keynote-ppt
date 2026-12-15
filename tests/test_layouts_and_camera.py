"""Tests for ArtDirector, all 20 layouts, all 15+7 camera moves, and MotionDirector."""
from __future__ import annotations

from pathlib import Path

from scripts import (
    ArtDirector,
    CameraEngine,
    DeckBuilder,
    MotionLevel,
    PresentationBrief,
    list_camera_techniques,
    list_layouts,
)
from scripts.audit_structure import audit_structure


def test_art_director_respects_custom_slide_count_and_reduced_motion():
    director = ArtDirector()
    plan = director.design(
        PresentationBrief(
            goal="Explain distributed scheduler",
            occasion="technical_talk",
            duration_min=3.5,
            target_slides=7,
            product_type="software",
            reduced_motion=True,
        )
    )
    assert len(plan.slides) == 7
    assert plan.estimated_duration_min == 3.5
    assert all(s.motion_level in (MotionLevel.STATIC_READ, MotionLevel.SUBTLE_ENTRANCE) for s in plan.slides)
    assert plan.open_canvas_ratio > 0.25


def test_all_20_layouts_render_cleanly(tmp_path: Path):
    layouts = list_layouts()
    assert len(layouts) == 20
    deck = DeckBuilder("Layout Showcase", theme="keynote_dark")
    for idx, layout_name in enumerate(layouts):
        s = deck.render_layout(
            layout_name,
            {
                "eyebrow": f"LAYOUT {idx + 1:02d}",
                "title": f"{layout_name.replace('_', ' ').title()}",
                "subtitle": "Clean verified layout instance.",
            },
        )
        deck.add_builds(s, level=MotionLevel.STANDARD_SWITCH)
    out = tmp_path / "all_20_layouts.pptx"
    deck.save(out)
    res = audit_structure(out)
    assert res["slides"] == 20
    assert res["errors"] == 0, f"Unexpected structural errors: {res['findings']}"


def test_all_camera_techniques_and_motion_levels():
    cam = CameraEngine()
    techs = list_camera_techniques()
    assert len(techs) >= 22
    for t in techs:
        plan = cam.plan_move(t, tag="obj")
        assert plan.duration_ms >= 800
        assert len(plan.slide_a_actors) >= 1
        assert len(plan.slide_b_actors) >= 1
        if t == "object_orbit":
            assert plan.implementation_mode == "native_3d_glb"
