"""Verify plan semantics, content isolation and exact written timings."""

import json
from zipfile import ZipFile

import pytest
from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn

from scripts import ArtDirector, DeckBuilder, PresentationBrief, SlideInput, list_transitions
from scripts.exceptions import InvalidParameterError
from scripts.morph_engine import inspect_transition


def duration_ms(plan):
    return sum(round(s.estimated_hold_sec * 1000) for s in plan.slides) + sum(b.duration_ms for b in plan.storyboard)


def test_outlines_have_distinct_motivation_and_budget():
    routes = []
    for kind in ("hardware", "software", "research"):
        brief = PresentationBrief("Test", product_type=kind, motion_intensity="cinematic")
        p = ArtDirector().design(brief)
        actions = [b.recommended_transition for b in p.storyboard]
        routes.append(actions)
        assert len(actions) == 9
        assert duration_ms(p) == 300000
        assert set(actions) <= set(list_transitions()) | {"fade", "none"}
        for i, a in enumerate(actions):
            if a not in ("fade", "none"):
                assert a not in actions[max(0, i - 2) : i]
        assert p.to_dict() == ArtDirector().design(brief).to_dict()
    assert "architecture_to_product" in routes[0]
    assert "device_to_fullscreen" in routes[1]
    assert "chart_to_metric" in routes[2]
    assert len(set(map(tuple, routes))) == 3


@pytest.mark.parametrize("count,minutes", [(1, 0.01), (2, 3.333), (11, 0.04), (27, 2.17), (131, 12)])
def test_no_rounding_drift(count, minutes):
    p = ArtDirector().design(PresentationBrief("Time", target_slides=count, duration_min=minutes))
    assert all(s.estimated_hold_sec > 0 for s in p.slides)
    assert duration_ms(p) == round(minutes * 60000)
    assert sum(b.duration_ms for b in p.storyboard) <= round(minutes * 60000 * 0.35)
    p.balance_timing()
    assert duration_ms(p) == round(minutes * 60000)


@pytest.mark.parametrize("manual", [True, False])
def test_actual_pptx_fallback_timing_static_and_notes(tmp_path, manual):
    path = tmp_path / "actual.png"
    Image.new("RGB", (160, 90), "orange").save(path)
    brief = PresentationBrief(
        "客户演示",
        duration_min=0.2,
        product_type="software",
        slides_input=[
            SlideInput("首页", assets=[path], content_kind="device"),
            SlideInput("", assets=[path], content_kind="screen"),
            SlideInput("细节", content_kind="detail", assets=[path], speaker_notes="说明拖动位置。"),
            SlideInput("结论", points=["保留用户原文"], must_be_static=True),
        ],
    )
    d = DeckBuilder.from_brief(brief, cache_dir=tmp_path, auto_advance=not manual)
    p = d.direction_plan
    output = tmp_path / "result.pptx"
    d.save(output)
    with ZipFile(output) as z:
        assert [z.read(f) for f in z.namelist() if f.startswith("ppt/media/")] == [path.read_bytes()]
    slides = list(Presentation(output).slides)
    assert len(slides) == 4
    assert slides[2].notes_slide.notes_text_frame.text == "说明拖动位置。"
    assert "保留用户原文" in [s.text for s in slides[-1].shapes if s.has_text_frame]
    assert p.slides[-1].camera_move is None
    assert p.storyboard[-1].reason == "static"
    assert p.storyboard[0].handoff_actor
    assert inspect_transition(slides[1]).is_morph
    assert inspect_transition(slides[-1]).kind == "none"
    assert inspect_transition(slides[-1]).cut_intent == "static"
    assert str(tmp_path) not in json.dumps(p.to_dict(), ensure_ascii=False)
    total = 0
    for i, s in enumerate(slides):
        info = inspect_transition(s)
        assert info.kind == p.slides[i].transition_kind
        assert (info.duration_ms or 0) == (p.storyboard[i - 1].duration_ms if i else 0)
        if manual:
            assert info.adv_tm_ms is None
        else:
            nodes = list(s._element.iter(qn("p:transition")))
            assert len(nodes) == (2 if info.is_morph else 1)
            assert all(
                int(n.get("advTm")) == round(p.slides[i].estimated_hold_sec * 1000) and n.get("advClick") == "0"
                for n in nodes
            )
            total += info.adv_tm_ms + (info.duration_ms or 0)
    if not manual:
        assert total == 12000


def test_same_number_different_label_does_not_morph(tmp_path):
    chart = SlideInput("测试", content_kind="data", series=[("A", 17), ("B", 17)], unit="次")
    for key in ("B", "C"):
        metric = SlideInput("结论", metrics=["17 次"], metric_label=key, content_kind="metric")
        d = DeckBuilder.from_brief(PresentationBrief("测试", slides_input=[chart, metric]), cache_dir=tmp_path)
        beat = d.direction_plan.storyboard[0]
        assert inspect_transition(d.prs.slides[-1]).is_morph == (key == "B")
        if key == "B":
            assert beat.handoff_actor == chart.value_names()[1]
        else:
            assert not beat.handoff_actor
            assert not beat.persisting_actors


def test_stationary_subject_supplies_no_motion(tmp_path):
    src = tmp_path / "hardware.png"
    Image.new("RGB", (120, 80), "red").save(src)
    brief = PresentationBrief(
        "Study", duration_min=0.5, slides_input=[SlideInput(t, content_kind="device", assets=[src]) for t in ("A", "B")]
    )
    deck = DeckBuilder.from_brief(brief, cache_dir=tmp_path)
    beat = deck.direction_plan.storyboard[0]
    assert beat.reason == "stationary"
    assert not beat.handoff_actor
    assert inspect_transition(deck.prs.slides[1]).kind == "fade"
    assert duration_ms(deck.direction_plan) == 30000


def test_intensity_and_reduced_motion(tmp_path):
    durations = []
    for level in ("minimal", "balanced", "cinematic", "showcase"):
        d = DeckBuilder.from_brief(
            PresentationBrief(
                "Test",
                motion_intensity=level,
                slides_input=[
                    SlideInput("Data", content_kind="data", series=[("A", 43)]),
                    SlideInput("A", metrics=["43"], content_kind="metric"),
                ],
            ),
            cache_dir=tmp_path,
        )
        tr = inspect_transition(d.prs.slides[1])
        durations.append(tr.duration_ms)
        assert tr.is_morph == (level != "minimal")
    assert sorted(set(durations)) == durations


def test_component_intervals_do_not_overlap(tmp_path):
    src = tmp_path / "part.png"
    Image.new("RGBA", (180, 100), "red").save(src)
    for count in (2, 6, 8):
        brief = PresentationBrief(
            "Assembly", slides_input=[SlideInput("Layers", assets=[str(src)] * count, content_kind="architecture")]
        )
        deck = DeckBuilder.from_brief(brief, cache_dir=tmp_path)
        pieces = [sh for sh in deck.prs.slides[0].shapes if sh.name.startswith("!!asset_")]
        assert len(pieces) == count
        assert all(a.left + a.width < b.left for a, b in zip(pieces, pieces[1:]))


def test_no_invented_content(tmp_path):
    with pytest.raises(InvalidParameterError, match="slides_input"):
        DeckBuilder.from_brief(PresentationBrief("Idea only"), cache_dir=tmp_path)
    with pytest.raises(InvalidParameterError, match="nonnegative"):
        DeckBuilder.from_brief(
            PresentationBrief("Chart", slides_input=[SlideInput("A", series=[("Negative", -2)])]), cache_dir=tmp_path
        )
    with pytest.raises(FileNotFoundError):
        DeckBuilder.from_brief(
            PresentationBrief("Photo", slides_input=[SlideInput("A", assets=[tmp_path / "missing.png"])]),
            cache_dir=tmp_path,
        )
