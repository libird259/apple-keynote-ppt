"""Synthetic stand-ins for mixed-language reports, specifications and short live talks."""
from types import SimpleNamespace

import numpy as np
import pytest
from pptx import Presentation

from scripts import DeckBuilder, PresentationBrief, SlideInput
from scripts.audit_motion import _screen_loss
from scripts.audit_visual import audit_visual
from scripts.exceptions import InvalidParameterError
from scripts.morph_engine import inspect_transition
from scripts.relay_qa import check_live_deck_click_discipline


def make(*items, minutes=2):
    return DeckBuilder.from_brief(PresentationBrief(
        "Review", slides_input=list(items), duration_min=minutes, product_type="research"
    ))


def test_report_reclaims_space_without_editing_body(tmp_path):
    body = "第三季度的 API 交付情况已经确认，待下次评审复核可用率与响应时间。" * 4
    deck = make(SlideInput("交付计划", summary=body, points=["本周完成", "下周复核"]))
    out = tmp_path / "report.pptx"
    deck.save(out)
    shapes = {s.text: s for s in Presentation(out).slides[0].shapes if s.has_text_frame}
    assert shapes[body].text_frame.paragraphs[0].runs[0].font.size.pt >= 18
    assert 'lang="zh-CN"' in shapes[body]._element.xml
    assert 'eaLnBrk="1"' in shapes[body]._element.xml
    assert {"交付计划", "本周完成", "下周复核"} <= shapes.keys()


def test_short_heading_can_split_but_long_heading_stays_intact():
    body = "系统按计划更新各项指标，每项指标均保留数据来源与计算方法。" * 3
    long = "后续各阶段的目标以及验收方法与数据来源"
    deck = make(SlideInput("计划"), SlideInput("验收", summary=body), SlideInput(long, summary=body))
    assert deck.direction_plan.rendered_layouts[1] == "split_feature"
    assert deck.direction_plan.rendered_layouts[2] != "split_feature"
    assert long in [s.text for s in deck.prs.slides[2].shapes if s.has_text_frame]


def test_text_locale_follows_the_brief_and_leaves_latin_copy_alone():
    brief = PresentationBrief("Report", language="zh-TW", slides_input=[
        SlideInput("Review", summary="進度與目標，預計下週確認。")
    ])
    slide = DeckBuilder.from_brief(brief).prs.slides[0]
    text = {s.text: s._element.xml for s in slide.shapes if s.has_text_frame}
    assert 'lang="zh-TW"' in text[brief.slides_input[0].summary]
    assert 'lang="zh-TW"' not in text["Review"]


def test_spec_fields_align_and_dense_rows_fall_back_intact():
    rows = [("范围", "全量数据"), ("用户反馈周期", "七个工作日")]
    dense = [(f"Key {i}", f"Value {i}") for i in range(14)]
    deck = make(SlideInput("规格", specs=rows), SlideInput("Details", specs=dense))
    first, second = deck.prs.slides
    fields = {s.text: s for s in first.shapes if s.has_text_frame}
    assert fields["全量数据"].left == fields["七个工作日"].left
    assert fields["范围"].top == fields["全量数据"].top
    assert fields["范围"].left < fields["全量数据"].left
    assert deck.direction_plan.rendered_layouts[1] == "stacked_copy"
    assert {f"{k}    {v}" for k, v in dense} <= {s.text for s in second.shapes if s.has_text_frame}


def test_impossible_timing_never_silently_cuts():
    with pytest.raises(InvalidParameterError, match="Slide 2:.*duration_min"):
        make(SlideInput("One"), SlideInput("Two"), minutes=.002)


@pytest.mark.parametrize("profile", [dict(product_type="research"), dict(occasion="academic_defense")])
def test_report_handoffs_are_real_saved_motion(tmp_path, profile):
    items = [
        SlideInput("方案", summary="计划与评审"),
        SlideInput("进度", specs=[("第一期", "完成"), ("第二期", "待评审")]),
        SlideInput("本周结果", points=["评审", "复核", "交付"]),
        SlideInput("完成量", series=[("第一期", 30), ("第二期", 10)]),
        SlideInput("下一阶段", summary="下一次评审"),
    ]
    deck = DeckBuilder.from_brief(PresentationBrief("Demo", slides_input=items, **profile))
    path = tmp_path / "report.pptx"
    deck.save(path)
    prs = Presentation(path)
    assert check_live_deck_click_discipline(path)["passed"]
    assert len(prs.slides) == len(items)
    plan = deck.direction_plan
    assert len({b.recommended_transition for b in plan.storyboard}) >= 3
    for i, beat in enumerate(plan.storyboard):
        a, b = prs.slides[i], prs.slides[i + 1]
        tr = inspect_transition(b)
        assert tr.is_morph and tr.duration_ms == beat.duration_ms
        assert beat.handoff_actor in beat.persisting_actors
        old, new = [[s for s in slide.shapes if s.name == beat.handoff_actor] for slide in (a, b)]
        assert len(old) == len(new) == 1
        assert old[0].text == new[0].text == items[i+1].title
        assert (old[0].left, old[0].top) != (new[0].left, new[0].top)
    for i, slide in enumerate(prs.slides):
        assert len({s.shape_id for s in slide.shapes}) == len(slide.shapes)
        assert len({s.name for s in slide.shapes}) == len(slide.shapes)
        for s in slide.shapes:
            if s.name.startswith("!!report_"):
                assert abs(int(s.name.split("_")[1]) - (i + 1)) <= 1


def test_report_respects_static_and_reduced_motion():
    pages = [SlideInput(k, summary="Body") for k in ("First", "Second", "Third")]
    for reduced in (True, False):
        pages[1].must_be_static = not reduced
        deck = DeckBuilder.from_brief(PresentationBrief(
            "Test", product_type="research", slides_input=pages, reduced_motion=reduced))
        assert not any(inspect_transition(s).is_morph for s in deck.prs.slides)
        assert all(len(s.shapes) == 2 for s in deck.prs.slides)


def test_offstage_text_does_not_create_a_false_alignment_warning(tmp_path):
    from PIL import Image
    from pptx.util import Inches

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    for x, y in [(1, 2), (1.1, -2)]:
        slide.shapes.add_textbox(Inches(x), Inches(y), Inches(3), Inches(1)).text = "Topic"
    slides = tmp_path / "slides"
    slides.mkdir()
    # A uniform image is sufficient to isolate the geometry-only alignment rule.
    Image.new("RGB", (400, 300), "white").save(slides / "s01.png")
    path = tmp_path / "motion.pptx"
    for top, jitter in [(-2, False), (4, True)]:
        slide.shapes[1].top = Inches(top)
        prs.save(path)
        issues = audit_visual(path, png_dir=slides)["findings"]
        assert any(f["code"] == "ALIGNMENT_JITTER" for f in issues) == jitter


def test_dark_screen_detection_is_local_to_a_stationary_workspace():
    tile = SimpleNamespace(name="!!prism_001")
    background = dict(x=6, y=1, w=2, h=4)
    left = [tile, SimpleNamespace(name="prism_1::screen", **background)]
    right = [tile, SimpleNamespace(name="prism_2::screen", **background)]
    lit = np.full((60, 100, 3), 210, dtype=np.uint8)
    dark = lit.copy()
    dark[10:50, 60:80] = 0
    assert _screen_loss(left, right, (10, 6), lit, lit, [dark]) == 1
    assert _screen_loss(left, right, (10, 6), lit, lit, [lit]) == 0
    right[1].x += 1
    assert _screen_loss(left, right, (10, 6), lit, lit, [dark]) is None
    assert _screen_loss(left, right[1:], (10, 6), lit, lit, [dark]) is None
