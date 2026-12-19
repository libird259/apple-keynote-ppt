"""Synthetic stand-ins for mixed-language reports, specifications and short live talks."""
from types import SimpleNamespace

import numpy as np
import pytest
from pptx import Presentation

from scripts import DeckBuilder, PresentationBrief, SlideInput
from scripts.audit_motion import _screen_loss
from scripts.exceptions import InvalidParameterError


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
