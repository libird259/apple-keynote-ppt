"""Regression checks for legacy callers and data loss during automatic layout."""

import pytest

from scripts import DeckBuilder, PresentationBrief, SlideInput
from scripts.exceptions import InvalidParameterError


def build(tmp_path, *pages):
    brief = PresentationBrief(
        "Measurements", product_type="research", occasion="technical_talk",
        slides_input=[SlideInput("Overview"), *pages, SlideInput("Conclusion")],
        allow_bridge_slides=False,
    )
    return DeckBuilder.from_brief(brief, cache_dir=tmp_path).prs


def visible(prs, index):
    return [s for s in prs.slides[index].shapes if s.has_text_frame and
            s.left < prs.slide_width and s.left + s.width > 0 and
            s.top < prs.slide_height and s.top + s.height > 0]


def test_legacy_positional_slide_input():
    old = SlideInput("View", "", [], [], [], ["view.jpg"], "device", True, "notes")
    assert (old.assets, old.content_kind, old.must_be_static, old.speaker_notes, old.table) == (
        ["view.jpg"], "device", True, "notes", [],
    )


@pytest.mark.parametrize("extra", [
    {"assets": ["image.jpg"]}, {"series": [("Q1", 1)]}, {"text_motion": "spring"},
    {"table": [[], [" "]]}, {"table": [["A", "B"]] * 40},
])
def test_no_silent_table_loss_or_clipping(tmp_path, extra):
    args = {"table": [["Item", "Count"], ["A", "2"]], **extra}
    with pytest.raises(InvalidParameterError, match="(?i)table"):
        build(tmp_path, SlideInput("Results", **args))


@pytest.mark.parametrize("args", [
    {"metrics": ["42 ms", "66 ms"]},
    {"table": [["Type", "Value"], ["A", "2"]], "metrics": ["42 ms"]},
    {"table": [["Type", "Value", "Unit", "Class"], ["B", "4", "ms", "A"]]},
])
def test_specs_survive_layout(tmp_path, args):
    prs = build(tmp_path, SlideInput("Results", specs=[("Sentinel", "Good")], **args))
    copy = " ".join(s.text for s in visible(prs, 1))
    assert all(copy.count(key) == 1 for key in ("Results", "Sentinel", "Good"))
    assert sum(s.has_table for s in prs.slides[1].shapes) == int("table" in args)


def test_table_without_title(tmp_path):
    prs = build(tmp_path, SlideInput("", table=[["Part", "Count"], ["B", "4"]]))
    assert any(s.has_table and s.table.cell(1, 1).text == "4" for s in prs.slides[1].shapes)


def test_standalone_value_is_not_repeated_in_corner(tmp_path):
    prs = build(tmp_path, SlideInput("First", points=["Before", "42 ms"]),
                SlideInput("Next", points=["After", "42 ms"]))
    names = [[s.name for s in visible(prs, i) if s.text.strip() == "42 ms"] for i in (1, 2)]
    assert len(names[0]) == 1 and names[0] == names[1]


@pytest.mark.parametrize(("left", "right", "same"), [
    ("42 S", "42 s", False), ("42 H", "42 h", False),
    ("0.0000001 s", "0.0000002 s", False), ("42.00 seconds", "42 秒", True),
])
def test_quantity_case_and_precision(left, right, same):
    from scripts.semantic_relay import match_adjacent_slides

    match = match_adjacent_slides(SlideInput("A", metrics=[left]), SlideInput("B", metrics=[right]))
    assert (match.kind == "quantity") is same
