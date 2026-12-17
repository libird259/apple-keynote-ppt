"""Exercise native relays against the saved presentation, including negative examples."""

from zipfile import ZipFile

import pytest
from PIL import Image
from pptx import Presentation

from scripts import DeckBuilder, PresentationBrief, SlideInput, audit_continuity
from scripts.exceptions import InvalidParameterError
from scripts.morph_engine import inspect_transition


def render(tmp_path, slides, *, timed=False, motion_intensity="cinematic", **kwargs):
    brief = PresentationBrief("Relay", motion_intensity=motion_intensity, slides_input=slides, **kwargs)
    deck = DeckBuilder.from_brief(brief, auto_advance=timed, cache_dir=tmp_path)
    path = tmp_path / "relay.pptx"
    deck.save(path)
    return deck.direction_plan, list(Presentation(path).slides), audit_continuity(path)


def test_editable_phrase_relays_both_directions(tmp_path):
    phrase = "旋转调速"
    items = [
        SlideInput("控制", points=[phrase, "轻按确认"], content_kind="feature"),
        SlideInput(phrase, content_kind="cover"),
        SlideInput("回顾", points=["轻按确认", phrase], content_kind="summary"),
    ]
    plan, pages, audit = render(tmp_path, items)
    assert [b.recommended_transition for b in plan.storyboard] == ["object_to_typography", "typography_to_object"]
    key = plan.storyboard[0].handoff_actor
    assert key.startswith("!!phrase_")
    assert audit["metrics"]["logical_handoffs"] == 2
    for page in pages:
        assert [s.text for s in page.shapes if s.name == key] == [phrase]
        assert inspect_transition(page).adv_tm_ms is None


@pytest.mark.parametrize("opts", [
    dict(reduced_motion=True), dict(motion_intensity="balanced"), dict(occasion="academic_defense"),
    dict(product_type="research"),
])
def test_calm_modes_do_not_promote_copy(tmp_path, opts):
    items = [SlideInput("Overview", points=["Adjust airflow"]), SlideInput("Adjust airflow")]
    plan, _, _ = render(tmp_path, items, **opts)
    assert plan.storyboard[0].transition_kind == "fade"


@pytest.mark.parametrize("first,second", [
    (SlideInput("A", points=["two", "two"]), SlideInput("two")),
    (SlideInput("A", points=["2 W"]), SlideInput("2 W")),
    (SlideInput("One", points=["Two"]), SlideInput("Two", points=["One"])),
    (SlideInput("A", points=["Dial"]), SlideInput("dial")),
    (SlideInput("A", points=["Dial"]), SlideInput("Dial", text_motion="cascade")),
    (SlideInput("A", points=["Dial"]), SlideInput("Dial", must_be_static=True)),
    (SlideInput("Dial"), SlideInput("Dial")),
])
def test_ambiguous_and_static_copy_not_bound(tmp_path, first, second):
    plan, pages, _ = render(tmp_path, [first, second])
    assert not plan.storyboard[0].handoff_actor
    assert not inspect_transition(pages[1]).is_morph
    assert not any(s.name.startswith("!!phrase_") for page in pages for s in page.shapes)


def test_handoff_and_closing_use_real_pictures(tmp_path):
    hero, dial = tmp_path / "hero.png", tmp_path / "dial.png"
    for file, color in [(hero, "red"), (dial, "blue")]:
        Image.new("RGB", (360, 240), color).save(file)
    items = [
        SlideInput("Fan", assets=[hero], content_kind="product"),
        SlideInput("Airflow", assets=[hero], content_kind="product"),
        SlideInput("Control", assets=[hero, dial], content_kind="handoff"),
        SlideInput("Dial", assets=[dial], content_kind="detail"),
        SlideInput("Done", assets=[dial], content_kind="closing"),
    ]
    plan, pages, audit = render(tmp_path, items, timed=True, duration_min=0.4)
    assert plan.rendered_layouts[2::2] == ["photo_handoff", "photo_close"]
    assert plan.storyboard[0].recommended_transition == "infinite_push_in"
    assert audit["metrics"]["logical_handoffs"] == 4
    assert audit["metrics"]["12_trajectory_collision_count"] == 0
    assert plan.storyboard[1].handoff_actor != plan.storyboard[2].handoff_actor
    assert len(pages) == 5
    assert sum(t.adv_tm_ms + (t.duration_ms or 0) for t in map(inspect_transition, pages)) == 24000
    with ZipFile(tmp_path / "relay.pptx") as z:
        assert {z.read(f) for f in z.namelist() if f.startswith("ppt/media/")} == {
            hero.read_bytes(), dial.read_bytes()
        }


def test_handoff_requires_distinct_inputs(tmp_path):
    for assets in ([], ["photo.png"], ["photo.png", "photo.png"]):
        with pytest.raises(InvalidParameterError, match="two distinct pictures"):
            render(tmp_path, [SlideInput("Wrong", assets=assets, content_kind="handoff")])


def test_long_phrase_preserves_copy_without_reflowing_in_motion(tmp_path):
    label = "很长的中文说明文字无法完整地放到同一行里"
    plan, pages, _ = render(tmp_path, [
        SlideInput("选择", points=[label, "下一步"], content_kind="feature"),
        SlideInput(label, content_kind="closing"),
    ])
    assert plan.storyboard[0].reason == "phrase_reflow"
    assert inspect_transition(pages[1]).kind == "fade"
    for page in pages:
        assert sum(s.has_text_frame and s.text == label for s in page.shapes) == 1


def test_shared_product_has_priority_over_a_repeated_phrase(tmp_path):
    file = tmp_path / "fan.png"
    Image.new("RGB", (320, 240), "green").save(file)
    plan, pages, _ = render(tmp_path, [
        SlideInput("Fan", points=["Dial"], assets=[file], content_kind="product"),
        SlideInput("Dial", assets=[file], content_kind="feature"),
    ])
    assert plan.storyboard[0].handoff_actor.startswith("!!asset_")
    assert not any(s.name.startswith("!!phrase_") for page in pages for s in page.shapes)
