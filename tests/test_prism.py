import json
from io import BytesIO
from types import SimpleNamespace

import numpy as np
import pytest
from PIL import Image
from pptx import Presentation

from scripts import DeckBuilder, PresentationBrief, SlideInput
from scripts.audit_motion import track_prism
from scripts.exceptions import InvalidParameterError
from scripts.morph_engine import inspect_transition
from scripts.prism_pipeline import build


def screen(path, x=30, w=100, *, twin=False, flat=False):
    canvas = Image.new("RGB", (400, 240), "#0d0d12")
    tile = Image.new("RGB", (w, w), "#9933EE")
    if not flat:
        tile.paste("#EE3377", (0, 0, w // 2, w))
    canvas.paste(tile, (x, 25))
    if twin:
        canvas.paste(tile, (210, 25))
    canvas.save(path)
    return SlideInput("", assets=[str(path)], content_kind="interface")


def make(items, timed=True, **kw):
    return DeckBuilder.from_brief(
        PresentationBrief("Test", slides_input=items, duration_min=0.25, **kw), auto_advance=timed
    )


def test_relay_independent_media_and_chain(tmp_path):
    items = [screen(tmp_path / f"s{i}.png", *bounds) for i, bounds in enumerate([(30, 100), (170, 180), (55, 145)])]
    deck = make(items)
    plan = deck.direction_plan
    assert [record["resolved"] for record in plan.prism_matches] == ["morph", "morph"]
    assert all(b.handoff_actor == "!!prism_001" for b in plan.storyboard)
    out = tmp_path / "check.pptx"
    deck.save(out)
    for slide in Presentation(out).slides:
        pictures = [s for s in slide.shapes if s.name == "!!prism_001"]
        assert len(pictures) == 1
        s = pictures[0]
        assert s.crop_left == s.crop_top == s.crop_bottom == s.crop_right == 0
        assert Image.open(BytesIO(s.image.blob)).width < 210
    for brief in (dict(reduced_motion=True), dict(product_type="hardware"), dict(occasion="academic_defense")):
        assert not make(items, **brief).direction_plan.prism_matches
    items[1].must_be_static = True
    assert not make(items).direction_plan.prism_matches


def test_reject_ambiguous_flat_and_stationary(tmp_path):
    a = screen(tmp_path / "a.png")
    for b in [screen(tmp_path / "b.png", flat=True), screen(tmp_path / "c.png", twin=True)]:
        assert not make([a, b]).direction_plan.prism_matches
    b.ui_region = [210 / 400, 25 / 240, 0.25, 100 / 240]
    assert make([a, b]).direction_plan.prism_matches[0]["target"] == "hint"
    c = screen(tmp_path / "d.png")
    assert make([a, c]).direction_plan.prism_matches[0]["resolved"] == "fade"
    assert not make([a, a, b]).direction_plan.prism_matches


def test_hybrid_matches_only_ui_and_keeps_the_backdrop(tmp_path):
    items = [screen(tmp_path / f"ui{i}.png", x) for i, x in enumerate((30, 170))]
    for item, x in zip(items, (30, 170)):
        item.ui_region = (x / 400, 25 / 240, .25, 100 / 240)
    deck = make(items, product_type="hybrid", motion_intensity="cinematic")
    beat = deck.direction_plan.storyboard[0]
    assert beat.reason == "prism_region"
    file = tmp_path / "hybrid.pptx"
    deck.save(file)
    slides = Presentation(file).slides
    backings = [[s.name for s in slide.shapes if s.name.endswith("::screen")] for slide in slides]
    assert len(backings[0]) == 1 and backings[0] == backings[1]
    assert backings[0][0].startswith("!!shell_")
    assert beat.intended_pace == f"cinematic:{inspect_transition(slides[1]).duration_ms}ms"
    for opts in (dict(occasion="academic_defense"), dict(reduced_motion=True)):
        assert not make(items, product_type="hybrid", **opts).direction_plan.prism_matches
    items[0].content_kind = "device"
    assert not make(items, product_type="hybrid").direction_plan.prism_matches


def test_panel_only_input_and_live(tmp_path):
    a, b = screen(tmp_path / "s.png", flat=True), screen(tmp_path / "t.png", flat=True)
    a.ui_panel = dict(id="menu", label="Open", box=[0.55, 0.74, 0.3, 0.16])
    b.ui_panel = dict(id="menu", label="Select", rows=["A", "B"], box=[0.45, 0.3, 0.5, 0.6])
    a.ui_input = dict(parts=["one ", "two"], box=[0.1, 0.67, 0.3, 0.18])
    a.ui_tap = [0.7, 0.8]
    deck = make([a, b])
    assert deck.direction_plan.storyboard[0].handoff_actor == "!!panel_menu"
    assert "prism_focus" in deck.prs.slides[0]._element.xml
    for reduced in (True, False):
        live = make([a, b], timed=False, reduced_motion=reduced)
        xml = live.prs.slides[0]._element.xml
        assert "input_1" in xml and "!!panel_menu" in xml
        assert all(t not in xml for t in ("prism_focus", "<p:timing", "advTm="))
        assert live.direction_plan.storyboard[0].transition_kind == ("fade" if reduced else "morph")


@pytest.mark.parametrize(
    "attr,value",
    [("ui_region", [0.91, 0.2, 0.3, 0.1]), ("ui_tap", [5, 8]), ("ui_input", {"parts": "a"}), ("ui_panel", {})],
)
def test_reject_bad_ui(tmp_path, attr, value):
    a = screen(tmp_path / "a.png")
    setattr(a, attr, value)
    with pytest.raises(InvalidParameterError):
        make([a])


def test_tracker_flags_blend():
    def pose(x):
        return [SimpleNamespace(name="!!prism_001", is_picture=True, x=x, y=5, w=40, h=40)]

    def bitmap(x):
        a = np.zeros((50, 160, 3), dtype=np.uint8)
        a[5:45, x : x + 40, :] = 180
        return a

    frames = [bitmap(i) for i in [0, 25, 50, 75, 100]]
    args = (range(5), pose(0), pose(100), (160, 50))
    assert not track_prism(frames, *args)["review"]
    frames[2] = frames[0] // 2 + frames[-1] // 2
    assert track_prism(frames, *args)["review"]


def test_build_cache_and_live_validation(tmp_path):
    screen(tmp_path / "a.png")
    screen(tmp_path / "b.png", 200, 155)
    path = tmp_path / "story.json"
    path.write_text(json.dumps(dict(slides=[dict(image="a.png"), dict(image="b.png")])))
    out = tmp_path / "out"
    first = build(path, out)
    assert not first["cached"] and first["relays"] == 1
    assert build(path, out)["cached"]
    (out / first["run"] / "prism-live.pptx").write_bytes(b"broken")
    second = build(path, out)
    assert not second["cached"] and second["run"] != first["run"]
    screen(tmp_path / "b.png", 100, 165)
    assert build(path, out)["key"] != first["key"]
