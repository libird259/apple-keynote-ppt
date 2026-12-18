"""Regression tests for local semantic focus, native links, optical motion and variable cadence."""

import json
from zipfile import ZipFile

import numpy as np
import pytest
from PIL import Image
from pptx import Presentation

from scripts import DeckBuilder, PresentationBrief, SlideInput
from scripts.audit_motion import workspace_loss
from scripts.exceptions import InvalidParameterError
from scripts.prism_fluid import motion_frame, position
from scripts.prism_focus import locate
from scripts.prism_glass import glass
from scripts.prism_pipeline import build


def test_text_row_and_ambiguous_targets():
    a = {"text": "本月", "box": [0.1, 0.2, 0.07, 0.04]}
    b = {"text": "新增", "box": [0.19, 0.2, 0.07, 0.04]}
    lines = [{"words": [a, b]}, dict(text="本月新增", box=[0.5, 0.8, 0.16, 0.04])]
    with pytest.raises(InvalidParameterError, match="2 matches"):
        locate(lines, "本月新增")
    assert locate(lines, "本月 新增", [0, 0, 1, 0.55]) == pytest.approx([0.1, 0.2, 0.16, 0.04])
    with pytest.raises(InvalidParameterError, match="Could not"):
        locate(lines, "月新")
    assert locate([dict(text="Ｓａｖｅ", box=[0.1, 0.4, 0.2, 0.08])], "save") == pytest.approx([0.1, 0.4, 0.2, 0.08])


def test_nodes_links_and_calm(tmp_path):
    path = tmp_path / "ui.png"
    Image.new("RGB", (640, 360), "#191A29").save(path)
    nodes = [dict(text="Search", box=[0.15, 0.3, 0.15, 0.06]), dict(text="Reports", box=[0.45, 0.3, 0.15, 0.06])]
    items = [
        SlideInput(
            "", assets=[str(path)], content_kind="interface", ui_nodes=nodes, ui_lens=dict(target=n["text"], jump=2 - i)
        )
        for i, n in enumerate(nodes)
    ]
    for calm in [True, False]:
        deck = DeckBuilder.from_brief(PresentationBrief("Test", slides_input=items, reduced_motion=calm))
        out = tmp_path / f"{calm}.pptx"
        deck.save(out)
        prs = Presentation(out)
        assert len(deck.direction_plan.prism_lenses) == 2
        assert deck.direction_plan.prism_lenses[0]["source"] == "nodes"
        assert deck.direction_plan.storyboard[0].transition_kind == ("fade" if calm else "morph")
        for i, s in enumerate(prs.slides):
            assert s.shapes[-1].click_action.target_slide == prs.slides[1 - i]
            assert "advTm" not in s._element.xml
            assert any(q.name == "!!workspace_primary::screen" for q in s.shapes)
    items[0].ui_lens["jump"] = 3
    with pytest.raises(InvalidParameterError):
        DeckBuilder.from_brief(PresentationBrief("Test", slides_input=items))


def test_slider_fill_terminates_at_thumb_and_readout_is_editable(tmp_path):
    path = tmp_path / "ui.png"
    Image.new("RGB", (640, 360), "#161623").save(path)
    items = [
        SlideInput(
            "",
            assets=[str(path)],
            content_kind="interface",
            ui_lens=dict(kind="slider", box=[0.12, 0.72, 0.56, 0.1], value=v, readout=[0.71, 0.71, 0.14, 0.12]),
        )
        for v in [0.25, 0.82]
    ]
    deck = DeckBuilder.from_brief(PresentationBrief("Slider", slides_input=items))
    for i, slide in enumerate(deck.prs.slides):
        shapes = {s.name: s for s in slide.shapes}
        fill = shapes["!!level_slider_primary::glass"]
        thumb = shapes["!!lens_primary::glass"]
        assert abs(fill.left + fill.width - thumb.left - thumb.width / 2) < 4
        assert shapes[f"amount_{i + 1}"].text == ("25%" if not i else "82%")
    items[0].ui_lens["readout"] = [0.91, 0.9, 0.21, 0.18]
    with pytest.raises(InvalidParameterError):
        DeckBuilder.from_brief(PresentationBrief("Slider", slides_input=items))


def test_dark_workspace_behind_visible_control():
    frame = np.full((48, 96, 3), 140, dtype=np.uint8)
    dark = np.zeros_like(frame)
    dark[24:32, 34:45] = 255
    assert workspace_loss(frame, frame, [frame, dark, frame]) > 0.95
    assert workspace_loss(frame, frame, [frame] * 3) == 0
    assert workspace_loss(dark, dark, [frame]) is None


def test_optics_depend_on_backdrop_and_position():
    pixels = np.zeros((180, 320, 3), np.uint8)
    pixels[:, ::5, :] = 170
    source = Image.fromarray(pixels)
    box = (35, 36, 120, 65)
    layer = np.asarray(glass(source, box, frost=0.65))
    assert layer[0, 0, 3] == 0 and layer[25, 25, 3] == 255
    assert not np.array_equal(layer, np.asarray(glass(Image.new("RGB", source.size), box, frost=0.65)))
    a = dict(kind="focus", rect=(0.04, 0.1, 0.25, 0.4))
    b = dict(kind="focus", rect=(0.63, 0.1, 0.25, 0.4))
    assert not np.array_equal(
        np.asarray(motion_frame(source, source, a, b, 0.2)), np.asarray(motion_frame(source, source, a, b, 0.7))
    )
    assert np.array_equal(
        np.asarray(motion_frame(source, source, a, b, 1)), np.asarray(motion_frame(source, source, b, b, 0))
    )
    assert np.array_equal(np.asarray(source), pixels)
    assert position(0.33, "switch") > position(0.33, "slider")
    for kind in ("menu", "switch", "slider"):
        assert position(0, kind) == 0 and position(1, kind) == 1


def test_gesture_schedule_and_speed_limits(tmp_path):
    path = tmp_path / "ui.png"
    Image.new("RGB", (640, 360), "#202333").save(path)
    items = [
        SlideInput("", assets=[str(path)], content_kind="interface", ui_lens=dict(kind=kind, box=box, value=value))
        for kind, box, value in [
            ("slider", [0.2, 0.7, 0.6, 0.1], 0),
            ("slider", [0.2, 0.7, 0.6, 0.1], 1),
            ("switch", [0.1, 0.1, 0.16, 0.1], 0),
            ("switch", [0.1, 0.1, 0.16, 0.1], 1),
        ]
    ]

    def plan():
        return DeckBuilder.from_brief(
            PresentationBrief("Test", slides_input=items, duration_min=0.2, motion_intensity="cinematic"),
            auto_advance=True,
        ).direction_plan

    p = plan()
    ms = [b.duration_ms for b in p.storyboard]
    assert ms[0] > ms[-1]
    assert sum(ms) + sum(round(1000 * s.estimated_hold_sec) for s in p.slides) == 12000
    items[1].ui_pace = 1.5
    assert plan().storyboard[0].duration_ms < ms[0]
    items[1].ui_pace = 0
    with pytest.raises(InvalidParameterError):
        plan()


def test_fluid_cache_promotion_and_real_video(tmp_path):
    pytest.importorskip("av")
    path = tmp_path / "ui.png"
    Image.new("RGB", (320, 180), "#202333").save(path)
    manifest = tmp_path / "story.json"
    manifest.write_text(
        json.dumps(
            dict(
                duration_sec=1.4,
                slides=[
                    dict(image="ui.png", ui_lens=dict(kind="switch", box=[0.2, 0.2, 0.23, 0.17], value=v))
                    for v in [0, 1]
                ],
            )
        )
    )
    base = build(manifest, tmp_path)
    assert "fluid.mp4" not in base["files"]
    full = build(manifest, tmp_path, fluid=True)
    assert not full["cached"]
    assert json.loads((tmp_path / full["run"] / "fluid.json").read_text())["frames"] == 84
    with ZipFile(tmp_path / full["run"] / "fluid.pptx") as z:
        assert any(name.endswith(".mp4") for name in z.namelist())
    assert build(manifest, tmp_path, fluid=True)["cached"]
