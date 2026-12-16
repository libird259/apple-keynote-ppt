from pathlib import Path

import pytest

from scripts import DeckBuilder, PresentationBrief, SlideInput
from scripts.blender_renderer import detect_blender, generate_procedural_demo_hub, render_studio_shot
from scripts.exceptions import InvalidParameterError
from scripts.kinetics import progress_keys, travel_keys
from scripts.motion_timeline import EASING_PARAMS, EasingCurve, TimelineAction


def test_curves():
    smooth, spring = [progress_keys(k) for k in (EasingCurve.MINIMUM_JERK, EasingCurve.SPRING)]
    assert all(a[1] < b[1] for a, b in zip(smooth, smooth[1:]))
    assert 1.03 < max(v for t, v in spring) < 1.05
    for curve in (smooth, spring):
        assert (curve[0], curve[-1]) == ((0.0, 0.0), (1.0, 1.0))
    for config in EASING_PARAMS.values():
        assert config["accel"] + config["decel"] <= 100000
    for keys in [((0, 1), (0.9, 0)), ((0, 0.1), (1, 0.1)), ((0, 0.1), (0, 0.2), (1, 0)), ((0, float("nan")), (1, 0))]:
        with pytest.raises(ValueError):
            TimelineAction(1, travel=keys)


def test_motion_velocity():
    first, second, last = travel_keys([0, 0.4, 0.9, 0.1], [800, 1200, 450])
    assert all(v <= 0 for _, v in first + second)
    assert all(v >= 0 for _, v in last)
    assert -first[-2][1] / 800 == pytest.approx((second[1][1] - second[0][1]) / 1200, rel=0.025)
    assert abs(second[-2][1]) < 0.001
    assert all(seq[-1] == (1, 0) for seq in (first, second, last))
    for invalid in [[0], [-1], [float("nan")], []]:
        with pytest.raises(InvalidParameterError):
            travel_keys([1, 2], invalid)


@pytest.mark.parametrize(
    "reduced,static,seconds,active",
    [(False, False, 4, True), (True, False, 4, False), (False, True, 4, False), (False, False, 0.5, False)],
)
def test_native_directions(reduced, static, seconds, active):
    item = SlideInput("听见每一拍", text_motion="tracking", must_be_static=static)
    deck = DeckBuilder.from_brief(
        PresentationBrief("Audio", duration_min=seconds / 60, slides_input=[item], reduced_motion=reduced),
        auto_advance=True,
    )
    slide = deck.prs.slides[0]
    assert "".join(s.text for s in slide.shapes) == item.title
    assert len(slide._element.xpath(".//p:animEffect")) == (5 if active else 0)
    assert len(slide._element.xpath(".//p:tav")) == (100 if active else 0)
    assert deck.direction_plan.to_dict()["slides"][0]["text_motion"] == ("tracking" if active else "")


def test_no_broken_titles():
    d = DeckBuilder()
    page = d.new_slide()
    with pytest.raises(InvalidParameterError):
        d.kinetic_title(page, "Hello!", style="tracking")
    assert len(page.shapes) == 0
    d.kinetic_title(page, "Hello!\n世界", style="spring")
    assert len(page._element.xpath(".//p:tav")) == 50
    with pytest.raises(InvalidParameterError):
        d.kinetic_title(page, "Replace")
    with pytest.raises(InvalidParameterError):
        DeckBuilder.from_brief(PresentationBrief("data", slides_input=[SlideInput("A", "B", text_motion="spring")]))


@pytest.mark.parametrize("reduced", [True, False])
def test_carry_and_sweep(reduced):
    d = DeckBuilder(reduced_motion=reduced)
    pages = [d.new_slide() for _ in range(4)]
    shapes = [d.rect(page, x, 2, 0.1, 3, name="!!arm") for page, x in zip(pages, [1, 4, 10, 10])]
    with pytest.raises(InvalidParameterError):
        d.carry_across([pages[0], *pages[2:]], "arm", [500, 700])
    with pytest.raises(InvalidParameterError):
        d.carry_across(pages[:3], "missing", [500, 700])
    d.carry_across(pages[:3], "arm", [500, 700])
    d.sweep(pages[-1], shapes[-1], [1, 4], [500, 700])
    for page, n in zip(pages, [0, 41, 41, 81]):
        assert not page._element.xpath(".//p:animEffect")
        assert len(page._element.xpath(".//p:tav")) == (0 if reduced else n)
    if not reduced:
        assert pages[2]._element.xpath("./p:transition/@advTm") == ["1350"]
        assert pages[3]._element.xpath(".//p:tav/@tm")[40] == "41667"


def test_dolly_validation(tmp_path):
    glb = tmp_path / "dial.glb"
    glb.touch()
    for overrides in [
        dict(fps=0),
        dict(lens_mm=float("nan")),
        dict(motion_frames=1),
        dict(width=501),
        dict(engine="X"),
    ]:
        with pytest.raises(InvalidParameterError):
            render_studio_shot(glb, tmp_path, mode="dolly", **overrides)


@pytest.mark.skipif(not detect_blender(), reason="Requires Blender")
def test_real_dolly_resume(tmp_path):
    glb = generate_procedural_demo_hub(tmp_path / "hub.glb")
    options = dict(mode="dolly", engine="CYCLES", width=192, height=108, samples=1, motion_frames=3)
    res = render_studio_shot(glb, tmp_path, **options)
    frames = list(map(Path, res.images))
    assert len(frames) == 3
    stamp = frames[0].stat().st_mtime_ns
    frames[1].write_bytes(b"truncated")
    render_studio_shot(glb, tmp_path, resume=True, **options)
    assert frames[0].stat().st_mtime_ns == stamp
    assert frames[1].stat().st_size > 1000
    with pytest.raises(InvalidParameterError):
        render_studio_shot(glb, tmp_path, resume=True, lens_mm=84, **options)


def test_marker_cut_and_ambiguity():
    import numpy as np

    from scripts.audit_sweep import analyze, track

    frames = np.zeros((19, 60, 100, 3), np.uint8)
    for i, frame in enumerate(frames):
        frame[8:52, 5 + i * 5, :] = [255, 147, 60]
    xs = track(frames)
    assert analyze(xs, 100)["continuous"]
    xs[10] = xs[9]
    assert analyze(xs, 100)["repeated_positions"] == [10]
    frames[10, 8:52, 35, :] = [255, 147, 60]
    with pytest.raises(ValueError):
        analyze(track(frames), 100)


def test_highlights_follow_sampled_path():
    d = DeckBuilder()
    p = d.new_slide()
    bars = [d.rect(p, x, 2, 0.1, 1, fill="000000") for x in (3, 5, 8, 11)]
    head = d.rect(p, 9, 1, 0.1, 3)
    d.sweep(p, head, [1, 5], [700, 700], highlights=bars, delay_ms=25)
    assert len(p._element.xpath(".//p:animClr")) == 3
    delays = list(map(int, p._element.xpath(".//p:cTn[@presetClass='emph']/p:stCondLst/p:cond/@delay")))
    assert delays[0] < 725 < delays[2]
    assert delays[1] == 725
