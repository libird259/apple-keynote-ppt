"""Small v3.1 reproductions. No Office, Blender, media files or local build cache required."""

import json
from pathlib import Path

import numpy as np
import pytest
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

from examples.motion_showcase.master_graphite import locate
from scripts import DeckBuilder, audit_continuity
from scripts.animation_engine import MotionLevel
from scripts.art_director import SlidePlan
from scripts.audit_motion import audit_motion
from scripts.audit_structure import audit_structure
from scripts.morph_engine import inspect_transition, set_slide_dwell, set_transition
from scripts.transition_planner import TransitionPlanner

SONA = json.loads((Path(__file__).parent / "fixtures" / "sona_dial_v3.json").read_text(encoding="utf-8"))


@pytest.mark.parametrize("version", ["original", "revised"])
def test_sona_transition_inventory(tmp_path, version):
    """Round-trip all 22 boundaries. Tail matches come from manual review, never from the XML."""
    case = SONA[version]
    prs = Presentation()
    for n in range(1, SONA["slide_count"] + 1):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        if n > 1 and n not in case["timer_only_targets"]:
            set_transition(slide, "fade" if n in case["fade_targets"] else "morph")
        set_slide_dwell(slide, 2500)
    path = tmp_path / f"{version}.pptx"
    prs.save(path)
    report = audit_continuity(path)
    edges = report["transitions"]
    assert [e["to"] for e in edges] == list(range(2, 24))
    assert [e["to"] for e in edges if e["transition"] == "fade"] == case["fade_targets"]
    assert sum(e["transition"] == "morph" for e in edges) == case["morph_count"]
    direct = [e["to"] for e in edges if e["transition"] == "none"]
    assert direct == case["timer_only_targets"]
    assert report["metrics"]["direct_cut_targets"] == direct
    assert report["metrics"]["review_cut_targets"] == direct
    assert not report["metrics"]["matched_movie_targets"]
    assert report["metrics"]["11_unexpected_hard_cut_count"] == len(direct)


@pytest.mark.parametrize(
    "kind, expected",
    [
        ("missing", 1),
        ("timer", 1),
        ("cut", 1),
        ("fade", 0),
        ("morph", 0),
    ],
)
def test_unmatched_cut(tmp_path, kind, expected):
    deck = DeckBuilder(cache_dir=tmp_path)
    for x in (1, 7):
        slide = deck.new_slide()
        deck.rect(slide, x, 2, 2, 2, fill="FF803B", name="!!dial")
    if kind in ("fade", "morph"):
        set_transition(slide, kind)
    if kind != "missing":
        set_slide_dwell(slide, 2500)
    if kind == "cut":
        etree.SubElement(slide._element.find(qn("p:transition")), qn("p:cut"))
    path = tmp_path / "cut.pptx"
    deck.prs.save(path)
    transition = inspect_transition(Presentation(path).slides[1])
    assert transition.present == (kind != "missing")
    assert transition.kind == ("none" if kind in ("timer", "missing") else kind)
    count = audit_continuity(path)["metrics"]["11_unexpected_hard_cut_count"]
    assert transition.adv_tm_ms == (None if kind == "missing" else 2500)
    assert transition.has_visual_effect == (expected == 0)
    assert count == expected


@pytest.mark.parametrize(
    "scene",
    ["hold", "pan", "dropout", "light_sweep", "pulse"],
)
def test_local_dropout(tmp_path, monkeypatch, scene):
    # A visible reference stripe survives even when the product disappears.
    frames = np.full((21, 54, 96, 3), 24, dtype=np.uint8)
    frames[:, 9:12, 5:38] = 215
    for i, frame in enumerate(frames):
        if scene == "dropout" and i == 10:
            continue
        x = 40 + i if scene == "pan" else 50
        frame[18:42, x : x + 24] = 175
    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[6])
    path, stub = tmp_path / "hold.pptx", tmp_path / "stub.mp4"
    prs.save(path)
    stub.write_bytes(b"decoder replaced in test")
    if scene == "pulse":
        frames[10] = 225
    if scene == "light_sweep":
        for i, img in enumerate(frames):
            img[:, i * 4 : i * 4 + 8] = 242

    def sample(path, width, wanted=None):
        return ((i, i / 60, img) for i, img in enumerate(frames) if wanted is None or i in wanted)

    monkeypatch.setattr("scripts.audit_motion.iter_frames", sample)
    monkeypatch.setattr("scripts.frame_scan.iter_frames", sample)
    report = audit_motion(path, stub)
    assert not report["skipped"] and report["frames"] == len(frames)
    if scene == "dropout":
        assert any(f["code"] == "SINGLE_FRAME_DROPOUT" for f in report["findings"])
        assert any(abs(t - 10 / 60) < 1 / 60 for t in report["review_timestamps_sec"])
    else:
        assert not report["review_timestamps_sec"] and not report["findings"]


@pytest.mark.parametrize("auditor", ["continuity", "structure"])
@pytest.mark.parametrize(
    "end, expected",
    [
        pytest.param((4, 1), 1, id="head-on"),
        pytest.param((1.75, 5), 0, id="disjoint"),
        pytest.param((2, 5), 0, id="shared-endpoint"),
        pytest.param((4, 5), 0, id="parallel"),
    ],
)
def test_timed_crossing(tmp_path, auditor, end, expected):
    deck = DeckBuilder(cache_dir=tmp_path)
    for positions in [(1, 2), end]:
        slide = deck.new_slide()
        for name, x in zip(("!!left", "!!right"), positions):
            deck.rect(slide, x, 2, 0.25, 1, fill="FF803B", name=name)
    deck.add_morph(slide)
    path = tmp_path / "motion.pptx"
    deck.save(path)
    if auditor == "continuity":
        report = audit_continuity(path)
        assert report["metrics"]["visible_subject_matches"] == 2
        count = report["metrics"]["12_trajectory_collision_count"]
    else:
        count = sum(f["code"] == "MORPH_TRAJECTORY_CROSSING" for f in audit_structure(path)["findings"])
    assert count == expected


@pytest.mark.parametrize(
    "mode",
    ["minimal", "cinematic"],
)
def test_shared_product_sequence(mode):
    slides = [
        SlidePlan(i, "demo", "device_showcase", "dial", f"detail {i}", MotionLevel.FOCAL_REVEAL, subjects=["dial"])
        for i in range(1, 7)
    ]
    beats = TransitionPlanner(mode).build_storyboard(slides)
    assert len(beats) == 5
    if mode == "minimal":
        assert all(b.transition_kind == "fade" for b in beats)
    else:
        forced = [b for b in beats if b.reason in ("recent_repeat", "reading_pause") and b.transition_kind == "fade"]
        assert not forced
        assert any(b.handoff_actor == "dial" for b in beats)


@pytest.mark.parametrize(
    "rate, poster_frames",
    [(60, 0), (62.5, 0), (62.5, 18)],
)
def test_shot_with_leading_poster(rate, poster_frames):
    # A deterministic moving signal with no external movie or codec dependency.
    rng = np.random.default_rng(314)
    arc = rng.uniform(0, 255, (240, 48)).astype(np.float32)
    pad = np.zeros((8, 48), dtype=np.float32)
    indices = np.rint(np.arange(round(rate * 4)) * 60 / rate).astype(int)
    office = np.concatenate([pad, np.repeat(arc[:1], poster_frames, axis=0), arc[indices], pad])
    start = len(pad) + poster_frames
    window = locate(office, arc, rate)
    assert window == (start, start + len(indices))
