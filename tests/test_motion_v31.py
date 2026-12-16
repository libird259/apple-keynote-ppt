"""End-to-end timings, overlap exceptions and recorded footage controls."""

import numpy as np
import pytest
from PIL import Image
from pptx import Presentation

from scripts import DeckBuilder, PresentationBrief, SlideInput, audit_continuity
from scripts.exceptions import InvalidParameterError
from scripts.frame_scan import double_edges
from scripts.morph_engine import inspect_transition, set_slide_dwell
from scripts.qa_runner import run_qa
from scripts.video_master import locate


def test_director_uses_real_product_poses(tmp_path):
    art = tmp_path / "device.png"
    Image.new("RGB", (360, 240), "orange").save(art)
    brief = PresentationBrief(
        "Dial",
        product_type="hardware",
        motion_intensity="cinematic",
        duration_min=0.5,
        slides_input=[
            SlideInput(str(i), assets=[art], content_kind="device", min_hold_sec=8 if i == 2 else 0) for i in range(6)
        ],
    )
    deck = DeckBuilder.from_brief(brief, auto_advance=True, cache_dir=tmp_path)
    path = tmp_path / "six.pptx"
    deck.save(path)
    info = [inspect_transition(slide) for slide in Presentation(path).slides]
    assert info[2].adv_tm_ms >= 8000
    assert all(t.is_morph for t in info[1:])
    result = audit_continuity(path)
    assert result["metrics"]["logical_handoffs"] == 5
    assert result["metrics"]["scheduled_content_hold_ms"] + sum(t.duration_ms for t in info[1:]) == 30000
    brief.duration_min = 0.1
    with pytest.raises(InvalidParameterError, match="minimum holds"):
        DeckBuilder.from_brief(brief, auto_advance=True, cache_dir=tmp_path)


def test_scheduled_reading_and_failure_explanation(tmp_path):
    deck = DeckBuilder(cache_dir=tmp_path)
    slide = deck.new_slide()
    path = tmp_path / "timed.pptx"
    deck.save(path)
    assert audit_continuity(path)["metrics"]["8_static_reading_time_sec"] is None
    for ms in (3798, 10102):
        set_slide_dwell(slide, ms)
        deck.save(path)
        assert audit_continuity(path)["metrics"]["8_static_reading_time_sec"] == ms / 1000
    report = run_qa(path, out_dir=tmp_path, continuity_profile="showcase")
    assert report["status"] == "FAIL"
    assert "chain_length_ge_5" in (tmp_path / "qa_report.md").read_text(encoding="utf-8")


@pytest.mark.parametrize("swap", [True, False])
def test_split_order_matters(tmp_path, swap):
    deck = DeckBuilder(cache_dir=tmp_path)
    for final in (False, True):
        slide = deck.new_slide()
        for j in range(2):
            for i in range(5):
                k = 4 - i if final and swap and not j else i
                deck.rect(
                    slide, 2 + k * 0.5 + (j * 3 if final else 0), 2, 0.1, 1, fill="FF8400", name=f"!!wave{j}::bar{i}"
                )
    deck.add_morph(slide)
    path = tmp_path / "rows.pptx"
    deck.save(path)
    pairs = audit_continuity(path)["transitions"][0]["trajectory_conflicts"]
    assert bool(pairs) is swap
    if swap:
        assert any("!!wave0::bar0" in p["objects"] for group in pairs for p in group["pairs"])


def test_cursor_only_reads_declared_samples(tmp_path):
    deck = DeckBuilder(cache_dir=tmp_path)
    for x in (1, 9):
        slide = deck.new_slide()
        deck.rect(slide, x, 2, 0.06, 1, fill="FFFFFF", name="!!playhead::sample")
        deck.rect(slide, 2, 2, 0.1, 1, fill="FFFF00", name="!!sample1")
        deck.text(slide, 5, 2, 2, 1, "Independent", name="!!caption")
    deck.add_morph(slide)
    path = tmp_path / "cursor.pptx"
    deck.save(path)
    groups = audit_continuity(path)["transitions"][0]["trajectory_conflicts"]
    assert [p["objects"] for g in groups for p in g["pairs"]] == [["!!caption", "!!playhead::sample"]]


def test_contours_distinguish_blend_from_translation():
    frames = np.zeros((3, 54, 96, 3), np.uint8)
    for i, rgb in enumerate(frames):
        rgb[15:37, 8 + i * 30 : 23 + i * 30] = 200
    a, b, c = frames
    assert double_edges(a, a // 2 + c // 2, c) > 0.9
    assert double_edges(a, b, c) == 0


def test_repeated_full_shot_refused():
    shot = np.random.default_rng(321).uniform(0, 255, (120, 80)).astype(np.float32)
    gap = np.zeros((30, 80), np.float32)
    with pytest.raises(ValueError, match="Ambiguous"):
        locate(np.concatenate([gap, shot, gap, shot, gap]), shot, 60)
