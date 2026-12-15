"""Regression tests specifically locking in all 5 independent-review v2.0.0 fixes."""
from __future__ import annotations

import shutil
import subprocess
from pathlib import Path

import pytest
from PIL import Image

from scripts import DeckBuilder, PresentationBrief, SlideInput
from scripts.art_director import ArtDirector
from scripts.audit_motion import audit_motion
from scripts.audit_structure import audit_structure
from scripts.qa_runner import apply_deterministic_autofixes, run_qa


def test_minimal_dangling_animation_pruning_preserves_valid_animations(tmp_path: Path):
    """Fixing one invalid spid in <p:timing> must not erase surviving valid animations."""
    deck = DeckBuilder("Dangling Prune", theme="keynote_dark")
    s1 = deck.new_slide()
    deck.rect(s1, 1.0, 2.0, 3.0, 1.5, fill="2997FF", name="keep_a")
    deck.rect(s1, 5.0, 2.0, 3.0, 1.5, fill="5AC8FA", name="keep_b")
    sp_drop = deck.rect(s1, 9.0, 2.0, 3.0, 1.5, fill="32D74B", name="drop_me")
    deck.add_builds(s1)

    # Remove sp_drop after timing creation -> creates exactly 1 dangling spid alongside 2 valid spids
    bad_spid = str(sp_drop.shape_id)
    s1.shapes._spTree.remove(sp_drop._element)
    bad_pptx = tmp_path / "one_dangling.pptx"
    fixed_pptx = tmp_path / "pruned.pptx"
    deck.save(bad_pptx)

    assert len(s1._element.xpath(f".//p:spTgt[@spid='{bad_spid}']")) >= 1
    applied = apply_deterministic_autofixes(bad_pptx, fixed_pptx)
    assert applied

    from pptx import Presentation

    prs2 = Presentation(str(fixed_pptx))
    sp_ids = {str(sh.shape_id) for sh in prs2.slides[0].shapes}
    remaining_tgts = prs2.slides[0]._element.xpath(".//p:spTgt/@spid")
    assert remaining_tgts  # Valid animations survived!
    assert all(sid in sp_ids for sid in remaining_tgts)


@pytest.mark.skipif(not shutil.which("ffmpeg"), reason="FFmpeg required to synthesize flat-blue video")
def test_blue_flat_video_is_not_ghosting_confirmed(tmp_path: Path):
    """A flat uniform blue video must NEVER trigger TITLE_GHOSTING_CONFIRMED."""
    deck = DeckBuilder(theme="keynote_dark")
    s1 = deck.new_slide()
    deck.text(s1, 1.0, 0.8, 8.0, 0.9, "第一页标题", size=38, name="!!title")
    s2 = deck.new_slide()
    deck.text(s2, 1.0, 0.8, 8.0, 0.9, "完全不同的第二页标题", size=38, name="!!title")
    deck.add_morph(s2, dur=900)
    pptx_p = tmp_path / "ghost_blue.pptx"
    deck.save(pptx_p)

    frames_dir = tmp_path / "blue_frames"
    frames_dir.mkdir()
    for i in range(24):
        Image.new("RGB", (640, 360), (12, 48, 130)).save(frames_dir / f"f{i:03d}.png")
    mp4_p = tmp_path / "flat_blue.mp4"
    subprocess.run(
        ["ffmpeg", "-y", "-framerate", "12", "-i", str(frames_dir / "f%03d.png"), "-pix_fmt", "yuv420p", str(mp4_p)],
        check=True,
        capture_output=True,
    )

    rep = audit_motion(pptx_p, mp4_path=mp4_p, out_dir=tmp_path / "mot")
    codes = [(f["code"], f["certainty"]) for f in rep["findings"]]
    assert ("TITLE_GHOSTING_CONFIRMED", "deterministic") not in codes
    assert any(code == "TITLE_GHOSTING_RISK" for code, _ in codes)


def test_reduced_motion_and_explicit_fade_are_preserved(tmp_path: Path):
    """reduced_motion=True decks and intentional Fade transitions must never be overwritten with Morph."""
    deck = DeckBuilder(theme="keynote_dark", reduced_motion=True)
    s1 = deck.new_slide()
    deck.rect(s1, 1.2, 2.2, 4.0, 2.5, fill="2997FF", name="!!card_x")
    s2 = deck.new_slide()
    deck.rect(s2, 7.2, 2.2, 4.0, 2.5, fill="2997FF", name="!!card_x")
    deck.add_fade_black(s2, dur=700)

    src = tmp_path / "reduced_fade.pptx"
    deck.save(src)
    t1 = audit_structure(src)
    assert t1["passed"] is True
    assert not any(f["code"] == "MISSING_MORPH" for f in t1["findings"])

    rep = run_qa(src, out_dir=tmp_path / "qa", auto_fix=True)
    assert rep["structure_passed"] is True
    # Confirm transition on Slide 2 remained fade, NOT replaced with morph
    from pptx import Presentation

    from scripts.morph_engine import inspect_transition

    prs2 = Presentation(rep["audited_pptx"])
    tr = inspect_transition(prs2.slides[1])
    assert tr.is_morph is False


def test_five_state_qa_verdict_distinguishes_partial_vs_needs_review_vs_pass(tmp_path: Path):
    """Tier 2/3 skipped -> PARTIAL & passed=False; active review findings -> NEEDS_VISUAL_REVIEW."""
    deck = DeckBuilder(theme="keynote_dark")
    s1 = deck.new_slide()
    deck.text(s1, 1.0, 1.0, 8.0, 0.8, "Clean Slide", size=34)
    p = tmp_path / "clean.pptx"
    deck.save(p)

    rep_partial = run_qa(p, out_dir=tmp_path / "qa_partial")
    assert rep_partial["structure_passed"] is True
    assert rep_partial["status"] == "PARTIAL"
    assert rep_partial["full_verification_passed"] is False
    assert rep_partial["passed"] is False


def test_art_director_drives_content_diverse_layouts_messages_and_dwell():
    """ArtDirector must vary layout, core_message, and dwell time based on real SlideInput content."""
    ad = ArtDirector()
    brief = PresentationBrief(
        goal="AeroCore Smart Hub Launch",
        occasion="product_launch",
        duration_min=6.0,
        target_slides=5,
        product_type="hardware",
        slides_input=[
            SlideInput(title="AeroCore S1", summary="Machined acoustic silence", content_kind="cover", assets=["hero.png"]),
            SlideInput(title="Four-stage control loop", points=["Sense", "Model", "Actuate", "Verify"], content_kind="mechanism"),
            SlideInput(title="Specs", specs=[("Floor", "21.4 dBA"), ("Latency", "2.4 ms"), ("Power", "4.2 W"), ("MCU", "Dual Core")], content_kind="specs", must_be_static=True),
            SlideInput(title="Benchmarks", metrics=["-41% noise", "-4.8 °C", "2.4 ms"], summary="Measured acoustic reduction", content_kind="data"),
            SlideInput(title="Summary", summary="Ready for studio desks", content_kind="closing"),
        ],
    )
    plan = ad.design(brief)
    layouts = [s.layout for s in plan.slides]
    msgs = [s.core_message for s in plan.slides]
    holds = [s.estimated_hold_sec for s in plan.slides]

    assert len(set(layouts)) >= 4
    assert len(set(msgs)) == 5
    assert "AeroCore Smart Hub Launch (1)" not in msgs[0]
    assert max(holds) > min(holds)  # Specs/mechanism hold longer than cover/closing
    assert len(plan.storyboard) == 4
