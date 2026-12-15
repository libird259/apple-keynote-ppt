"""Tests for 3-tier QA pipeline (synthetic PNG/MP4 negative checks + bounded auto-fix)."""
from __future__ import annotations

import json
import shutil
import subprocess
from pathlib import Path

import pytest
from PIL import Image, ImageChops, ImageDraw

from scripts import DeckBuilder
from scripts.audit_motion import audit_motion
from scripts.audit_visual import audit_visual
from scripts.qa_runner import run_qa


def test_tier2_visual_catches_low_wcag_contrast(tmp_path: Path):
    deck = DeckBuilder(theme="keynote_dark")
    s1 = deck.new_slide()
    # Dark gray text (#161618) placed on near-black background (#08080A) -> severe contrast error!
    deck.text(s1, 1.0, 1.5, 6.0, 1.0, "Nearly invisible text", size=14, color="161618", name="bad_contrast")
    pptx_p = tmp_path / "contrast.pptx"
    deck.save(pptx_p)

    png_dir = tmp_path / "pngs"
    png_dir.mkdir()
    Image.new("RGB", (1600, 900), (8, 8, 10)).save(png_dir / "s01.png")

    res = audit_visual(pptx_p, png_dir=png_dir, out_dir=tmp_path / "vis_out")
    assert res["passed"] is False
    assert any(f["code"] == "LOW_WCAG_CONTRAST" for f in res["findings"])
    assert len(res["contact_sheets"]) == 1


@pytest.mark.skipif(not shutil.which("ffmpeg"), reason="FFmpeg required for synthetic MP4 negative test")
def test_tier3_motion_catches_black_frames_and_title_ghosting(tmp_path: Path):
    deck = DeckBuilder(theme="keynote_dark")
    s1 = deck.new_slide()
    deck.text(s1, 1.0, 1.0, 8.0, 1.0, "第一页中文标题", size=40, name="!!title")
    deck.rect(s1, 1.0, 2.5, 3.0, 2.0, fill="1F1F24", name="!!card_a")
    s2 = deck.new_slide()
    deck.text(s2, 1.0, 1.0, 8.0, 1.0, "完全不同的第二页标题", size=40, name="!!title")
    deck.rect(s2, 5.0, 2.5, 3.0, 2.0, fill="1F1F24", name="!!card_a")
    deck.add_morph(s2, dur=950)
    pptx_p = tmp_path / "ghost_test.pptx"
    deck.save(pptx_p)

    # Synthesize a 40-frame MP4 containing an unexpected black flash (f2..6) & mid-transition overlapping ghosting stripes (f16..24)
    frames_dir = tmp_path / "frames"
    frames_dir.mkdir()
    im_a = Image.new("RGB", (640, 360), (18, 22, 34))
    da = ImageDraw.Draw(im_a)
    for x in range(90, 290, 20):
        da.rectangle([x, 55, x + 5, 115], fill=(242, 246, 255))
    da.rectangle([80, 180, 260, 290], fill=(45, 140, 245))

    im_b = Image.new("RGB", (640, 360), (18, 22, 34))
    db = ImageDraw.Draw(im_b)
    for x in range(300, 500, 20):
        db.rectangle([x, 55, x + 5, 115], fill=(242, 246, 255))
    db.rectangle([320, 180, 500, 290], fill=(45, 140, 245))

    im_blend = Image.blend(Image.blend(im_a, im_b, 0.5), ImageChops.lighter(im_a, im_b), 0.5)
    im_black = Image.new("RGB", (640, 360), (2, 2, 2))
    for i in range(100):
        if 1 <= i <= 4:
            im_black.save(frames_dir / f"f{i:03d}.png")
        elif i < 36:
            im_a.save(frames_dir / f"f{i:03d}.png")
        elif i <= 52:
            im_blend.save(frames_dir / f"f{i:03d}.png")
        else:
            im_b.save(frames_dir / f"f{i:03d}.png")

    mp4_p = tmp_path / "test_motion.mp4"
    subprocess.run(
        ["ffmpeg", "-y", "-framerate", "20", "-i", str(frames_dir / "f%03d.png"), "-pix_fmt", "yuv420p", str(mp4_p)],
        check=True,
        capture_output=True,
    )

    res = audit_motion(pptx_p, mp4_path=mp4_p, out_dir=tmp_path / "mot_out")
    codes = {f["code"] for f in res["findings"]}
    assert "UNEXPECTED_BLACK_FRAMES" in codes
    assert "TITLE_GHOSTING_CONFIRMED" in codes
    assert len(res["transition_strips"]) == 1


def test_bounded_autofix_and_reports(tmp_path: Path):
    deck = DeckBuilder(theme="dark")
    s1 = deck.new_slide()
    deck.rect(s1, 1.0, 2.0, 2.0, 1.2, fill="1F1F24", name="!!dup")
    deck.rect(s1, 4.0, 2.0, 2.0, 1.2, fill="1F1F24", name="!!dup")
    deck.text(s1, 1.0, 0.8, 8.0, 1.0, "标题甲", size=40, name="!!title")

    s2 = deck.new_slide()
    deck.rect(s2, 5.0, 2.0, 2.0, 1.2, fill="1F1F24", name="!!dup")
    deck.text(s2, 1.0, 0.8, 8.0, 1.0, "标题乙", size=40, name="!!title")
    # Missing Morph XML intentionally

    src = tmp_path / "broken_input.pptx"
    deck.save(src)
    orig_bytes = src.read_bytes()

    qa_dir = tmp_path / "qa_out"
    rep = run_qa(src, out_dir=qa_dir, auto_fix=True, max_fix_rounds=3)
    assert rep["structure_passed"] is True
    assert rep["status"] == "PARTIAL"
    assert rep["full_verification_passed"] is False
    assert rep["autofix_rounds"] >= 1
    assert src.read_bytes() == orig_bytes  # Original untouched
    assert (qa_dir / "qa_report.json").is_file()
    assert (qa_dir / "qa_report.md").is_file()
    parsed = json.loads((qa_dir / "qa_report.json").read_text(encoding="utf-8"))
    assert parsed["tier1"]["errors"] == 0
