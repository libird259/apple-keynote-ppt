"""Controlled positive/negative QA tests for mixed decks, decor-only Morph, and tail vs jump."""

from __future__ import annotations

import numpy as np
import pytest
from PIL import Image

from scripts import DeckBuilder, PresentationBrief, SlideInput
from scripts.audit_motion import audit_motion
from scripts.audit_structure import audit_structure
from scripts.qa_runner import run_qa


def _write_mp4(path, frames, fps=30):
    av = pytest.importorskip("av")
    h, w = frames[0].shape[:2]
    with av.open(str(path), mode="w") as container:
        stream = container.add_stream("libx264", rate=fps)
        stream.width = w
        stream.height = h
        stream.pix_fmt = "yuv420p"
        for rgb in frames:
            vf = av.VideoFrame.from_ndarray(rgb, format="rgb24")
            for pkt in stream.encode(vf):
                container.mux(pkt)
        for pkt in stream.encode():
            container.mux(pkt)


def test_decor_only_morph_and_boundary_audit(tmp_path):
    d = DeckBuilder(cache_dir=tmp_path)
    s1 = d.new_slide()
    s2 = d.new_slide()
    d.text(s1, 1.0, 1.0, 5.0, 1.0, "Slide One")
    d.rect(s1, 1.0, 0.25, 2.0, 0.03, fill="2997FF", name="!!anchor_rule_1_2")
    d.text(s2, 1.0, 1.0, 5.0, 1.0, "Slide Two")
    d.rect(s2, 1.0, 0.25, 4.0, 0.03, fill="2997FF", name="!!anchor_rule_1_2")
    d.set_transition(s2, kind="morph", dur=800)
    p = tmp_path / "decor_only.pptx"
    d.save(p)
    res = audit_structure(p)
    assert any(f["code"] == "DECOR_ONLY_MORPH" for f in res["findings"])
    assert res["boundary_audit"][0]["category"] == "morph_decor_only"


def test_mixed_deck_reports_partial_relay_not_pass(tmp_path):
    d = DeckBuilder(cache_dir=tmp_path)
    s1, s2, s3 = d.new_slide(), d.new_slide(), d.new_slide()
    d.text(s1, 1.0, 1.0, 4.0, 1.0, "A", name="!!hero")
    d.text(s2, 5.0, 1.0, 4.0, 1.0, "A", name="!!hero")
    d.text(s3, 2.0, 3.0, 4.0, 1.0, "C")
    d.set_transition(s2, kind="morph", dur=600)
    d.set_transition(s3, kind="fade", dur=400)
    p = tmp_path / "mixed.pptx"
    d.save(p)

    # Synthetic 3s video with clean motion windows
    w, h = 320, 180
    frames = []
    for f in range(90):
        img = np.full((h, w, 3), 240, dtype=np.uint8)
        if f < 25:
            img[40:100, 40:100] = (30, 80, 180)
        elif f < 45:
            x = int(40 + (f - 25) * 6)
            img[40:100, x:x + 60] = (30, 80, 180)
        elif f < 70:
            img[40:100, 160:220] = (30, 80, 180)
        else:
            img[80:140, 100:160] = (180, 60, 30)
        frames.append(img)
    mp4 = tmp_path / "mixed.mp4"
    _write_mp4(mp4, frames, fps=30)

    qa = run_qa(p, out_dir=tmp_path / "qa", mp4_path=mp4)
    assert qa["checks"]["relay"]["status"] == "PARTIAL"
    assert "mixed deck" in qa["checks"]["relay"]["reason"]
    assert qa["tier3"]["mixed_deck_motion"]["morph_boundaries"] == 1
    assert qa["tier3"]["mixed_deck_motion"]["fade_boundaries"] == 1


def test_tail_deceleration_vs_single_frame_jump_and_black_frame(tmp_path):
    d = DeckBuilder(cache_dir=tmp_path)
    s1, s2 = d.new_slide(), d.new_slide()
    d.text(s1, 1.0, 1.0, 4.0, 1.0, "Start", name="!!box")
    d.text(s2, 8.0, 1.0, 4.0, 1.0, "Start", name="!!box")
    d.set_transition(s2, kind="morph", dur=600)
    p = tmp_path / "motion.pptx"
    d.save(p)

    w, h = 320, 180
    # 1. Deliberate single-frame jump spike mid-hold
    jump_frames = []
    for f in range(90):
        img = np.full((h, w, 3), 240, dtype=np.uint8)
        if f < 30:
            img[40:120, 30:110] = (20, 60, 160)
        elif f < 50:
            x = int(30 + (f - 30) * 8)
            img[40:120, x:x + 80] = (20, 60, 160)
        else:
            img[40:120, 190:270] = (20, 60, 160)
        if f == 44:
            # Isolated 1-frame teleport jump & snap back!
            img[:] = 240
            img[20:160, 20:300] = (200, 40, 20)
        jump_frames.append(img)
    mp4_jump = tmp_path / "jump.mp4"
    _write_mp4(mp4_jump, jump_frames, fps=30)
    res_jump = audit_motion(p, mp4_jump, out_dir=tmp_path / "qa_jump")
    assert any(f["code"] == "SINGLE_FRAME_JUMP_DETECTED" for f in res_jump["findings"])

    # 2. Deliberate sustained black frames outside through-black fade
    black_frames = [np.full((h, w, 3), 235, dtype=np.uint8) for _ in range(90)]
    for f in range(40, 52):
        black_frames[f][:] = 0
    mp4_black = tmp_path / "black.mp4"
    _write_mp4(mp4_black, black_frames, fps=30)
    res_black = audit_motion(p, mp4_black, out_dir=tmp_path / "qa_black")
    assert any(f["code"] == "UNEXPECTED_BLACK_FRAMES" for f in res_black["findings"])

    # 3. Smooth motion without spikes -> zero SINGLE_FRAME_JUMP_DETECTED
    smooth_frames = []
    for f in range(90):
        img = np.full((h, w, 3), 240, dtype=np.uint8)
        if f < 30:
            img[40:120, 30:110] = (20, 60, 160)
        elif f < 55:
            t = (f - 30) / 25.0
            eased = 1.0 - (1.0 - t) ** 2
            x = int(30 + eased * 160)
            img[40:120, x:x + 80] = (20, 60, 160)
        else:
            img[40:120, 190:270] = (20, 60, 160)
        smooth_frames.append(img)
    mp4_smooth = tmp_path / "smooth.mp4"
    _write_mp4(mp4_smooth, smooth_frames, fps=30)
    res_smooth = audit_motion(p, mp4_smooth, out_dir=tmp_path / "qa_smooth")
    assert not any(f["code"] == "SINGLE_FRAME_JUMP_DETECTED" for f in res_smooth["findings"])
    assert res_smooth["timeline"][0]["tail_deceleration_smooth"] is True


def test_distinct_photos_never_trigger_text_only_morph_over_image_change(tmp_path):
    p1 = tmp_path / "img_a.png"
    p2 = tmp_path / "img_b.png"
    Image.new("RGB", (640, 360), (20, 50, 90)).save(p1)
    Image.new("RGB", (640, 360), (160, 70, 30)).save(p2)
    brief = PresentationBrief(
        "Photo handoff",
        product_type="hybrid",
        slides_input=[
            SlideInput("Scene One", summary="First scene", assets=[str(p1)]),
            SlideInput("Scene Two", summary="Second scene", assets=[str(p2)]),
        ],
        allow_bridge_slides=False,
    )
    deck = DeckBuilder.from_brief(brief, cache_dir=tmp_path / "p_cache")
    out = tmp_path / "dual_photo.pptx"
    deck.save(out)
    res = audit_structure(out)
    assert not any(f["code"] == "TEXT_ONLY_MORPH_OVER_IMAGE_CHANGE" for f in res["findings"])
    assert not any(f["code"] == "MORPH_IMAGE_ASSET_SWAP" for f in res["findings"])
    assert res["boundary_audit"][0]["category"] == "morph_dual_picture"
