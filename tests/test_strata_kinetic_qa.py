"""Tests for STRATA KINETIC (P1-P4): spatial stage, native 3D OOXML, GLB, and 4x4 QA calibration."""
from __future__ import annotations

import struct
from pathlib import Path

import numpy as np
import pytest
from PIL import Image, ImageDraw
from pptx import Presentation

from scripts.audit_structure import audit_structure
from scripts.strata_native import (
    build_native_3d_deck,
    build_panel_glb,
    read_strata_meta,
    select_render_mode,
    write_strata_meta,
)
from scripts.strata_qa import audit_spatial_transition
from scripts.strata_stage import SpatialCamera, SpatialStage, choreography_state

REPO_ROOT = Path(__file__).resolve().parent.parent


def _synthetic_ui(size: tuple[int, int] = (640, 360)) -> Image.Image:
    w, h = size
    im = Image.new("RGB", (w, h), "#12131C")
    d = ImageDraw.Draw(im)
    # Sidebar block
    d.rounded_rectangle((round(w * 0.03), round(h * 0.14), round(w * 0.19), round(h * 0.78)), 10, fill="#1E2030")
    for k in range(4):
        y0 = round(h * (0.20 + k * 0.13))
        d.rounded_rectangle((round(w * 0.05), y0, round(w * 0.17), y0 + round(h * 0.08)), 6, fill="#7A5AF8")
    # Main canvas
    d.rounded_rectangle((round(w * 0.22), round(h * 0.14), round(w * 0.96), round(h * 0.82)), 14, fill="#581C87")
    d.line((round(w * 0.24), round(h * 0.30), round(w * 0.92), round(h * 0.68)), fill="#FDE047", width=6)
    d.rectangle((round(w * 0.26), round(h * 0.20), round(w * 0.44), round(h * 0.26)), fill="#F8FAFC")
    # Floating controls + toggle switch
    d.rounded_rectangle((round(w * 0.22), round(h * 0.86), round(w * 0.96), round(h * 0.95)), 8, fill="#1C1E2B")
    d.rounded_rectangle((round(w * 0.84), round(h * 0.875), round(w * 0.94), round(h * 0.935)), 12, fill="#10B981")
    d.ellipse((round(w * 0.90), round(h * 0.88), round(w * 0.935), round(h * 0.93)), fill="#FFFFFF")
    return im


def _sample_layers():
    return [
        {"box": [0.215, 0.135, 0.755, 0.700], "role": "main_canvas", "height": 135},
        {"box": [0.025, 0.135, 0.175, 0.660], "role": "navigation_sidebar", "height": 215},
        {"box": [0.215, 0.855, 0.755, 0.105], "role": "floating_controls", "height": 295},
    ]


def _make_stage(choreography: str = "spatial_explode", lighting: bool = True) -> SpatialStage:
    return SpatialStage(
        _synthetic_ui((640, 360)),
        _sample_layers(),
        width=640,
        choreography=choreography,
        lighting=lighting,
    )


def _centered_frame(stage: SpatialStage, ui_rgb: Image.Image, scale_xy: tuple[float, float] = (1.0, 1.0)) -> np.ndarray:
    canvas = stage.background.copy()
    nw = max(16, round(stage.size[0] * 0.80 * scale_xy[0]))
    nh = max(16, round(stage.size[1] * 0.80 * scale_xy[1]))
    ox = (stage.size[0] - nw) // 2
    oy = (stage.size[1] - nh) // 2
    canvas.paste(ui_rgb.resize((nw, nh), Image.Resampling.BILINEAR), (ox, oy))
    return np.asarray(canvas, dtype=np.uint8)


# ---------------------------------------------------------------------------
# P1-P3 Unit Tests: Spatial Stage, Choreography, Lighting Ablation, Native OOXML
# ---------------------------------------------------------------------------


def test_p1_zero_depth_registration_and_shared_camera():
    stage = _make_stage("spatial_explode", lighting=True)
    reg = stage.verify_zero_depth_registration()
    assert reg["exact_match"] is True
    assert reg["max_pixel_diff"] == 0

    cam = SpatialCamera(yaw_deg=30.0, pitch_deg=8.0)
    q0, d0 = cam.project_box((100.0, 80.0, 400.0, 300.0), 0.0)
    q1, d1 = cam.project_box((100.0, 80.0, 400.0, 300.0), 180.0)
    assert d1 > d0
    # Left edge closer than right edge when yaw > 0
    left_h = abs(q0[3, 1] - q0[0, 1])
    right_h = abs(q0[2, 1] - q0[1, 1])
    assert left_h > right_h * 1.08


def test_p2_choreography_four_phase_and_reverse():
    stage = _make_stage("spatial_explode", lighting=True)
    # 0.06..0.48 is forward beat: 0-15% of beat starts rotating while layers stay flush
    cam_early, lifts_early, _, _ = choreography_state(0.06 + 0.42 * 0.12, "spatial_explode", stage.specs)
    assert cam_early.yaw_deg > 2.0
    assert max(lifts_early) < 0.01

    # Reverse beat (0.60..0.94): layers retract BEFORE rotation returns to 0
    cam_rev, lifts_rev, _, _ = choreography_state(0.75, "spatial_explode", stage.specs)
    assert cam_rev.yaw_deg > 18.0
    assert lifts_rev[-1] < lifts_rev[0] or max(lifts_rev) < 0.4


def test_p3_lighting_ablation_preserves_3d_geometry():
    st_lit = _make_stage("spatial_explode", lighting=True)
    st_off = _make_stage("spatial_explode", lighting=False)
    f_lit = np.asarray(st_lit.composite(0.45))
    f_off = np.asarray(st_off.composite(0.45))
    assert not np.array_equal(f_lit, f_off)
    res = audit_spatial_transition([np.asarray(st_off.composite(t)) for t in np.linspace(0.08, 0.50, 24)], expected_3d=True)
    assert res["passed"], f"Unlit geometric stage failed QA: {res['failed_checks']}"


def test_native_3d_ooxml_dedup_glb_and_mode_router(tmp_path):
    stage = _make_stage("pure_rotation")
    out = tmp_path / "native_demo.pptx"
    meta = build_native_3d_deck(stage, out, mode="native_3d", choreography="pure_rotation", single_panel=True)
    assert meta["render_mode"] == "native_3d_rotation"
    assert meta["media_count"] == 2  # bg + single UI image shared across 3 slides
    assert audit_structure(out)["passed"]

    prs = Presentation(str(out))
    assert read_strata_meta(prs)["render_mode"] == "native_3d_rotation"

    # GLB validity check
    ui_png = tmp_path / "ui.png"
    stage.original.save(ui_png)
    glb = build_panel_glb(ui_png, tmp_path / "panel.glb", unlit=True)
    raw = glb.read_bytes()
    magic, ver, length = struct.unpack("<III", raw[:12])
    assert magic == 0x46546C67 and ver == 2 and length == len(raw)

    # Render mode routing & downgrade honesty
    m_auto, reason_auto = select_render_mode("auto", multi_layer=True, com_available=False)
    assert m_auto == "video_bridge" and "crossfade" in reason_auto
    m_glb, reason_glb = select_render_mode("native_glb", com_available=False)
    assert m_glb == "native_3d" and "unavailable" in reason_glb

    # Write & read strata_meta on arbitrary deck
    write_strata_meta(prs, render_mode="video_bridge", fallback_reason="explicit test")
    assert read_strata_meta(prs)["render_mode"] == "video_bridge"


# ---------------------------------------------------------------------------
# P4 Positive & Negative QA Calibration (4 Negative + 4 Positive)
# ---------------------------------------------------------------------------


def test_p4_negative_a_v320_crossfade_detected(tmp_path):
    stage = _make_stage("spatial_explode")
    # Synthetic moving-box bitmap-swap crossfade matching v3.2.0 strata-live behavior:
    # Start is flat composite(0), end is rotated exploded composite(0.50), midpoint blends the two warped states.
    flat = _centered_frame(stage, stage.original, (1.0, 1.0))
    # Create an angled flat-projected plate (without actual 3D midframes) and crossfade between them
    end_img = stage.composite(0.45)
    end_arr = np.asarray(end_img, dtype=np.uint8)
    frames = []
    for k in range(25):
        alpha = k / 24.0
        # Blend two different perspective snapshots directly (exact v3.2.0 crossfade artifact)
        mix = np.clip((1.0 - alpha) * flat.astype(np.float32) + alpha * end_arr.astype(np.float32), 0, 255).astype(np.uint8)
        frames.append(mix)
    res = audit_spatial_transition(frames, reference_bg=stage.background, expected_3d=True)
    assert not res["passed"]
    assert not res["checks"]["crossfade_detection"] or not res["checks"]["ghosting_detection"]

    # Also verify Tier 1 catches v3.2.0 style image-part swapping under Morph
    bad_pptx = tmp_path / "bad_swap.pptx"
    prs = Presentation()
    prs.slide_width = 12192000
    prs.slide_height = 6858000
    p1 = tmp_path / "p1.png"
    p2 = tmp_path / "p2.png"
    stage.original.save(p1)
    end_img.save(p2)
    from scripts.morph_engine import set_morph

    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    s1.shapes.add_picture(str(p1), 0, 0, prs.slide_width, prs.slide_height).name = "!!strata_1::screen"
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    s2.shapes.add_picture(str(p2), 0, 0, prs.slide_width, prs.slide_height).name = "!!strata_1::screen"
    set_morph(s2, dur=1000)
    prs.save(str(bad_pptx))
    t1 = audit_structure(bad_pptx)
    assert any(f["code"] == "MORPH_IMAGE_ASSET_SWAP" for f in t1["findings"])


def test_p4_negative_b_hard_cut_detected():
    stage = _make_stage("pure_rotation")
    f0 = np.asarray(stage.composite(0.0), dtype=np.uint8)
    f1 = np.asarray(stage.composite(0.50), dtype=np.uint8)
    frames = [f0] * 10 + [f1] * 10
    res = audit_spatial_transition(frames, reference_bg=stage.background, expected_3d=True)
    assert not res["passed"]
    assert not res["checks"]["hard_cut_detection"]


def test_p4_negative_c_pseudo_3d_2d_squash_detected():
    stage = _make_stage("pure_rotation")
    # Scale width down to 0.72 without any perspective foreshortening (parallel left/right heights)
    frames = [_centered_frame(stage, stage.original, (1.0 - 0.28 * (k / 24.0), 1.0 - 0.06 * (k / 24.0))) for k in range(25)]
    res = audit_spatial_transition(frames, reference_bg=stage.background, expected_3d=True)
    assert not res["passed"]
    assert not res["checks"]["perspective_consistency"]


def test_p4_negative_d_layer_misregistration_detected():
    stage = _make_stage("spatial_explode")
    ref_flat = np.asarray(stage.original, dtype=np.uint8)
    # Deliberately misregister layer 1 by shifting a hole into the flat reference frame
    corrupted = stage.original.copy()
    ImageDraw.Draw(corrupted).rectangle((200, 120, 260, 320), fill="#06060D")
    frames = [np.asarray(corrupted, dtype=np.uint8)] * 4 + [
        np.asarray(stage.composite(t), dtype=np.uint8) for t in np.linspace(0.1, 0.50, 20)
    ]
    res = audit_spatial_transition(frames, reference_flat=ref_flat, reference_bg=stage.background, expected_3d=True)
    assert not res["passed"]
    assert not res["checks"]["layer_registration"]


def test_p4_positive_a_b_c_d_all_pass():
    # Pos A: pure continuous 3D rotation
    st_a = _make_stage("pure_rotation")
    frames_a = [np.asarray(st_a.composite(t), dtype=np.uint8) for t in np.linspace(0.08, 0.48, 28)]
    res_a = audit_spatial_transition(frames_a, reference_bg=st_a.background, expected_3d=True)
    assert res_a["passed"], f"Pos A failed: {res_a['failed_checks']}"

    # Pos B: spatial layer explode (forward phase)
    st_b = _make_stage("spatial_explode")
    frames_b = [np.asarray(st_b.composite(t), dtype=np.uint8) for t in np.linspace(0.06, 0.50, 30)]
    res_b = audit_spatial_transition(frames_b, reference_bg=st_b.background, expected_3d=True)
    assert res_b["passed"], f"Pos B failed: {res_b['failed_checks']}"

    # Pos C: reverse retraction & return to flat
    frames_c = [np.asarray(st_b.composite(t), dtype=np.uint8) for t in np.linspace(0.58, 0.94, 30)]
    res_c = audit_spatial_transition(frames_c, reference_bg=st_b.background, expected_3d=True)
    assert res_c["passed"], f"Pos C failed: {res_c['failed_checks']}"

    # Pos D: legal small-amplitude motion (~9 deg yaw)
    frames_d = []
    for k in range(24):
        p = k / 23.0
        cam = SpatialCamera(yaw_deg=9.0 * p, pitch_deg=2.5 * p, zoom=1.0 - 0.04 * p)
        # Render via stage using camera helper
        canvas = st_a.background.copy()
        q, _ = cam.project_box((0.0, 0.0, 1600.0, 900.0), 0.0)
        q_px = q * st_a.scale
        from scripts.strata_stage import inverse_map

        warped = st_a.original.transform(st_a.size, Image.Transform.PERSPECTIVE, inverse_map(q_px, *st_a.size), resample=Image.Resampling.BICUBIC)
        mask_im = Image.new("L", st_a.size, 255).transform(st_a.size, Image.Transform.PERSPECTIVE, inverse_map(q_px, *st_a.size))
        canvas.paste(warped, (0, 0), mask_im)
        frames_d.append(np.asarray(canvas, dtype=np.uint8))
    res_d = audit_spatial_transition(frames_d, reference_bg=st_a.background, expected_3d=True)
    assert res_d["passed"], f"Pos D failed: {res_d['failed_checks']}"


def test_p4_real_powerpoint_renders_if_present():
    v320_mp4 = REPO_ROOT / "build" / "321-review" / "comparisons" / "v320_baseline_ppt.mp4"
    v321_mp4 = REPO_ROOT / "build" / "321-review" / "native" / "demo_a_pure_rotation_ppt.mp4"
    if not (v320_mp4.is_file() and v321_mp4.is_file()):
        v320_mp4 = REPO_ROOT / "build" / "321-review" / "p0_lab" / "exports" / "v320_baseline.mp4"
        v321_mp4 = REPO_ROOT / "build" / "321-review" / "p0_lab" / "exports" / "routeA_ooxml_compound.mp4"
    if not (v320_mp4.is_file() and v321_mp4.is_file()):
        pytest.skip("Real PowerPoint exports not present on disk")
    res_bad = audit_spatial_transition(v320_mp4, expected_3d=True)
    assert not res_bad["passed"], "v3.2.0 crossfade baseline MUST fail STRATA QA"
    res_good = audit_spatial_transition(v321_mp4, expected_3d=True)
    assert res_good["passed"], f"v3.2.1 Route A OOXML failed QA: {res_good['failed_checks']}"

def test_registration_reassembles_actual_slices():
    stage = _make_stage()
    stage.layers[0]["tile"].paste("red", (0, 0, 20, 20))
    assert not stage.verify_zero_depth_registration()["exact_match"]


def test_qa_blank_and_window_boundaries():
    black = np.zeros((90, 160, 3), dtype=np.uint8)
    blank = black + 70
    res = audit_spatial_transition([black, blank, blank, blank], window=(1, 3))
    assert res["checks"]["black_frame_detection"]
    assert res["checks"]["layer_registration"] is None
    assert not res["passed"]
    assert res["window"] == [1, 3]
    assert not audit_spatial_transition([black, black])["checks"]["black_frame_detection"]
    assert not audit_spatial_transition([black, blank], window=(0, 3))["passed"]


def test_native_rotation_continuity_and_nonblocking_advice(tmp_path):
    from scripts.transition_audit import audit_continuity

    out = tmp_path / "native.pptx"
    poses = [(a, 0, 0) for a in (0, 20, 0, -20, 0, 20)]
    build_native_3d_deck(_make_stage(), out, mode="native_3d", poses=poses)
    report = audit_continuity(out)
    assert report["passed"]
    assert all(p["motion_pattern"] == "camera_rotation_3d" for p in report["transitions"])
    assert {a["code"] for a in report["advisories"]} == {
        "REPEATED_MOTION",
        "UNIFORM_MORPH_TIMING",
        "PACING_PLATEAU_VISIBLE",
    }


def test_eight_layers_complete_and_showcase_has_no_pan_cut():
    from scripts.strata_stage import LayerSpec

    specs = [LayerSpec.from_input({"box": [i / 8, 0, 0.1, 0.5]}, i) for i in range(8)]
    for preset, beat in [("spatial_explode", 0.48), ("keynote_showcase", 0.33)]:
        _, lifts, _, _ = choreography_state(beat - 1e-6, preset, specs)
        assert min(lifts) > 0.999
    for t in (0.21, 0.33, 0.63, 0.76):
        a, b = [choreography_state(t + delta, "keynote_showcase", specs)[0] for delta in (-1e-6, 1e-6)]
        assert np.allclose(a.pan, b.pan, atol=0.01)


def test_native_tile_flush_at_origin(tmp_path):
    from io import BytesIO

    src = _synthetic_ui()
    src.paste("#ff5500", (0, 0, 3, 3))
    stage = SpatialStage(src, [{"box": [0, 0, 0.5, 0.5]}], width=640)
    path = tmp_path / "edge.pptx"
    build_native_3d_deck(stage, path, mode="native_3d", single_panel=False)
    im = Image.open(BytesIO(Presentation(path).slides[0].shapes[-1].image.blob))
    assert im.getpixel((3, 3))[:3] == src.getpixel((3, 3))
