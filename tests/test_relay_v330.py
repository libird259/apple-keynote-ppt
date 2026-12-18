"""Stage P0-P4 tests for apple-keynote-ppt v3.3.0 RELAY."""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

from PIL import Image
from pptx.util import Inches

from scripts import (
    DeckBuilder,
    PresentationBrief,
    SlideInput,
    StoryboardBeat,
    audit_continuity,
)
from scripts.audit_structure import flatten_slide_shapes
from scripts.morph_engine import set_morph
from scripts.motion_timeline import P_NS
from scripts.relay_engine import (
    add_canvas_glide_chapter,
    add_optical_scan_slide,
    add_quiet_ambient_glow,
    add_specular_sheen,
    analyze_type_relay,
    apply_relay_entrance,
    apply_type_relay,
    check_actor_identity,
    compute_scan_crop,
    resolve_anchor_to_slide,
    verify_saved_relay_pptx,
)
from scripts.relay_qa import (
    build_editable_media_inventory,
    check_duplicate_metric_residue,
    check_live_deck_click_discipline,
    measure_all_transitions_pts,
)
from scripts.strata_native import inject_scene3d


def test_p0_storyboard_beat_backward_compat_and_relay_fields():
    legacy = StoryboardBeat(1, 2, "a", "b", "a")
    assert legacy.lead_actor == ""
    assert legacy.local_anchor is None
    assert legacy.secondary_effects == []

    rich = StoryboardBeat(
        1, 2, "!!phone", "!!widget", "!!widget",
        lead_actor="!!widget",
        local_anchor=(0.4, 0.6),
        target_local_anchor=(0.5, 0.5),
        motion_family="pan_glide",
        secondary_effects=["specular_sheen"],
        intended_pace="650ms decel",
        resolved_path="morph",
    )
    assert rich.to_dict()["local_anchor"] == (0.4, 0.6)
    assert rich.to_dict()["motion_family"] == "pan_glide"


def test_p0_resolve_anchor_through_crop_rotation_and_group(tmp_path):
    img = tmp_path / "ui.png"
    Image.new("RGB", (800, 600), "navy").save(img)
    d = DeckBuilder(cache_dir=tmp_path)
    s = d.new_slide()
    grp = s.shapes.add_group_shape()
    pic = grp.shapes.add_picture(str(img), Inches(1.0), Inches(1.0), Inches(4.0), Inches(3.0))
    pic.name = "!!ui"
    pic.crop_left = 0.25
    pic.crop_right = 0.25
    pic.crop_top = 0.25
    pic.crop_bottom = 0.25
    grp.rotation = 90.0

    flat = next(f for f in flatten_slide_shapes(s) if f.name == "!!ui")
    center_res = resolve_anchor_to_slide(flat, (0.5, 0.5))
    assert center_res["visible"] is True
    assert abs(center_res["x"] - 3.0) < 0.02
    assert abs(center_res["y"] - 2.5) < 0.02

    # Anchor (0.375, 0.25) is at top edge of cropped area (lu=0.25, lv=0.0 -> dx=-1.0, dy=-1.5); rotated 90 deg -> (cx + 1.5, cy - 1.0) = (4.5, 1.5)
    edge_res = resolve_anchor_to_slide(flat, (0.375, 0.25))
    assert edge_res["visible"] is True
    assert abs(edge_res["x"] - 4.5) < 0.03
    assert abs(edge_res["y"] - 1.5) < 0.03

    outside_res = resolve_anchor_to_slide(flat, (0.1, 0.5))
    assert outside_res["in_crop"] is False
    assert outside_res["visible"] is False


def test_p0_check_actor_identity_rejects_bad_and_verifies_good(tmp_path):
    img_a = tmp_path / "a.png"
    img_b = tmp_path / "b.png"
    Image.new("RGB", (200, 120), "red").save(img_a)
    Image.new("RGB", (200, 120), "blue").save(img_b)

    d = DeckBuilder(cache_dir=tmp_path)
    sa = d.new_slide()
    sb = d.new_slide()
    pa = sa.shapes.add_picture(str(img_a), Inches(1), Inches(1), Inches(4), Inches(2.5))
    pa.name = "!!hero"
    pb = sb.shapes.add_picture(str(img_a), Inches(3), Inches(2), Inches(4), Inches(2.5))
    pb.name = "!!hero"
    d.glow(sa, 2, 2, 3, "5AC8FA", slot=1)
    d.glow(sb, 4, 2, 3, "5AC8FA", slot=1)
    d.text(sa, 1, 5, 3, 1, "", name="!!empty_txt")
    d.text(sb, 2, 5, 3, 1, "", name="!!empty_txt")

    ok = check_actor_identity(sa, sb, "!!hero")
    assert ok["verified"] is True
    assert ok["same_sha1"] is True

    deco = check_actor_identity(sa, sb, "!!glow1")
    assert deco["verified"] is False
    assert deco["fallback_reason"] == "decorative_actor"

    empty = check_actor_identity(sa, sb, "!!empty_txt")
    assert empty["verified"] is False
    assert empty["fallback_reason"] == "empty_text_actor"

    # Bitmap swap without native 3D must be rejected
    sc = d.new_slide()
    pc = sc.shapes.add_picture(str(img_b), Inches(3), Inches(2), Inches(4), Inches(2.5))
    pc.name = "!!hero"
    swapped = check_actor_identity(sa, sc, "!!hero")
    assert swapped["verified"] is False
    assert swapped["fallback_reason"] == "picture_sha1_mismatch_without_native_3d"

    # Duplicate names on same slide must be rejected
    pa2 = sa.shapes.add_picture(str(img_a), Inches(6), Inches(1), Inches(2), Inches(2))
    pa2.name = "!!hero"
    dup = check_actor_identity(sa, sb, "!!hero")
    assert dup["verified"] is False
    assert dup["fallback_reason"] == "duplicate_actor_name"


def test_p0_directed_slides_preserves_verified_3d_rotation_over_stationary_box(tmp_path):
    img = tmp_path / "panel.png"
    Image.new("RGB", (640, 360), "teal").save(img)
    brief = PresentationBrief(
        "3D Test",
        duration_min=0.4,
        slides_input=[
            SlideInput("A", content_kind="device", assets=[img]),
            SlideInput("A", content_kind="device", assets=[img]),
        ],
    )
    d = DeckBuilder.from_brief(brief, cache_dir=tmp_path)
    # Manually inject native <a:scene3d> rotation onto stationary picture and re-verify
    pic0 = next(sh for sh in d.prs.slides[0].shapes if sh.name.startswith("!!asset_"))
    pic1 = next(sh for sh in d.prs.slides[1].shapes if sh.name.startswith("!!asset_"))
    inject_scene3d(pic0, yaw_deg=0.0, pitch_deg=0.0)
    inject_scene3d(pic1, yaw_deg=26.0, pitch_deg=8.0)
    set_morph(d.prs.slides[1], dur=1050, mode="replace")
    out = tmp_path / "native3d_directed.pptx"
    d.save(out)

    rep = verify_saved_relay_pptx(out)
    t0 = rep["transitions"][0]
    assert t0["is_morph"] is True
    assert pic0.name in t0["verified_actors"]
    cont = audit_continuity(out)
    assert cont["transitions"][0]["motion_pattern"] == "camera_rotation_3d"
    assert cont["transitions"][0]["motion_family"] == "rotate"


def test_p0_transition_audit_catches_aerocore_local_family_and_pacing(tmp_path):
    baseline = Path("examples/motion_showcase/aerocore_s1_live.pptx")
    rep = audit_continuity(baseline)
    assert rep["passed"] is True
    assert rep["measured_timing_summary"] is None
    assert rep["declared_timing_summary"]["in_1050_1150_count"] == 13
    codes = {a["code"] for a in rep["advisories"]}
    assert "LOCAL_FAMILY_CLUSTER" in codes
    assert "LOCAL_PACING_FLATNESS" in codes
    zoom_clusters = [
        a for a in rep["local_advisories"]
        if a["code"] == "LOCAL_FAMILY_CLUSTER" and a["family"] == "zoom"
    ]
    assert zoom_clusters and zoom_clusters[0]["from"] == 12 and zoom_clusters[0]["to"] == 17

    # Also verify explicit synthetic deck with 6 flat slides + 1 slow ending triggers LOCAL_PACING_FLATNESS
    d = DeckBuilder(cache_dir=tmp_path)
    img = tmp_path / "x.png"
    Image.new("RGB", (320, 180), "purple").save(img)
    durs = [None, 1050, 1080, 1040, 1060, 1090, 1050, 2400]
    for idx, dur in enumerate(durs):
        s = d.new_slide()
        p = s.shapes.add_picture(str(img), Inches(1 + idx * 0.8), Inches(1.5), Inches(3.0), Inches(1.8))
        p.name = "!!card"
        if dur is not None:
            set_morph(s, dur=dur)
    out = tmp_path / "plateau_tail.pptx"
    d.save(out)
    r2 = audit_continuity(out)
    assert any(a["code"] == "LOCAL_PACING_FLATNESS" for a in r2["advisories"])


def test_p0_verify_saved_relay_pptx_counts_real_media_and_text(tmp_path):
    img = tmp_path / "s.png"
    Image.new("RGB", (300, 200), "navy").save(img)
    d = DeckBuilder(cache_dir=tmp_path)
    for i in range(2):
        s = d.new_slide()
        pic = s.shapes.add_picture(str(img), Inches(1 + i * 2), Inches(1), Inches(4), Inches(3))
        pic.name = "!!card"
        d.text(s, 1 + i, 5, 4, 0.8, "AeroCore S1", name="!!label")
        if i:
            set_morph(s, dur=780, option="byWord")
    out = tmp_path / "saved.pptx"
    d.save(out)
    info = verify_saved_relay_pptx(out)
    assert info["slide_count"] == 2
    assert info["unique_image_sha1_count"] == 1
    assert info["transitions"][0]["morph_option"] == "byWord"
    assert set(info["transitions"][0]["verified_actors"]) == {"!!card", "!!label"}


def test_p1_compute_scan_crop_with_and_without_base_crop():
    c0 = compute_scan_crop((0.0, 0.0, 10.0, 5.0), (2.5, 1.0, 5.0, 2.5))
    assert abs(c0["crop_left"] - 0.25) < 1e-6
    assert abs(c0["crop_top"] - 0.20) < 1e-6
    assert abs(c0["crop_right"] - 0.25) < 1e-6
    assert abs(c0["crop_bottom"] - 0.30) < 1e-6

    c1 = compute_scan_crop((0.0, 0.0, 10.0, 5.0), (2.5, 1.0, 5.0, 2.5), base_crop=(0.1, 0.1, 0.8, 0.8))
    assert abs(c1["src_u"] - 0.30) < 1e-6
    assert abs(c1["src_v"] - 0.26) < 1e-6
    assert abs(c1["src_w"] - 0.40) < 1e-6
    assert abs(c1["src_h"] - 0.40) < 1e-6


def test_p1_optical_scan_and_canvas_glide_and_reduced_motion(tmp_path):
    img = tmp_path / "bg.png"
    top = tmp_path / "top.png"
    Image.new("RGB", (640, 360), "navy").save(img)
    Image.new("RGB", (640, 360), "teal").save(top)
    d = DeckBuilder(cache_dir=tmp_path)
    s1 = d.new_slide()
    s2 = d.new_slide()
    add_optical_scan_slide(s1, img, top_image=top, scan_box=(1.5, 1.5, 3.0, 3.0), geometry="ellipse", deck=d)
    add_optical_scan_slide(s2, img, top_image=top, scan_box=(6.5, 1.5, 3.0, 3.0), geometry="ellipse", deck=d)
    set_morph(s2, dur=900)
    out = tmp_path / "scan.pptx"
    d.save(out)
    rep = verify_saved_relay_pptx(out)
    assert "!!scan::scan_win" in rep["transitions"][0]["verified_actors"]

    d2 = DeckBuilder(cache_dir=tmp_path)
    slides = add_canvas_glide_chapter(
        d2,
        top,
        [
            {"focus": (0.3, 0.5), "tilt_deg": 0.0, "at_rest": True, "title": "Stop 1"},
            {"focus": (0.5, 0.5), "tilt_deg": 3.0, "title": "Stop 2"},
            {"focus": (0.7, 0.5), "tilt_deg": 0.0, "at_rest": True, "title": "Stop 3"},
        ],
    )
    assert len(slides) == 3
    p_mid = next(sh for sh in slides[1].shapes if sh.name == "!!canvas::canvas")
    assert abs(p_mid.rotation - 3.0) < 1e-4
    assert p_mid.width > d2.sw * 914400  # overscanned to prevent corner gaps

    d3 = DeckBuilder(cache_dir=tmp_path)
    rm = add_canvas_glide_chapter(
        d3, top, [{"focus": (0.3, 0.5), "tilt_deg": 3.0}, {"focus": (0.7, 0.5), "tilt_deg": 3.0}], reduced_motion=True
    )
    p_rm = next(sh for sh in rm[1].shapes if sh.name == "!!canvas::canvas")
    assert p_rm.rotation == 0.0


def test_p1_type_relay_guards_all_multilingual_and_numeric_cases(tmp_path):
    cases = [
        ("Laminar Flow", "Minimal Flow", "byChar", "byChar"),
        ("精准静音风道系统", "静音风道智能控制", "byChar", "byChar"),
        ("AeroCore S1 静音架构", "AeroCore S1 声学核心", "byWord", "byWord"),
        ("29.8 dBA", "21.4 dBA", "byChar", "byWord"),
        ("First paragraph\nline two", "Second text\nline beta", "byChar", "byWord"),
        ("Alpha one\ntwo three", "Gamma four\nfive six", "byChar", "byObject"),
        ("Night Light Studio", "Quantum Telemetry Grid", "byChar", "byObject"),
        ("AeroCore S1 M1", "AeroCore S1 Pro", "byChar", "byWord"),
        ("Caf\u00e9", "Cafe\u0301!", "byChar", "byObject"),
    ]
    for idx, (ta, tb, pref, expected_opt) in enumerate(cases):
        d = DeckBuilder(cache_dir=tmp_path)
        sa = d.new_slide()
        sb = d.new_slide()
        d.text(sa, 1, 2, 10, 1.5, ta, size=36, name=f"!!txt_{idx}")
        d.text(sb, 1, 2, 10, 1.5, tb, size=36, name=f"!!txt_{idx}")
        if idx == 0:
            # Also confirm sibling decimal on the same slide downgrades slide-wide byChar!
            d.text(sa, 1, 5, 4, 1, "29.8 dBA", size=24, name="!!sibling")
            d.text(sb, 1, 5, 4, 1, "21.4 dBA", size=24, name="!!sibling")
            res = analyze_type_relay(sa, sb, preferred_option=pref)
            assert res["selected_option"] == "byWord"
            continue
        res = apply_type_relay(sa, sb, preferred_option=pref)
        assert res["selected_option"] == expected_opt, (idx, ta, tb, res)


def test_p2_scale_cue_uses_from_to_settle_and_tactile_helpers(tmp_path):
    d = DeckBuilder(cache_dir=tmp_path)
    s = d.new_slide()
    box = d.rect(s, 2.0, 2.0, 4.0, 1.5, fill="182032", name="!!card")
    n = apply_relay_entrance(s, [box.shape_id], delay_ms=45, dur_ms=480, distance_px=16, scale_cue=0.98)
    assert n == 1
    timing = s._element.find(f"{{{P_NS}}}timing")
    assert timing is not None
    # Verify <p:animScale> uses <p:from> -> <p:to 100000> instead of destructive <p:by>
    scales = list(timing.iter(f"{{{P_NS}}}animScale"))
    assert len(scales) == 1
    assert scales[0].find(f"{{{P_NS}}}by") is None
    fr = scales[0].find(f"{{{P_NS}}}from")
    to = scales[0].find(f"{{{P_NS}}}to")
    assert fr is not None and fr.get("x") == "98000" and fr.get("y") == "98000"
    assert to is not None and to.get("x") == "100000" and to.get("y") == "100000"
    # Zero clickEffect nodes on entrance
    assert all(ctn.get("nodeType") != "clickEffect" for ctn in timing.iter(f"{{{P_NS}}}cTn"))

    # Toggleable sheen & quiet ambient glow respect enabled / reduced_motion
    sheen = add_specular_sheen(s, (2.0, 2.0, 4.0, 1.5), enabled=True)
    assert sheen is not None
    tags = [ch.tag.rsplit("}", 1)[-1] for ch in sheen._element.spPr]
    assert "gradFill" in tags and "ln" in tags and tags.index("gradFill") < tags.index("ln")
    assert add_specular_sheen(s, (2.0, 2.0, 4.0, 1.5), enabled=False) is None
    assert add_specular_sheen(s, (2.0, 2.0, 4.0, 1.5), reduced_motion=True) is None
    assert add_quiet_ambient_glow(d, s, 4.0, 3.0, 3.0, "5AC8FA", reduced_motion=False) is not None
    assert add_quiet_ambient_glow(d, s, 4.0, 3.0, 3.0, "5AC8FA", reduced_motion=True) is None


def test_p3_p4_relay_demos_and_qa_without_pyav(tmp_path):
    from examples.motion_showcase.build_motion_showcase import _render_chart_card
    from examples.relay.build_relay_demos import (
        build_aerocore_6slide_cut,
        build_aerocore_20slide_relay,
        build_software_ui_relay_demo,
    )

    six = build_aerocore_6slide_cut(tmp_path / "out")
    full = build_aerocore_20slide_relay(tmp_path / "out", recorded=False)
    rec = build_aerocore_20slide_relay(tmp_path / "out", recorded=True)
    soft = build_software_ui_relay_demo(tmp_path / "out")

    for p in (six, full, soft):
        clk = check_live_deck_click_discipline(p)
        assert clk["passed"] is True, clk
        aud = audit_continuity(p, profile="showcase" if p is full else "standard")
        assert aud["passed"] is True
        assert aud["advisories"] == []
        assert aud["local_advisories"] == []

    inv = build_editable_media_inventory(full)
    assert inv["video_slides"] == []
    assert inv["editable_text_count"] >= 35
    rec_aud = audit_continuity(rec, profile="showcase")
    assert rec_aud["metrics"]["8_static_reading_time_sec"] == 40.0

    baked = _render_chart_card(tmp_path / "baked.png", omit_bar_indices=())
    clean = _render_chart_card(tmp_path / "clean.png", omit_bar_indices=(2,))
    assert check_duplicate_metric_residue(baked)["passed"] is False
    assert check_duplicate_metric_residue(clean)["passed"] is True

    # Verify native RELAY builders execute cleanly even when `av` (PyAV) is completely absent
    code = (
        "import sys; sys.modules['av'] = None; "
        f"from pathlib import Path; "
        f"from examples.relay.build_relay_demos import build_software_ui_relay_demo; "
        f"p = build_software_ui_relay_demo(Path({repr(str(tmp_path / 'no_av'))})); "
        "assert p.is_file()"
    )
    proc = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, check=False)
    assert proc.returncode == 0, proc.stderr

    # Verify true black vs bright typography on obsidian black backdrop
    import av
    import numpy as np

    dk_black = DeckBuilder(cache_dir=tmp_path)
    dk_black.new_slide()
    dk_black.new_slide()
    set_morph(dk_black.prs.slides[1], dur=400)
    bp = tmp_path / "btest.pptx"
    dk_black.save(bp)

    def _mk_vid(frames_arr: list[np.ndarray], out_p: Path) -> Path:
        with av.open(str(out_p), mode="w") as c:
            s = c.add_stream("libx264", rate=30)
            s.width, s.height, s.pix_fmt = 320, 180, "yuv420p"
            for fr in frames_arr:
                for pkt in s.encode(av.VideoFrame.from_ndarray(fr, format="rgb24")):
                    c.mux(pkt)
            for pkt in s.encode(None):
                c.mux(pkt)
        return out_p

    # Dark obsidian slide with bright 30x30 text box has low mean_luma (~3) but high p99 (~240): NOT black
    obs = np.zeros((180, 320, 3), dtype=np.uint8)
    obs[75:105, 130:190] = 240
    obs2 = np.zeros((180, 320, 3), dtype=np.uint8)
    obs2[75:105, 180:240] = 240
    grad_dark = [obs] * 3 + [((1 - k / 5) * obs + (k / 5) * obs2).astype(np.uint8) for k in range(6)] + [obs2] * 3
    v_ok = _mk_vid(grad_dark, tmp_path / "obs_ok.mp4")
    r_ok = measure_all_transitions_pts(bp, v_ok, decode_width=320)
    assert r_ok["black_frames"] == []
    assert r_ok["passed"] is True

    # Pure blackout middle frames: MUST be flagged
    pure_blk = [obs] * 3 + [np.zeros((180, 320, 3), dtype=np.uint8)] * 4 + [obs2] * 3
    v_blk = _mk_vid(pure_blk, tmp_path / "blk_fail.mp4")
    r_blk = measure_all_transitions_pts(bp, v_blk, decode_width=320)
    assert r_blk["black_frames"]
    assert r_blk["passed"] is False


def test_relay_public_brief_uses_actual_poses_and_preserves_static(tmp_path):
    img = tmp_path / "ui.png"
    Image.new("RGB", (640, 360), "teal").save(img)
    for field, poses, expected in [
        ("relay_scan", [(0.1, 0.25, 0.2, 0.35), (0.6, 0.25, 0.2, 0.35)], "optical_scan"),
        ("relay_turn", [(0, 0), (26, 8)], "camera_rotation_3d"),
    ]:
        for reduced in [False, True]:
            items = [SlideInput("UI", assets=[img], **{field: pose}) for pose in poses]
            brief = PresentationBrief("Demo", slides_input=items, reduced_motion=reduced)
            d = DeckBuilder.from_brief(brief, cache_dir=tmp_path)
            out = tmp_path / f"{field}_{reduced}.pptx"
            d.save(out)
            beat = d.direction_plan.storyboard[0]
            if reduced:
                assert beat.transition_kind != "morph"
                assert "scene3d" not in d.prs.slides[1]._element.xml
                continue
            assert beat.recommended_transition == expected
            assert beat.lead_actor in verify_saved_relay_pptx(out)["transitions"][0]["verified_actors"]
            if field == "relay_scan":
                assert round(beat.local_anchor[0], 5) == 0.2 and round(beat.target_local_anchor[0], 5) == 0.7


def test_relay_qa_rejects_click_blocked_swaps_and_stale_time_budget(tmp_path):
    from scripts.art_director import ArtDirector

    dk = DeckBuilder(cache_dir=tmp_path)
    a, b = dk.new_slide(), dk.new_slide()
    for i, sl in enumerate((a, b)):
        img = tmp_path / f"{i}.png"
        Image.new("RGB", (160, 90), ("red", "blue")[i]).save(img)
        pic = sl.shapes.add_picture(str(img), Inches(1), Inches(1))
        pic.name = "!!turn"
        inject_scene3d(pic, yaw_deg=i * 20)
    assert not check_actor_identity(a, b, "!!turn")["verified"]
    set_morph(b, adv_click=False)
    out = tmp_path / "click_blocked.pptx"
    dk.save(out)
    assert check_live_deck_click_discipline(out)["disabled_advance_slides"] == [2]
    plan = ArtDirector().design(PresentationBrief("Demo", slides_input=[SlideInput("A"), SlideInput("B")]))
    plan.estimated_duration_min = 0.002
    plan.balance_timing()
    assert plan.storyboard[0].resolved_path == "none"
    assert plan.storyboard[0].fallback_reason == "time_budget"


def test_pts_detects_true_single_frame_jump_and_rejects_spare_windows(tmp_path, monkeypatch):
    import numpy as np

    from scripts import relay_qa

    d = DeckBuilder(cache_dir=tmp_path)
    d.new_slide()
    set_morph(d.new_slide())
    out = tmp_path / "two.pptx"
    d.save(out)

    def decode(path, width, wanted=None):
        for i, level in enumerate(levels):
            if wanted is None or i in wanted:
                yield i, i / 30, np.full((36, 64, 3), level, dtype=np.uint8)

    monkeypatch.setattr(relay_qa, "iter_frames", decode)
    levels = [35] * 5 + [180] + [35] * 5
    jump = measure_all_transitions_pts(out, "test.mp4")
    assert jump["jump_frame_indices"] == [5] and jump["single_frame_jumps"] == [2]
    assert not jump["passed"]
    levels = [35, 37, 39, 41] + [43] * 20 + [45, 47, 49, 51]
    mismatch = measure_all_transitions_pts(out, "test.mp4")
    assert mismatch["detected_motion_windows"] == 2
    assert not mismatch["passed"] and not mismatch["covers_last_transition"]


def test_static_lens_is_not_a_passing_motion_calibration(tmp_path, monkeypatch):
    import numpy as np

    from scripts import frame_scan
    from scripts.relay_engine import measure_optical_scan_drift

    ref = np.zeros((96, 96, 3), dtype=np.uint8)
    ref[34:62, 34:62] = 75
    ref[41:55, 48] = ref[48, 41:55] = 255

    def still(path, width):
        for i in range(5):
            yield i, i / 30, ref

    monkeypatch.setattr(frame_scan, "iter_frames", still)
    report = measure_optical_scan_drift(
        tmp_path / "static.mp4", Image.fromarray(ref), [(48, 48)],
        dim_base_image=Image.new("RGB", (96, 96)), window_radius_px=32, margin_px=5, search_r=3,
    )
    assert report["max_drift_px"] == 0
    assert report["travel_px"] == 0 and not report["passed_2px"]


def test_character_morph_respects_unchanged_sibling(tmp_path):
    d = DeckBuilder(cache_dir=tmp_path)
    a, b = d.new_slide(), d.new_slide()
    for slide, text in ((a, "FLOW"), (b, "WOLF")):
        d.text(slide, 1, 1, 4, 1, text, size=42, name="!!word")
    assert analyze_type_relay(a, b)["selected_option"] == "byChar"
    for slide in (a, b):
        d.text(slide, 1, 4, 4, 1, "21.4 dBA", size=42, name="!!reading")
    assert analyze_type_relay(a, b)["selected_option"] != "byChar"
