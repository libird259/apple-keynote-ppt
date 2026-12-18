"""Stage P0-P4 tests for apple-keynote-ppt v3.3.0 RELAY candidate."""
from __future__ import annotations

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
from scripts.relay_engine import (
    check_actor_identity,
    resolve_anchor_to_slide,
    verify_saved_relay_pptx,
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
