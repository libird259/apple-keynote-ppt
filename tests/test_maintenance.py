"""Uncurated briefs, incomplete render evidence and distribution boundaries."""

import json
import os
import subprocess
import sys
from zipfile import ZipFile

import numpy as np
import pytest
from PIL import Image
from pptx import Presentation

import scripts
from scripts import (
    DeckBuilder,
    InvalidParameterError,
    PresentationBrief,
    SlideInput,
    add_canvas_glide_chapter,
    analyze_type_relay,
)
from scripts.audit_structure import audit_structure
from scripts.morph_engine import set_morph
from scripts.qa_runner import run_qa


def render(tmp_path, entry):
    deck = DeckBuilder.from_brief(PresentationBrief("Report", slides_input=[entry]), cache_dir=tmp_path)
    path = tmp_path / "out.pptx"
    deck.save(path)
    assert audit_structure(path)["passed"]
    return Presentation(path).slides[0]


@pytest.mark.parametrize("entry", [
    SlideInput("", summary="本周进展与风险 / Status and risks " * 15),
    SlideInput("交付周报 / Delivery", points=["进展：本周发布验收完成。" * 9] + [f"{i}. Pending" for i in range(8)]),
    SlideInput("技术周报 Review 风险与交付节奏 " * 10, summary="摘要", points=["进展", "风险"]),
    SlideInput("结果", summary="交付风险：UI 团队需确认窄屏布局，QA 将复测高分屏。" * 18, metrics=["+18%"]),
])
def test_dense_text_fits_without_truncation(tmp_path, entry):
    slide = render(tmp_path, entry)
    shapes = [s for s in slide.shapes if s.has_text_frame and s.text]
    expected = [entry.title, entry.summary, *entry.points, *entry.metrics]
    assert sorted(s.text for s in shapes) == sorted(filter(None, expected))
    assert all(r.font.size.pt >= 12 for s in shapes for p in s.text_frame.paragraphs for r in p.runs)
    ordered = sorted(shapes, key=lambda s: s.top)
    assert all(a.top + a.height <= b.top + 1 for a, b in zip(ordered, ordered[1:]))


def test_pasted_windows_text_preserves_bullets_and_source(tmp_path):
    entry = SlideInput("本周上线\r\n发布", points="Doing QA", speaker_notes="A\rB")
    slide = render(tmp_path, entry)
    assert [s.text for s in slide.shapes if s.has_text_frame and s.text] == ["本周上线\n发布", "Doing QA"]
    assert slide.notes_slide.notes_text_frame.text == "A\nB"
    assert entry.title == "本周上线\r\n发布" and entry.points == "Doing QA"


@pytest.mark.parametrize("entry", [
    SlideInput("", points=["  "]), SlideInput("Report", points=["行" * 55] * 35),
    SlideInput("Report", specs=["abc"]), SlideInput("Report", series=[("A", "5%")]),
    SlideInput("Report", points=[None]), SlideInput("Report", assets=None),
    SlideInput("Report", detail_zoom="120%"), SlideInput("Report", focus=(None, .2)),
])
def test_invalid_brief_reports_slide(tmp_path, entry):
    with pytest.raises(InvalidParameterError, match="Slide 1"):
        render(tmp_path, entry)


@pytest.mark.parametrize("size", [(1200, 100), (100, 1200)])
def test_extreme_interface_image_keeps_proportions(tmp_path, size):
    path = tmp_path / "screen.png"
    Image.new("RGB", size, "navy").save(path)
    page = render(tmp_path, SlideInput("系统", assets=[path], content_kind="interface", summary="操作系统 / Updates " * 8))
    pics = [s for s in page.shapes if hasattr(s, "image") and s.image.size == size]
    assert pics
    for pic in pics:
        w = size[0] * (1 - pic.crop_right - pic.crop_left)
        h = size[1] * (1 - pic.crop_top - pic.crop_bottom)
        assert min(w, h) > 0
        assert pic.width / pic.height == pytest.approx(w / h, rel=.002)


@pytest.mark.parametrize("scan", [(0, 0, 1e-8, .5), ("20%", 0, .2, .2), (0, 0, float("nan"), .2)])
def test_optical_scan_rejects_collapsed_or_malformed_coordinates(tmp_path, scan):
    path = tmp_path / "base.png"
    Image.new("RGB", (600, 90)).save(path)
    with pytest.raises(InvalidParameterError, match="Slide 1"):
        render(tmp_path, SlideInput("check", assets=[path], relay_scan=scan))


@pytest.mark.parametrize("stop", [
    {"zoom": float("inf")}, {"focus": (-3, 20)}, {"tilt_deg": float("nan")},
    {"box": (0, 0, 1, 0)}, {"caption": "周报 " * 110}, {"duration_ms": 0}, {"title": 1},
])
def test_bad_second_stop_leaves_deck_intact(tmp_path, stop):
    path = tmp_path / "base.png"
    Image.new("RGB", (600, 90)).save(path)
    d = DeckBuilder(cache_dir=tmp_path)
    first = d.new_slide()
    with pytest.raises(InvalidParameterError, match="stop 2"):
        add_canvas_glide_chapter(d, path, [{}, stop])
    assert list(d.prs.slides) == [first]


@pytest.mark.parametrize("label", ["👍🏽", "🇨🇳", "👩🏾‍💻", "A\vB", "e\u0301"])
def test_type_relay_keeps_complex_sibling_intact(tmp_path, label):
    d = DeckBuilder(cache_dir=tmp_path)
    a, b = d.new_slide(), d.new_slide()
    for sl, word in zip((a, b), ("FLOW", "WOLF")):
        d.text(sl, 1, 2, 3, 1, word, name="!!word")
        d.text(sl, 1, 5, 3, 1, label, name="!!label")
    assert analyze_type_relay(a, b)["selected_option"] != "byChar"


@pytest.mark.parametrize("code", ["FILE_MISSING", "BAD_PPTX_ZIP", "BAD_PPTX_PARTS", "EMPTY_DECK"])
def test_broken_package_still_produces_reports(tmp_path, code, monkeypatch):
    p = tmp_path / "broken.pptx"
    if code == "BAD_PPTX_ZIP":
        p.write_bytes(b"broken")
    elif code == "BAD_PPTX_PARTS":
        with ZipFile(p, "w") as zf:
            zf.writestr("unused", "")
    elif code == "EMPTY_DECK":
        Presentation().save(p)
    monkeypatch.setattr("scripts.qa_runner.is_powerpoint_available", lambda: pytest.fail("must not run COM"))
    rep = run_qa(p, out_dir=tmp_path, export_com=True, auto_fix=True, continuity_profile="standard")
    assert rep["status"] == "FAIL" and not rep["passed"]
    assert rep["tier2"]["skipped"] and rep["tier3"]["skipped"]
    assert code in (tmp_path / "qa_report.md").read_text("utf8")
    assert json.loads((tmp_path / "qa_report.json").read_text("utf8"))["tier1"]["slides"] == 0


def pair(tmp_path, morph=True):
    d = DeckBuilder(cache_dir=tmp_path)
    for x in (1, 6):
        sl = d.new_slide()
        d.rect(sl, x, 2, 2, 2, fill="234567", name="!!card")
    if morph:
        set_morph(sl)
    path = tmp_path / "pair.pptx"
    d.save(path)
    return path


@pytest.mark.parametrize("case", ["smooth", "missing", "reverse", "decode_failure", "jump"])
def test_combined_qa_uses_two_decodes_and_reports_uncertainty(tmp_path, monkeypatch, case):
    calls = []

    def frames(path, width, wanted=None):
        assert width == 480
        calls.append(wanted)
        if wanted and case == "decode_failure":
            return
        for i in range(36):
            if wanted is None or i in wanted:
                frame = np.full((90, 160, 3), 25, dtype=np.uint8)
                x = 4 + 4 * i
                if case == "reverse" and i == 16:
                    x -= 8
                frame[:, x:x + 3] = [255, 147, 60]
                if case == "jump" and i == 17:
                    frame[:] = 0
                yield i, i / 30, frame

    monkeypatch.setattr("scripts.frame_scan.iter_frames", frames)
    monkeypatch.setattr("scripts.audit_motion.iter_frames", frames)
    clip = tmp_path / "stub.mp4"
    clip.write_bytes(b"test")
    rep = run_qa(pair(tmp_path), out_dir=tmp_path, mp4_path=clip, continuity_profile="standard",
                 sweep_color="00FF00" if case == "missing" else "FF933C", sweep_window=(1, 35))
    assert len(calls) == 2 and calls[0] is None and calls[1]
    if case == "decode_failure":
        assert rep["status"] == "FAIL" and rep["tier3"]["findings"][0]["code"] == "MP4_DECODE_FAILED"
        return
    assert rep["tier3"]["measured_timing_summary"]["total_frames"] == 36
    if case == "jump":
        assert rep["tier3"]["relay_qa"]["jump_frame_indices"] == [17]
        assert rep["checks"]["relay"]["status"] != "PASS"
        return
    assert rep["checks"]["relay"]["status"] == "PASS"
    state = {"missing": "PARTIAL", "smooth": "PASS", "reverse": "NEEDS_VISUAL_REVIEW"}[case]
    assert rep["checks"]["sweep"]["status"] == state
    assert f"| sweep | {state} |" in (tmp_path / "qa_report.md").read_text("utf8")
    assert not rep["passed"]  # No static slide export


def test_repaired_copy_rejects_stale_evidence(tmp_path):
    rep = run_qa(pair(tmp_path, morph=False), auto_fix=True, png_dir=tmp_path, mp4_path=tmp_path / "old.mp4")
    assert rep["autofixes_applied"] and rep["status"] == "PARTIAL"
    assert "repaired copy" in rep["tier2"]["reason"] and rep["tier3"]["skipped"]


def test_environment_probe_respects_disabled_tools():
    env = dict(os.environ, AKP_DISABLE_BLENDER="1", AKP_DISABLE_COM="1")
    data = json.loads(subprocess.check_output([sys.executable, "-m", "scripts.qa_runner", "--check-env"], env=env))
    assert not data["powerpoint_com"] and not data["blender"]
    assert all(isinstance(data[k], bool) for k in ("pyav", "ffmpeg", "ffprobe"))


def test_experimental_effects_stay_private():
    names = {name.lower() for name in [*scripts.__all__, *scripts.list_transitions()]}
    assert not any("iris" in name or "rack_focus" in name for name in names)


@pytest.mark.parametrize("damage", ["root", "width"])
def test_corrupt_shape_cannot_crash_qa(tmp_path, damage):
    src = pair(tmp_path)
    path = tmp_path / "broken.pptx"
    with ZipFile(src) as original, ZipFile(path, "w") as broken:
        for name in original.namelist():
            data = original.read(name)
            if name == "ppt/slides/slide1.xml":
                data = b"<sld/>" if damage == "root" else data.replace(b'cx="', b'cx="bad')
            broken.writestr(name, data)
    report = run_qa(path, continuity_profile="standard", auto_fix=True)
    assert report["status"] == "FAIL" and report["tier1"]["findings"][-1]["code"] == "BAD_PPTX_PARTS"


def test_failed_navigation_and_com_export_reported(tmp_path, monkeypatch):
    path = pair(tmp_path)
    monkeypatch.setattr("scripts.qa_runner.is_powerpoint_available", lambda: True)

    def export(*args, **kwargs):
        raise scripts.PowerPointComError("Office unavailable")

    monkeypatch.setattr("scripts.qa_runner.run_com_pipeline", export)
    report = run_qa(path, export_com=True)
    assert report["status"] == "FAIL" and report["tier3"]["skipped"]
    assert report["com_report"]["errors"] == ["Office unavailable"]
    ss = dict(forward_visited=[1], reverse_ok=True, goto_ok=True)
    monkeypatch.setattr("scripts.qa_runner.run_com_pipeline", lambda *a, **k: dict(ok=True, slideshow_verification=ss))
    report = run_qa(path, export_com=True, verify_slideshow=True)
    assert report["checks"]["slideshow"]["status"] == "FAIL"


def test_native_brief_turn_uses_real_spatial_checks(tmp_path, monkeypatch):
    image = tmp_path / "screen.png"
    Image.new("RGB", (640, 360), "teal").save(image)
    deck = DeckBuilder.from_brief(PresentationBrief("UI", slides_input=[
        SlideInput("UI", assets=[image], relay_turn=pose) for pose in [(0, 0), (26, 8)]
    ]), cache_dir=tmp_path)
    path = tmp_path / "turn.pptx"
    deck.save(path)

    def frames(path, width, wanted=None):
        if width != 160:
            assert width == 480
        for i in range(36):
            if wanted is None or i in wanted:
                frame = np.full((90, 160, 3), 24, dtype=np.uint8)
                frame[10:80, 30 + i:130] = 180
                yield i, i / 30, frame

    monkeypatch.setattr("scripts.frame_scan.iter_frames", frames)
    monkeypatch.setattr("scripts.audit_motion.iter_frames", frames)
    clip = tmp_path / "stub.mp4"
    clip.write_bytes(b"test")
    pngs = tmp_path / "pngs"
    pngs.mkdir()
    for i, _, frame in frames(clip, 160, {0, 35}):
        Image.fromarray(frame).save(pngs / f"page{1 if i == 0 else 2}.png")
    report = run_qa(path, mp4_path=clip, png_dir=pngs, visual_reviewed=True)
    check = report["tier3"]["timeline"][0]["strata_qa"]
    assert check["unverified_checks"] == ["layer_registration"]
    assert report["checks"]["strata"]["status"] == "PARTIAL"
    assert not report["passed"]
