"""MOTIF P0 audit regression tests: whole-slide sweep detection, pacing plateaus & anti-gaming."""

from __future__ import annotations

from PIL import Image
from pptx.util import Inches

from scripts import DeckBuilder, PresentationBrief, SlideInput
from scripts.morph_engine import set_morph
from scripts.qa_runner import run_qa
from scripts.transition_audit import audit_continuity


def _make_sweep_deck(tmp_path, name: str, directions: list[tuple[float, float]], durations: list[int], *, scale: float = 1.0):
    d = DeckBuilder(name, theme="keynote_dark")
    sw, sh = d.sw, d.sh
    slides = [d.new_slide() for _ in range(len(directions) + 1)]
    for i, sl in enumerate(slides):
        d.text(sl, 1.0, 1.0, 5.0, 1.0, f"Heading {i + 1}", size=36, name=f"!!t_{i + 1}")
        d.text(sl, 1.0, 2.5, 6.0, 1.2, f"Body paragraph for slide {i + 1}", size=20, name=f"!!b_{i + 1}")
    for i, ((dx, dy), ms) in enumerate(zip(directions, durations)):
        sa, sb = slides[i], slides[i + 1]
        ox, oy = dx * sw * scale, dy * sh * scale
        # Stage outgoing on sb and incoming on sa
        d.text(sb, 1.0 + ox, 1.0 + oy, 5.0, 1.0, f"Heading {i + 1}", size=36, name=f"!!t_{i + 1}")
        d.text(sb, 1.0 + ox, 2.5 + oy, 6.0, 1.2, f"Body paragraph for slide {i + 1}", size=20, name=f"!!b_{i + 1}")
        d.text(sa, 1.0 - ox, 1.0 - oy, 5.0, 1.0, f"Heading {i + 2}", size=36, name=f"!!t_{i + 2}")
        d.text(sa, 1.0 - ox, 2.5 - oy, 6.0, 1.2, f"Body paragraph for slide {i + 2}", size=20, name=f"!!b_{i + 2}")
        set_morph(sb, dur=ms, mode="replace")
    out = tmp_path / f"{name}.pptx"
    d.save(out)
    return out


def test_alternating_full_slide_sweeps_detected_while_preserving_meaningful_actors(tmp_path):
    dirs = [(-1.0, 0.0) if i % 2 == 0 else (0.0, -1.0) for i in range(11)]
    durs = [760, 860, 1070, 760, 860, 760, 860, 960, 980, 760, 900]
    pptx = _make_sweep_deck(tmp_path, "alt_sweep", dirs, durs)
    rep = audit_continuity(pptx, profile="standard")

    # Strict anti-gaming metric stays untouched
    assert all(len(t["meaningful_actors"]) == 0 for t in rep["transitions"])
    assert rep["metrics"]["1_subject_continuity_rate"] == 0.0

    # New independent observed-motion classifier catches ALL 11 edges
    assert rep["metrics"]["whole_slide_sweep_count"] == 11
    assert all(t["observed_motion_class"] == "whole_slide_sweep" for t in rep["transitions"])
    codes = {a["code"] for a in rep["advisories"]}
    assert "WHOLE_SLIDE_SWEEP_RUN" in codes
    assert "SWEEP_DOMINANCE" in codes

    # qa_runner surfaces advisories in JSON and Markdown
    qa = run_qa(pptx, out_dir=tmp_path / "qa", continuity_profile="standard")
    md = (tmp_path / "qa" / "qa_report.md").read_text("utf-8")
    assert "WHOLE_SLIDE_SWEEP_RUN" in md
    assert "SWEEP_DOMINANCE" in md
    assert any(a["code"] == "WHOLE_SLIDE_SWEEP_RUN" for a in qa["continuity"]["advisories"])


def test_same_direction_plateau_catches_exact_span(tmp_path):
    dirs = [(-1.0, 0.0)] * 9
    durs = [1080] * 9
    pptx = _make_sweep_deck(tmp_path, "uniform_pan", dirs, durs)
    rep = audit_continuity(pptx, profile="standard")
    by_code = {a["code"]: a for a in rep["local_advisories"]}
    assert "WHOLE_SLIDE_SWEEP_RUN" in by_code
    assert by_code["WHOLE_SLIDE_SWEEP_RUN"]["from"] == 1
    assert by_code["WHOLE_SLIDE_SWEEP_RUN"]["to"] == 10
    assert "PACING_PLATEAU_VISIBLE" in by_code
    assert by_code["PACING_PLATEAU_VISIBLE"]["from"] == 1
    assert by_code["PACING_PLATEAU_VISIBLE"]["to"] == 10
    assert by_code["PACING_PLATEAU_VISIBLE"]["spread_ms"] == 0


def test_shortened_and_diagonal_sweeps_still_flagged(tmp_path):
    dirs = [(-0.72, 0.0), (0.0, -0.72), (-0.65, -0.45), (-0.70, 0.0)]
    durs = [820, 910, 740, 1020]
    pptx = _make_sweep_deck(tmp_path, "short_diag", dirs, durs, scale=1.0)
    rep = audit_continuity(pptx, profile="standard")
    assert all(t["observed_motion_class"] == "whole_slide_sweep" for t in rep["transitions"])
    assert any(a["code"] == "WHOLE_SLIDE_SWEEP_RUN" for a in rep["advisories"])


def test_unmatched_stripped_names_reported_honestly(tmp_path):
    d = DeckBuilder("stripped", theme="keynote_dark")
    s1, s2 = d.new_slide(), d.new_slide()
    d.text(s1, 1.0, 1.0, 8.0, 1.5, "Large visible text block A", size=40, name="unmatched_a")
    d.text(s2, 1.0, 1.0, 8.0, 1.5, "Large visible text block B", size=40, name="unmatched_b")
    set_morph(s2, dur=800, mode="replace")
    out = tmp_path / "stripped.pptx"
    d.save(out)
    rep = audit_continuity(out, profile="standard")
    t0 = rep["transitions"][0]
    assert t0["unmatched_visible_ratio"] > 0.9
    assert t0["observed_motion_class"] == "static_or_unmatched"


def test_non_sweep_classes_and_calm_counter_examples_no_false_alarms(tmp_path):
    # 1. Short 2-edge horizontal scroll -> no run or dominance advisory
    pptx_short = _make_sweep_deck(tmp_path, "short_ok", [(-1.0, 0.0), (-1.0, 0.0)], [800, 950])
    rep_short = audit_continuity(pptx_short, profile="standard")
    codes_short = {a["code"] for a in rep_short["advisories"]}
    assert "WHOLE_SLIDE_SWEEP_RUN" not in codes_short
    assert "SWEEP_DOMINANCE" not in codes_short

    # 2. Bilateral opposing entry/exit -> convergent_or_divergent (NOT whole_slide_sweep)
    d = DeckBuilder("bilateral", theme="keynote_dark")
    sw = d.sw
    s1, s2 = d.new_slide(), d.new_slide()
    d.text(s1, 0.8, 2.0, 4.5, 1.2, "Left A", size=32, name="!!l1")
    d.text(s1, 7.8, 2.0, 4.5, 1.2, "Right A", size=32, name="!!r1")
    d.text(s2, -5.0, 2.0, 4.5, 1.2, "Left A", size=32, name="!!l1")
    d.text(s2, sw + 0.5, 2.0, 4.5, 1.2, "Right A", size=32, name="!!r1")
    d.text(s1, -5.0, 2.0, 4.5, 1.2, "Left B", size=32, name="!!l2")
    d.text(s1, sw + 0.5, 2.0, 4.5, 1.2, "Right B", size=32, name="!!r2")
    d.text(s2, 0.8, 2.0, 4.5, 1.2, "Left B", size=32, name="!!l2")
    d.text(s2, 7.8, 2.0, 4.5, 1.2, "Right B", size=32, name="!!r2")
    set_morph(s2, dur=820, mode="replace")
    out_bi = tmp_path / "bilateral.pptx"
    d.save(out_bi)
    rep_bi = audit_continuity(out_bi, profile="standard")
    assert rep_bi["transitions"][0]["observed_motion_class"] == "convergent_or_divergent"

    # 3. Layered parallax (picture moves slow + scaled, text moves fast) -> layered_parallax
    img = tmp_path / "p.png"
    Image.new("RGB", (640, 400), (40, 90, 150)).save(img)
    dp = DeckBuilder("parallax", theme="keynote_dark")
    p1, p2 = dp.new_slide(), dp.new_slide()
    pic1 = p1.shapes.add_picture(str(img), Inches(1.0), Inches(1.5), width=Inches(5.5), height=Inches(3.4))
    pic1.name = "!!pic_a"
    pic2 = p2.shapes.add_picture(str(img), Inches(-3.2), Inches(1.8), width=Inches(4.4), height=Inches(2.7))
    pic2.name = "!!pic_a"
    dp.text(p1, 7.2, 2.0, 4.8, 1.2, "Copy A", size=28, name="!!txt_a")
    dp.text(p2, -6.5, 2.0, 4.8, 1.2, "Copy A", size=28, name="!!txt_a")
    set_morph(p2, dur=920, mode="replace")
    out_px = tmp_path / "parallax.pptx"
    dp.save(out_px)
    rep_px = audit_continuity(out_px, profile="standard")
    assert rep_px["transitions"][0]["observed_motion_class"] == "layered_parallax"

    # 4. reduced_motion & must_be_static -> zero sweep/plateau advisories
    pages = [SlideInput(f"S{i}", summary=f"Content {i}") for i in range(1, 7)]
    dr = DeckBuilder.from_brief(PresentationBrief("RM", slides_input=pages, reduced_motion=True, allow_bridge_slides=False))
    out_rm = tmp_path / "rm.pptx"
    dr.save(out_rm)
    rep_rm = audit_continuity(out_rm, profile="standard")
    assert not any(a["code"] in {"WHOLE_SLIDE_SWEEP_RUN", "SWEEP_DOMINANCE", "PACING_PLATEAU_VISIBLE"} for a in rep_rm["advisories"])
