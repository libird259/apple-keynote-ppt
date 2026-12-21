"""Generalization, negative-control, and 36-catalog regression tests for MOTIF choreography."""

from __future__ import annotations

import json
from pathlib import Path
from unittest.mock import patch

from PIL import Image, ImageDraw
from pptx import Presentation

import scripts
from scripts import DeckBuilder, PresentationBrief, SlideInput, list_transitions
from scripts.choreography_engine import ChoreographyEngine
from scripts.motif_adapters import CAPABILITY_MATRIX_36
from scripts.qa_runner import audit_structure, run_qa
from scripts.transition_audit import audit_continuity


def _make_photo(path: Path, color: tuple[int, int, int], accent: tuple[int, int, int], *, label_idx: int) -> str:
    img = Image.new("RGB", (960, 640), color)
    draw = ImageDraw.Draw(img)
    x0 = 120 + (label_idx % 4) * 140
    draw.rounded_rectangle((x0, 140, x0 + 260, 480), radius=36, fill=accent)
    draw.ellipse((60 + label_idx * 40, 80, 220 + label_idx * 40, 240), fill=(245, 245, 245))
    img.save(path)
    return str(path)


def test_catalog_frozen_36_and_matrix_complete():
    catalog = list_transitions()
    assert len(catalog) == 36
    assert set(CAPABILITY_MATRIX_36.keys()) == set(catalog)
    assert scripts.__version__ == "3.5.0"
    for tid, meta in CAPABILITY_MATRIX_36.items():
        assert meta["auto_tier"] in ("auto_primary", "auto_conditional", "explicit_only"), tid
        assert meta["native_editable"] is True
        assert isinstance(meta["bridge_required"], bool)
        if meta["auto_tier"] == "auto_primary":
            assert meta["bridge_required"] is False
        assert meta["shared_implementation"]
        assert meta["fallback_rule"]


def test_from_brief_never_leaks_demo_assets_or_calls_apply(tmp_path):
    calls: list[str] = []
    orig = ChoreographyEngine.apply

    def _trace(self, *args, **kwargs):
        calls.append(str(args[0] if args else kwargs.get("transition_id")))
        return orig(self, *args, **kwargs)

    pages = [
        SlideInput("Station Overview", summary="Field commissioning notes across three bays."),
        SlideInput("Bay Metrics", points=["Average cycle time 18 min", "Peak load stayed nominal"]),
        SlideInput("18 min", summary="Measured across morning shift checks."),
        SlideInput("Options", points=["Option A: North bay", "Option B: East bay"]),
        SlideInput("Wrap Up", summary="Proceed to staged validation."),
    ]
    with patch.object(ChoreographyEngine, "apply", _trace):
        deck = DeckBuilder.from_brief(
            PresentationBrief("Commissioning", slides_input=pages, allow_bridge_slides=False),
            cache_dir=tmp_path / "cache",
        )
        out = tmp_path / "clean.pptx"
        deck.save(out)
    assert calls == []
    prs = Presentation(out)
    all_text = "\n".join(
        sh.text for sl in prs.slides for sh in sl.shapes if getattr(sh, "has_text_frame", False)
    )
    assert "GRAPHITE" not in all_text
    assert "PrismPro" not in all_text
    assert len(prs.slides) == len(pages)


def test_pure_text_12_slide_inline_relay_sync_diversity_and_zero_warnings(tmp_path):
    pages = [
        SlideInput("Field Trial", summary="Six-week timing review across depot shifts."),
        SlideInput("Scope", points=["Nightly intake", "Weekend surge", "Return audit"]),
        SlideInput("Intake Bottleneck", points=["Average wait is 14 min", "Drop-off takes 45 s"]),
        SlideInput("14 min", summary="Queue reached outside canopy during peak hours."),
        SlideInput("Three Sites", points=["North hall", "East gate", "South wing"]),
        SlideInput("Two Options", points=["Option A: Extra signage", "Option B: Relocate chute"]),
        SlideInput("Rollout Steps", points=["1. Mark lane", "2. Log queue", "3. Review placement"]),
        SlideInput("Mid-term Check", points=["North bay cleared faster", "East gate stayed busy"]),
        SlideInput("Shift Comparison", metrics=["14 min", "5 min"], points=["Before average 14 min", "After average 5 min"]),
        SlideInput("5 min remains noticeable", summary="Visitors still detour from the study annex."),
        SlideInput("Decision", specs=[("Signage", "Immediate"), ("Chute move", "Q2 review")]),
        SlideInput("Next Check", summary="Confirm stability over four additional weeks."),
    ]
    brief = PresentationBrief(
        "Depot Timing",
        slides_input=pages,
        target_slides=len(pages),
        duration_min=4,
        allow_bridge_slides=False,
    )
    deck = DeckBuilder.from_brief(brief, cache_dir=tmp_path / "pure")
    orig = tmp_path / "pure.pptx"
    deck.save(orig)
    orig_bytes = orig.read_bytes()

    st = audit_structure(orig)
    ct = audit_continuity(orig, profile="standard")
    assert st["errors"] == 0
    assert st["warnings"] == 0
    assert st["transition_mix"]["morph_count"] == len(pages) - 1
    assert ct["advisories"] == []
    for beat in deck.direction_plan.storyboard:
        if beat.candidates_considered:
            selected = [r["transition_id"] for r in beat.candidates_considered if r["selected"]]
            assert selected == [beat.recommended_transition]


    obs_classes = [t["observed_motion_class"] for t in ct["transitions"]]
    assert obs_classes.count("whole_slide_sweep") <= 3
    assert len(set(obs_classes)) >= 4

    # Check inline numeric relay produces zero duplicate corner badge on Slide 3 & Slide 10
    prs = Presentation(orig)
    for slide_idx, tok in [(2, "14 min"), (9, "5 min")]:
        vis = [
            s.text for s in prs.slides[slide_idx].shapes if s.has_text_frame
            and s.left + s.width > 0 and s.top + s.height > 0
            and s.left < prs.slide_width and s.top < prs.slide_height
        ]
        assert sum(t.count(tok) for t in vis) == 1

    # Edit-once sync on Slide 4 hero metric (14 min -> 16 min) propagates to Slide 3 inline box
    edited = tmp_path / "edited.pptx"
    for sh in prs.slides[3].shapes:
        if sh.has_text_frame and sh.text.strip() == "14 min":
            sh.text_frame.paragraphs[0].runs[0].text = "16 min"
            break
    prs.save(edited)
    qa1 = run_qa(edited, out_dir=tmp_path / "qa1", auto_fix=True)
    assert qa1["autofix_rounds"] == 1
    fixed = Presentation(qa1["audited_pptx"])
    assert any(sh.text.strip() == "16 min" for sh in fixed.slides[2].shapes if sh.has_text_frame)

    # Both neighbours also carry a copy used during entry/exit.
    key = next(s.name for s in fixed.slides[2].shapes if s.has_text_frame and s.text.strip() == "16 min")
    copies = [(i, s.text.strip()) for i, page in enumerate(fixed.slides) for s in page.shapes if s.name == key]
    assert copies == [(i, "16 min") for i in range(1, 5)]

    # Second pass strictly idempotent
    qa2 = run_qa(qa1["audited_pptx"], out_dir=tmp_path / "qa2", auto_fix=True)
    assert qa2["autofix_rounds"] == 0
    assert orig.read_bytes() == orig_bytes

    # Manual conflict on Slide 3 inline replica stops overwrite safely
    conflict = tmp_path / "conflict.pptx"
    p_c = Presentation(qa1["audited_pptx"])
    for sh in p_c.slides[2].shapes:
        if sh.has_text_frame and sh.text.strip() == "16 min":
            sh.text_frame.paragraphs[0].runs[0].text = "19 min"
            break
    p_c.save(conflict)
    qa_c = run_qa(conflict, out_dir=tmp_path / "qa_c", auto_fix=True)
    assert qa_c["tier1"]["replica_sync"]["conflict_count"] >= 1


def test_distinct_photo_12_slide_deck_avoids_sweep_runs_and_plateaus(tmp_path):
    photos = [
        _make_photo(
            tmp_path / f"p{i}.png",
            (28 + (i * 17) % 160, 42 + (i * 23) % 150, 68 + (i * 31) % 140),
            (220, 120 + (i * 19) % 120, 60 + (i * 29) % 160),
            label_idx=i,
        )
        for i in range(12)
    ]
    pages = [
        SlideInput(
            f"Frame {i + 1}",
            summary=f"Visual detail inspection step {i + 1}.",
            assets=[photos[i]],
        )
        for i in range(12)
    ]
    deck = DeckBuilder.from_brief(
        PresentationBrief("Hardware Tour", slides_input=pages, allow_bridge_slides=False),
        cache_dir=tmp_path / "tour",
    )
    out = tmp_path / "tour.pptx"
    deck.save(out)
    ct = audit_continuity(out, profile="standard")
    st = audit_structure(out)
    assert st["transition_mix"]["morph_count"] == len(pages) - 1
    obs = [t["observed_motion_class"] for t in ct["transitions"]]
    assert obs.count("whole_slide_sweep") <= 4
    codes = {a["code"] for a in ct["advisories"]}
    assert "WHOLE_SLIDE_SWEEP_RUN" not in codes
    assert "PACING_PLATEAU_VISIBLE" not in codes
    findings = {item["code"] for item in st["findings"]}
    assert "MORPH_TRAJECTORY_CROSSING" not in findings
    assert "MORPH_IMAGE_ASSET_SWAP" not in findings
    assert "MORPH_IMAGE_ASSET_SWAP" not in codes
    assert "TEXT_ONLY_MORPH_OVER_IMAGE_CHANGE" not in codes


def test_same_image_sequences_preserve_zero_fades(tmp_path):
    p_a = _make_photo(tmp_path / "a.png", (30, 60, 95), (240, 160, 70), label_idx=0)
    p_b = _make_photo(tmp_path / "b.png", (55, 85, 65), (90, 200, 220), label_idx=2)
    sequences = {
        "AA": [p_a, p_a],
        "AAA": [p_a, p_a, p_a],
        "AAB": [p_a, p_a, p_b],
        "ABA": [p_a, p_b, p_a],
        "ABB": [p_a, p_b, p_b],
        "ABBA": [p_a, p_b, p_b, p_a],
    }
    for name, imgs in sequences.items():
        pages = [SlideInput(f"{name} {i+1}", summary=f"Shot {i+1}", assets=[im]) for i, im in enumerate(imgs)]
        deck = DeckBuilder.from_brief(
            PresentationBrief(name, slides_input=pages, allow_bridge_slides=False),
            cache_dir=tmp_path / f"c_{name}",
        )
        out = tmp_path / f"{name}.pptx"
        deck.save(out)
        st = audit_structure(out)
        assert st["transition_mix"]["morph_count"] == len(pages) - 1, name


def test_photo_table_metric_boundary_keeps_native_table_intact(tmp_path):
    p_a = _make_photo(tmp_path / "hw.png", (35, 50, 75), (210, 140, 80), label_idx=1)
    pages = [
        SlideInput("Device", summary="Bench unit under load.", assets=[p_a]),
        SlideInput("Specs", specs=[("Voltage", "12 V"), ("Current", "2.4 A"), ("Noise", "31 dB")]),
        SlideInput("12 V", summary="Regulated rail verified across cycle."),
    ]
    deck = DeckBuilder.from_brief(
        PresentationBrief("Bench", product_type="research", slides_input=pages, allow_bridge_slides=False),
        cache_dir=tmp_path / "bench",
    )
    out = tmp_path / "bench.pptx"
    deck.save(out)
    prs = Presentation(out)
    assert any(getattr(sh, "has_table", False) for sh in prs.slides[1].shapes) or any(
        "Voltage" in (sh.text or "") for sh in prs.slides[1].shapes if sh.has_text_frame
    )
    st = audit_structure(out)
    assert st["transition_mix"]["morph_count"] == len(pages) - 1


def test_negative_controls_units_roles_reduced_motion_static_and_determinism(tmp_path):
    # 1. Different units / roles must NOT create a bogus metric relay
    mismatch_pages = [
        SlideInput("Baseline", points=["Queue delay was 12 min"]),
        SlideInput("12 kg", summary="Box weight limit during transit."),
        SlideInput("Delta", points=["Saved 12 min vs prior shift"]),
    ]
    d_m = DeckBuilder.from_brief(
        PresentationBrief("Mismatch", slides_input=mismatch_pages, allow_bridge_slides=False),
        cache_dir=tmp_path / "mm",
    )
    assert d_m.direction_plan.storyboard[0].recommended_transition not in ("object_to_typography", "typography_to_object")

    # 2. reduced_motion & must_be_static stay completely non-morph
    static_pages = [SlideInput(f"S{i}", summary="Body copy") for i in range(3)]
    d_red = DeckBuilder.from_brief(
        PresentationBrief("Reduced", slides_input=static_pages, reduced_motion=True, allow_bridge_slides=False),
        cache_dir=tmp_path / "red",
    )
    p_red = tmp_path / "red.pptx"
    d_red.save(p_red)
    assert audit_structure(p_red)["transition_mix"]["morph_count"] == 0

    static_pages2 = [
        SlideInput("A", summary="Body"),
        SlideInput("B", summary="Static", must_be_static=True),
        SlideInput("C", summary="Body"),
    ]
    d_st = DeckBuilder.from_brief(
        PresentationBrief("Static", slides_input=static_pages2, allow_bridge_slides=False),
        cache_dir=tmp_path / "st",
    )
    p_st = tmp_path / "st.pptx"
    d_st.save(p_st)
    assert audit_structure(p_st)["transition_mix"]["morph_count"] == 0

    # 3. Strict determinism across two identical runs
    det_pages = [
        SlideInput("Intro", summary="Plan"),
        SlideInput("Metrics", points=["Average duration 9 min", "Drop-off 30 s"]),
        SlideInput("9 min", summary="Target achieved"),
        SlideInput("Steps", points=["1. Prepare", "2. Execute", "3. Verify"]),
        SlideInput("Close", summary="Done"),
    ]
    r1 = DeckBuilder.from_brief(PresentationBrief("Det", slides_input=det_pages, allow_bridge_slides=False), cache_dir=tmp_path / "d1")
    r2 = DeckBuilder.from_brief(PresentationBrief("Det", slides_input=det_pages, allow_bridge_slides=False), cache_dir=tmp_path / "d2")
    sig1 = [(b.recommended_transition, b.duration_ms) for b in r1.direction_plan.storyboard]
    sig2 = [(b.recommended_transition, b.duration_ms) for b in r2.direction_plan.storyboard]
    assert sig1 == sig2
    assert json.dumps(sig1) == json.dumps(sig2)


def test_preview_promotion_preserves_existing_child_and_conflict(tmp_path):
    """Test the order where the offstage copy is created before the preview."""
    from pptx.util import Inches

    from scripts.morph_engine import inspect_transition
    from scripts.replica_sync import (
        bind_offstage_replica,
        bind_preview_replica,
        inspect_replicas,
        read_binding,
        sync_replicas,
    )

    deck = DeckBuilder.from_brief(PresentationBrief(
        "Schedule", slides_input=[SlideInput(n, summary="Window " + n) for n in ("Alpha", "Beta", "Gamma")],
        allow_bridge_slides=False, target_slides=3,
    ), cache_dir=tmp_path / "sync")
    f = tmp_path / "link.pptx"
    deck.save(f)
    prs = Presentation(f)
    assert all(inspect_transition(prs.slides[i]).is_morph for i in (1, 2))
    children = []
    for i, page in enumerate(prs.slides):
        for sh in list(page.shapes):
            sh._element.getparent().remove(sh._element)
        box = page.shapes.add_textbox(Inches(-5 if i == 0 else 2), Inches(2), Inches(3), Inches(.8))
        box.name = "!!metric_link"
        box.text = "20 ms"
        children.append(box)
    off, preview, source = children
    bind_offstage_replica(preview, off, dx_emu=int(off.left-preview.left), dy_emu=0)
    bind_preview_replica(source, preview, anchor_side="left", anchor_edge_emu=int(preview.left),
                         max_w_emu=int(preview.width), base_pt=24)
    assert read_binding(off)["sourceUid"] == read_binding(preview)["uid"]
    source.text = "30 ms"
    sync_replicas(prs)
    assert preview.text == off.text == "30 ms"
    assert not sync_replicas(prs)
    off.text = "Local correction"
    source.text = "40 ms"
    sync_replicas(prs)
    assert off.text == "Local correction"
    assert inspect_replicas(prs)["conflict_count"] >= 1
