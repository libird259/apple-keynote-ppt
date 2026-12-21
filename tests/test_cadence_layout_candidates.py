"""Tests for multi-candidate layout selection, native editable tables, pacing, and replica sync."""

from __future__ import annotations

from pptx import Presentation

from scripts import DeckBuilder, PresentationBrief, SlideInput
from scripts.audit_structure import audit_structure
from scripts.layout_candidates import distance_paced_duration_ms
from scripts.qa_runner import run_qa
from scripts.replica_sync import inspect_replicas, sync_replicas


def test_layout_candidates_deterministic_and_recorded(tmp_path):
    pages = [
        SlideInput("Thermal System Overview", summary="Compact summary of reactor control goals."),
        SlideInput("Throughput Metrics", metrics=["120 kW", "94%"], points=["Nominal load", "Measured efficiency"]),
        SlideInput("Reaction Stage", metrics=["120 kW"], points=["Maintains rated 120 kW envelope"]),
        SlideInput("Component Ledger", table=[["Part", "Qty", "Role"], ["Valve", "2", "Flow"], ["Sensor", "4", "Temp"]]),
        SlideInput("Closing Summary", summary="Verify calibration before next run."),
    ]
    brief = PresentationBrief(
        "Thermal system report",
        product_type="research",
        occasion="technical_talk",
        target_slides=5,
        slides_input=pages,
        duration_min=3,
        allow_bridge_slides=False,
    )
    d1 = DeckBuilder.from_brief(brief, cache_dir=tmp_path / "c1")
    d2 = DeckBuilder.from_brief(brief, cache_dir=tmp_path / "c2")
    assert d1.direction_plan.rendered_layouts == d2.direction_plan.rendered_layouts
    # Multi-candidate metadata populated without polluting canvas
    assert len(d1.direction_plan.slides[1].layout_candidates) >= 2
    assert any(c.get("selected") for c in d1.direction_plan.slides[1].layout_candidates)
    # Native editable table preserves every cell verbatim
    p1 = tmp_path / "det.pptx"
    d1.save(p1)
    prs = Presentation(str(p1))
    tables = [sh.table for sh in prs.slides[3].shapes if sh.has_table]
    assert len(tables) == 1
    rows = [[cell.text for cell in r.cells] for r in tables[0].rows]
    assert rows == [["Part", "Qty", "Role"], ["Valve", "2", "Flow"], ["Sensor", "4", "Temp"]]
    # Round-trip JSON metadata intact
    dumped = d1.direction_plan.to_dict()
    assert dumped["slides"][3]["rendered_layout"] in ("table_split", "table_focus")
    assert "semantic_link" in dumped["storyboard"][1]


def test_reduced_motion_static_and_explicit_kind_preserved(tmp_path):
    pages = [
        SlideInput("Cover", summary="Intro"),
        SlideInput("Static Table", table=[["A", "B"], ["1", "2"]], must_be_static=True),
        SlideInput("Metric Slide", metrics=["42 kW"], content_kind="metric"),
        SlideInput("End", summary="Done"),
    ]
    brief = PresentationBrief(
        "Safety deck",
        product_type="research",
        slides_input=pages,
        reduced_motion=True,
        allow_bridge_slides=False,
    )
    deck = DeckBuilder.from_brief(brief, cache_dir=tmp_path / "rm")
    out = tmp_path / "rm.pptx"
    deck.save(out)
    audit = audit_structure(out)
    assert audit["transition_mix"]["morph_count"] == 0
    assert deck.direction_plan.slides[2].layout == "giant_metric"


def test_distance_paced_duration_scales_with_travel_and_zoom():
    short_ms = distance_paced_duration_ms("local_metric_relay", (1.0, 2.0, 1.5, 0.8), (1.4, 2.1, 1.5, 0.8))
    long_ms = distance_paced_duration_ms("local_metric_relay", (0.8, 0.5, 1.5, 0.8), (10.5, 5.8, 3.0, 1.6))
    zoom_ms = distance_paced_duration_ms("crop_zoom", (1.0, 1.0, 3.0, 2.0), (0.0, 0.0, 12.0, 7.0))
    assert short_ms < long_ms < zoom_ms


def test_metric_relay_edit_once_sync_and_idempotence(tmp_path):
    pages = [
        SlideInput("Intro", points=["Window limit is 1.07 s under standard load."]),
        SlideInput("Timing Check", metrics=["1.07 s"], points=["Act within the cyan window."]),
        SlideInput("Closing", summary="Summary notes."),
    ]
    brief = PresentationBrief(
        "Sync test",
        product_type="research",
        occasion="technical_talk",
        slides_input=pages,
        allow_bridge_slides=False,
    )
    deck = DeckBuilder.from_brief(brief, cache_dir=tmp_path / "sync")
    orig = tmp_path / "orig.pptx"
    deck.save(orig)
    orig_bytes = orig.read_bytes()

    # Simulate user editing Slide 2 metric value & unit: 1.07 s -> 1.25 s
    edited = tmp_path / "edited.pptx"
    prs = Presentation(str(orig))
    changed = False
    for sh in prs.slides[1].shapes:
        if sh.has_text_frame and sh.text.strip() == "1.07 s":
            sh.text_frame.paragraphs[0].runs[0].text = "1.25 s"
            changed = True
            break
    assert changed
    prs.save(str(edited))

    qa1 = run_qa(edited, out_dir=tmp_path / "qa1", auto_fix=True)
    assert qa1["autofix_rounds"] == 1
    fixed = Presentation(qa1["audited_pptx"])
    # Preview chip on Slide 1 should now reflect "1.25 s"
    s1_texts = [sh.text.strip() for sh in fixed.slides[0].shapes if sh.has_text_frame]
    assert "1.25 s" in s1_texts

    # Second run must be strictly idempotent (0 changes)
    qa2 = run_qa(qa1["audited_pptx"], out_dir=tmp_path / "qa2", auto_fix=True)
    assert qa2["autofix_rounds"] == 0
    assert orig.read_bytes() == orig_bytes

    # Manual conflict on preview chip stops overwrite safely
    conflict = tmp_path / "conflict.pptx"
    p_c = Presentation(qa1["audited_pptx"])
    for sh in p_c.slides[0].shapes:
        if sh.has_text_frame and sh.text.strip() == "1.25 s":
            sh.text_frame.paragraphs[0].runs[0].text = "manual 9.99 s"
            break
    p_c.save(str(conflict))
    info = inspect_replicas(Presentation(str(conflict)))
    assert any(f["code"] == "REPLICA_MANUALLY_EDITED" for f in info["findings"])
    # sync_replicas refuses to clobber manual edit
    p_c2 = Presentation(str(conflict))
    sync_replicas(p_c2)
    assert any(sh.has_text_frame and sh.text.strip() == "manual 9.99 s" for sh in p_c2.slides[0].shapes)
