"""Synthetic tests for edit-once cross-slide replica binding, conflict handling, and sync."""

from __future__ import annotations

import json
import shutil

from pptx import Presentation
from pptx.util import Emu, Inches, Pt

from scripts import DeckBuilder, PresentationBrief, SlideInput
from scripts.audit_structure import audit_structure
from scripts.continuity_engine import save_live_copy
from scripts.morph_engine import set_morph
from scripts.qa_runner import run_qa
from scripts.replica_sync import (
    _shape_content_hash,
    bind_chart_bar,
    bind_offstage_replica,
    bind_preview_replica,
    ensure_source_binding,
    inspect_replicas,
    read_binding,
    sync_replicas,
)


def _research_deck(tmp_path, items=None, name="report.pptx"):
    if items is None:
        items = [
            SlideInput("Overview", summary="Short introduction for the synthetic quarterly briefing."),
            SlideInput("Architecture", summary="Hardware and firmware summary.", specs=[("Button", "Short press starts"), ("Sensor", "Samples every 2s")]),
            SlideInput("Control", points=["Module A\u3000Handles requests.", "Module B\u3000Logs status."]),
            SlideInput("PWM Duty", series=[("Low", 20), ("Mid", 40), ("High", 80)], unit="%"),
            SlideInput("Closing", summary="Final wrap-up note."),
        ]
    deck = DeckBuilder.from_brief(
        PresentationBrief("Synthetic Report", product_type="research", allow_bridge_slides=False, slides_input=items),
        cache_dir=tmp_path,
    )
    out = tmp_path / name
    deck.save(out)
    return out, deck.direction_plan


def test_edit_once_propagates_offstage_preview_and_mixed_style(tmp_path):
    d = DeckBuilder(cache_dir=tmp_path)
    s1, s2, s3 = d.new_slide(), d.new_slide(), d.new_slide()
    set_morph(s2, 800)
    set_morph(s3, 800)

    src = d.text(s2, 1.0, 0.6, 8.0, 1.0, "Alpha", size=38, bold=True, color="112233", name="!!h_alpha")
    prv_arrow = d.text(s1, 9.2, 6.5, 0.45, 0.5, "→", size=20, color="0055AA", name="arw_1")
    prv = d.text(s1, 9.76, 6.5, 1.8, 0.5, "Alpha", size=20, color="0055AA", name="!!h_alpha")
    off = d.text(s3, 1.0, -6.9, 8.0, 1.0, "Alpha", size=38, bold=True, color="112233", name="!!h_alpha")
    off_dx, off_dy = int(off.left) - int(src.left), int(off.top) - int(src.top)

    ensure_source_binding(src)
    bind_preview_replica(src, prv, anchor_side="right", anchor_edge_emu=int(prv.left + prv.width), max_w_emu=int(Inches(6)), base_pt=20, arrow_shape=prv_arrow)
    bind_offstage_replica(src, off, dx_emu=off_dx, dy_emu=off_dy)

    path = tmp_path / "src.pptx"
    d.save(path)

    # Simulate user editing ONLY Slide 2 source with mixed-run formatting
    prs = Presentation(str(path))
    sh = next(s for s in prs.slides[1].shapes if s.name == "!!h_alpha")
    sh.text_frame.paragraphs[0].runs[0].text = "Beta "
    r2 = sh.text_frame.paragraphs[0].add_run()
    r2.text = "Module"
    r2.font.italic = True
    r2.font.size = Pt(38)
    edited = tmp_path / "edited.pptx"
    prs.save(str(edited))

    # Read-only audit detects drift without touching input
    orig_bytes = edited.read_bytes()
    rep_ro = audit_structure(edited)
    assert any(f["code"] == "STALE_REPLICA_DRIFT" for f in rep_ro["findings"])
    assert edited.read_bytes() == orig_bytes

    # qa_runner --auto-fix repairs a copy, writes manifest, rejects stale PNG/MP4
    out1 = tmp_path / "qa_r1"
    r1 = run_qa(edited, out_dir=out1, png_dir=tmp_path, mp4_path=tmp_path / "stale.mp4", auto_fix=True)
    assert edited.read_bytes() == orig_bytes
    assert r1["autofix_rounds"] == 1 and r1["autofixes_applied"]
    assert "repaired copy" in r1["tier2"]["reason"]
    manifest = json.loads((out1 / "replica_sync_changes.json").read_text("utf8"))
    assert manifest["changes_count"] >= 2

    fixed_path = r1["audited_pptx"]
    fps = Presentation(fixed_path)
    p1 = next(s for s in fps.slides[0].shapes if s.name == "!!h_alpha")
    p3 = next(s for s in fps.slides[2].shapes if s.name == "!!h_alpha")
    assert p1.text == "Beta Module"
    assert p3.text == "Beta Module"
    # Preview preserves its independent smaller size (20pt) & color, while inheriting italic contrast on run 2
    assert p1.text_frame.paragraphs[0].runs[0].font.size.pt == 20
    assert str(p1.text_frame.paragraphs[0].runs[0].font.color.rgb) == "0055AA"
    assert p1.text_frame.paragraphs[0].runs[1].font.italic is True
    # Offstage preserves relative offset & italic run
    assert p3.text_frame.paragraphs[0].runs[1].font.italic is True
    assert p3.top + p3.height <= 0

    # Second run is strictly idempotent (zero changes)
    r2_qa = run_qa(fixed_path, out_dir=tmp_path / "qa_r2", auto_fix=True)
    assert r2_qa["autofix_rounds"] == 0 and r2_qa["autofixes_applied"] == []


def test_long_cjk_title_reflow_and_overflow_conflict(tmp_path):
    d = DeckBuilder(cache_dir=tmp_path)
    s1, s2 = d.new_slide(), d.new_slide()
    set_morph(s2, 800)
    src = d.text(s2, 1.0, 0.5, 11.0, 1.0, "硬件", size=38, bold=True, name="!!long_t")
    arw = d.text(s1, 10.6, 6.5, 0.45, 0.5, "→", size=22, color="1144AA", name="arw")
    prv = d.text(s1, 11.16, 6.5, 1.2, 0.5, "硬件", size=22, color="1144AA", name="!!long_t")
    ensure_source_binding(src)
    bind_preview_replica(src, prv, anchor_side="right", anchor_edge_emu=int(prv.left + prv.width), max_w_emu=int(Inches(9)), base_pt=22, arrow_shape=arw)

    # First: moderate longer CJK title -> reflows cleanly and shifts arrow left
    src.text_frame.paragraphs[0].runs[0].text = "硬件平台与模块化驱动搭建说明"
    p_ok = tmp_path / "reflow_ok.pptx"
    d.save(p_ok)
    prs_ok = Presentation(str(p_ok))
    changes = sync_replicas(prs_ok)
    assert any(c["type"] == "sync_preview" for c in changes)
    p_sh = next(s for s in prs_ok.slides[0].shapes if s.name == "!!long_t")
    a_sh = next(s for s in prs_ok.slides[0].shapes if s.name == "arw")
    assert p_sh.text == "硬件平台与模块化驱动搭建说明"
    assert a_sh.left < p_sh.left

    # Second: add a blocking visible box so preview cannot fit without collision -> PREVIEW_OVERFLOW_CONFLICT
    d.rect(s1, 0.8, 6.0, 9.4, 1.0, fill="CCCCCC", name="blocker")
    src.text_frame.paragraphs[0].runs[0].text = "这是一段非常非常长而且不可能在窄小区域内不遮挡地放下的中文主标题文本内容" * 3
    p_bad = tmp_path / "reflow_bad.pptx"
    d.save(p_bad)
    prs_bad = Presentation(str(p_bad))
    info = inspect_replicas(prs_bad)
    assert any(f["code"] == "PREVIEW_OVERFLOW_CONFLICT" for f in info["findings"])
    # Sync must NOT corrupt or overwrite the preview
    assert sync_replicas(prs_bad) == []


def test_chart_value_sync_and_mismatch_guards(tmp_path):
    d = DeckBuilder(cache_dir=tmp_path)
    s1, s2 = d.new_slide(), d.new_slide()
    set_morph(s2, 800)
    v1 = d.text(s1, 10.0, 2.0, 2.0, 0.6, "20 %", size=24, name="!!v1")
    v2 = d.text(s1, 10.0, 3.5, 2.0, 0.6, "80 %", size=24, name="!!v2")
    b1 = d.rect(s1, 5.0, 2.1, 1.0, 0.2, fill="2255AA", name="!!b1")
    b2 = d.rect(s1, 5.0, 3.6, 4.0, 0.2, fill="2255AA", name="!!b2")
    b1_off = d.rect(s2, 5.0, -5.4, 1.0, 0.2, fill="2255AA", name="!!b1")
    bind_chart_bar(v1, b1, chart_group="cg1", bar_base_x_emu=int(Inches(5)), bar_max_w_emu=int(Inches(4)))
    bind_chart_bar(v2, b2, chart_group="cg1", bar_base_x_emu=int(Inches(5)), bar_max_w_emu=int(Inches(4)))
    bind_offstage_replica(b1, b1_off, dx_emu=0, dy_emu=int(b1_off.top - b1.top))

    # Edit value 20% -> 40% (should resize bar 1 from 1.0in -> 2.0in and propagate to offstage bar)
    v1.text_frame.paragraphs[0].runs[0].text = "40 %"
    p = tmp_path / "chart.pptx"
    d.save(p)
    prs = Presentation(str(p))
    changes = sync_replicas(prs)
    assert any(c["type"] == "sync_chart_bar" for c in changes)
    b1_new = next(s for s in prs.slides[0].shapes if s.name == "!!b1")
    b1_off_new = next(s for s in prs.slides[1].shapes if s.name == "!!b1")
    assert abs(b1_new.width.inches - 2.0) < 0.02
    assert abs(b1_off_new.width.inches - 2.0) < 0.02
    assert sync_replicas(prs) == []

    # Invalid non-numeric text -> CHART_DATA_GRAPHIC_MISMATCH, refuse to guess
    v1_bad = next(s for s in prs.slides[0].shapes if s.name == "!!v1")
    v1_bad.text_frame.paragraphs[0].runs[0].text = "TBD"
    info_bad = inspect_replicas(prs)
    assert any(f["code"] == "CHART_DATA_GRAPHIC_MISMATCH" for f in info_bad["findings"])
    assert sync_replicas(prs) == []

    # Manual bar edit -> CHART_DATA_GRAPHIC_MISMATCH, refuse to overwrite
    prs2 = Presentation(str(p))
    sync_replicas(prs2)
    b2_edit = next(s for s in prs2.slides[0].shapes if s.name == "!!b2")
    b2_edit.width = Emu(int(Inches(2.5)))
    info_man = inspect_replicas(prs2)
    assert any(f["code"] == "CHART_DATA_GRAPHIC_MISMATCH" for f in info_man["findings"])
    assert sync_replicas(prs2) == []


def test_chart_propagation_protects_manual_edits_and_restores_zero(tmp_path):
    d = DeckBuilder(cache_dir=tmp_path)
    s1, s2 = d.new_slide(), d.new_slide()
    set_morph(s2, 800)
    v = d.text(s1, 10, 2, 2, 0.6, "20 %", size=24, name="!!v1")
    bar = d.rect(s1, 5, 2.1, 1, 0.2, fill="2255AA", name="!!b1")
    off = d.rect(s2, 5, -5.4, 1, 0.2, fill="2255AA", name="!!b1")
    bind_chart_bar(v, bar, chart_group="cg", bar_base_x_emu=Inches(5), bar_max_w_emu=Inches(4))
    bind_offstage_replica(bar, off, dx_emu=0, dy_emu=off.top - bar.top)
    p = tmp_path / "source.pptx"
    d.save(p)
    prs = Presentation(p)
    v, bar = prs.slides[0].shapes
    off = prs.slides[1].shapes[0]
    for invalid in ("1,5 %", "8 kg", "1,20,0 %"):
        v.text = invalid
        assert inspect_replicas(prs)["conflict_count"]
        assert sync_replicas(prs) == []
        assert bar.width == off.width == Inches(1)
    for value, width in (("0 %", 1), ("60 %", Inches(4))):
        v.text = value
        assert sync_replicas(prs)
        assert bar.width == off.width == width
        assert str(bar.fill.fore_color.rgb) == str(off.fill.fore_color.rgb) == "2255AA"
        assert sync_replicas(prs) == []
    off.width = Inches(1.125)
    v.text = "0 %"
    sync_replicas(prs)
    assert inspect_replicas(prs)["conflict_count"]
    assert off.width == Inches(1.125)


def test_position_only_edit_follows_source_and_protects_replica(tmp_path):
    d = DeckBuilder(cache_dir=tmp_path)
    s1, s2 = d.new_slide(), d.new_slide()
    set_morph(s2, 800)
    src = d.text(s1, 2, 2, 2, 0.6, "Move", size=24, name="!!title")
    off = d.text(s2, 2, -5, 2, 0.6, "Move", size=24, name="!!title")
    bind_offstage_replica(src, off, dx_emu=0, dy_emu=off.top - src.top)
    p = tmp_path / "position.pptx"
    d.save(p)
    prs = Presentation(p)
    src, off = [slide.shapes[0] for slide in prs.slides]
    src.left += Inches(1)
    assert sync_replicas(prs) and off.left == src.left
    assert sync_replicas(prs) == []
    off.left += Inches(1)
    src.text = "Changed"
    assert inspect_replicas(prs)["conflict_count"]
    assert sync_replicas(prs) == [] and off.text == "Move"


def test_conflicts_deleted_manual_bidirectional_insert_duplicate(tmp_path):
    def base_pair():
        d = DeckBuilder(cache_dir=tmp_path)
        s1, s2 = d.new_slide(), d.new_slide()
        set_morph(s2, 800)
        src = d.text(s1, 1.0, 1.0, 4.0, 1.0, "Hello", name="!!x")
        off = d.text(s2, 1.0, -6.5, 4.0, 1.0, "Hello", name="!!x")
        bind_offstage_replica(src, off, dx_emu=0, dy_emu=int(off.top - src.top))
        p = tmp_path / "pair.pptx"
        d.save(p)
        return Presentation(str(p))

    # 1. Source deleted -> REPLICA_ORPHAN_SOURCE_DELETED
    prs = base_pair()
    src = next(s for s in prs.slides[0].shapes if s.name == "!!x")
    src._element.getparent().remove(src._element)
    assert any(f["code"] == "REPLICA_ORPHAN_SOURCE_DELETED" for f in inspect_replicas(prs)["findings"])
    assert sync_replicas(prs) == []

    # 2. Manual replica edit -> REPLICA_MANUALLY_EDITED, never overwrite
    prs = base_pair()
    off = next(s for s in prs.slides[1].shapes if s.name == "!!x")
    off.text_frame.paragraphs[0].runs[0].text = "User Custom"
    assert any(f["code"] == "REPLICA_MANUALLY_EDITED" for f in inspect_replicas(prs)["findings"])
    assert sync_replicas(prs) == []
    assert next(s for s in prs.slides[1].shapes if s.name == "!!x").text == "User Custom"

    # 3. Bidirectional conflict -> REPLICA_BIDIRECTIONAL_CONFLICT, never overwrite
    prs = base_pair()
    next(s for s in prs.slides[0].shapes if s.name == "!!x").text_frame.paragraphs[0].runs[0].text = "Src Edit"
    next(s for s in prs.slides[1].shapes if s.name == "!!x").text_frame.paragraphs[0].runs[0].text = "Rep Edit"
    assert any(f["code"] == "REPLICA_BIDIRECTIONAL_CONFLICT" for f in inspect_replicas(prs)["findings"])
    assert sync_replicas(prs) == []

    # 4. Slide inserted between source and replica -> REPLICA_ADJACENCY_BROKEN
    prs = base_pair()
    prs.slides.add_slide(prs.slide_layouts[6])
    sld_ids = prs.slides._sldIdLst
    sld_ids.insert(1, sld_ids[-1])
    assert any(f["code"] == "REPLICA_ADJACENCY_BROKEN" for f in inspect_replicas(prs)["findings"])
    assert sync_replicas(prs) == []

    # 5. Source duplicated -> REPLICA_DUPLICATE_SOURCE
    prs = base_pair()
    from copy import deepcopy

    src_el = next(s for s in prs.slides[0].shapes if s.name == "!!x")._element
    dup_el = deepcopy(src_el)
    dup_el.xpath("./p:nvSpPr/p:cNvPr")[0].set("id", str(prs.slides[0].shapes._next_shape_id))
    prs.slides[0].shapes._spTree.insert_element_before(dup_el, "p:extLst")
    assert any(f["code"] == "REPLICA_DUPLICATE_SOURCE" for f in inspect_replicas(prs)["findings"])
    assert sync_replicas(prs) == []


def test_unrelated_deck_and_same_named_shapes_untouched(tmp_path):
    d = DeckBuilder(cache_dir=tmp_path)
    s1, s2 = d.new_slide(), d.new_slide()
    d.text(s1, 1.0, 1.0, 4.0, 1.0, "One", name="!!custom_box")
    d.text(s2, 1.0, 2.0, 4.0, 1.0, "Two", name="!!custom_box")
    p = tmp_path / "unrelated.pptx"
    d.save(p)
    prs = Presentation(str(p))
    info = inspect_replicas(prs)
    assert info["mode"] == "none" and info["findings"] == []
    assert sync_replicas(prs) == []
    assert read_binding(prs.slides[0].shapes[0]) is None


def test_legacy_migration_and_save_live_copy_autosync(tmp_path):
    # Create an un-annotated legacy report deck without replica bindings
    d = DeckBuilder(cache_dir=tmp_path)
    s1, s2, s3 = d.new_slide(), d.new_slide(), d.new_slide()
    set_morph(s2, 900)
    set_morph(s3, 900)
    d.text(s1, 10.1, 6.6, 0.45, 0.5, "→", size=22, color="1B4D89")
    d.text(s1, 10.66, 6.6, 1.8, 0.5, "OldTitle", size=22, color="1B4D89", name="!!report_2_2")
    d.text(s2, 0.97, 0.51, 11.39, 1.06, "NewTitle", size=39, bold=True, name="!!report_2_2")
    d.text(s3, 0.97, -6.99, 11.39, 1.06, "OldTitle", size=39, bold=True, name="!!report_2_2")
    # Also verify hash helper ignores non-text shape difference issues
    assert _shape_content_hash(s2.shapes[0])
    legacy = tmp_path / "legacy.pptx"
    d.save(legacy)
    orig = legacy.read_bytes()

    # save_live_copy auto-syncs unambiguously
    live = tmp_path / "legacy_live.pptx"
    save_live_copy(legacy, live)
    assert legacy.read_bytes() == orig
    lprs = Presentation(str(live))
    assert next(s for s in lprs.slides[0].shapes if s.name == "!!report_2_2").text == "NewTitle"
    assert next(s for s in lprs.slides[2].shapes if s.name == "!!report_2_2").text == "NewTitle"
    # Second run is zero changes
    assert sync_replicas(lprs) == []

    # DeckBuilder.from_existing -> save() also auto-syncs
    legacy2 = tmp_path / "legacy2.pptx"
    shutil.copy2(legacy, legacy2)
    out2 = tmp_path / "legacy2_out.pptx"
    DeckBuilder.from_existing(legacy2, cache_dir=tmp_path).save(out2)
    p2 = Presentation(str(out2))
    assert next(s for s in p2.slides[0].shapes if s.name == "!!report_2_2").text == "NewTitle"
    assert next(s for s in p2.slides[2].shapes if s.name == "!!report_2_2").text == "NewTitle"


def test_legacy_height_drift_and_report_chart_mismatch(tmp_path):
    # PowerPoint recalculates textbox height on edit while keeping width and anchor stable
    d = DeckBuilder(cache_dir=tmp_path)
    s1, s2, s3 = d.new_slide(), d.new_slide(), d.new_slide()
    set_morph(s2, 900)
    set_morph(s3, 900)
    d.text(s1, 10.1, 6.6, 0.45, 0.5, "→", size=22, color="1B4D89")
    d.text(s1, 10.66, 6.6, 1.8, 0.5, "OldTitle", size=22, color="1B4D89", name="!!report_2_2")
    d.text(s2, 0.97, 0.72, 11.39, 0.65, "Expanded Heading", size=39, bold=True, name="!!report_2_2")
    d.text(s3, 0.97, -6.99, 11.39, 1.06, "OldTitle", size=39, bold=True, name="!!report_2_2")
    p = tmp_path / "legacy_h.pptx"
    d.save(p)
    rep = run_qa(p, out_dir=tmp_path / "qa_h", auto_fix=True)
    assert rep["autofix_rounds"] == 1
    fixed = Presentation(rep["audited_pptx"])
    assert next(s for s in fixed.slides[0].shapes if s.name == "!!report_2_2").text == "Expanded Heading"
    assert next(s for s in fixed.slides[2].shapes if s.name == "!!report_2_2").text == "Expanded Heading"
    assert run_qa(rep["audited_pptx"], out_dir=tmp_path / "qa_h2", auto_fix=True)["autofix_rounds"] == 0

    # Legacy !!report_* chart bars mismatched with edited values -> CHART_DATA_GRAPHIC_MISMATCH
    d2 = DeckBuilder(cache_dir=tmp_path)
    sc = d2.new_slide()
    d2.text(sc, 10.4, 2.0, 2.0, 0.6, "65 %", size=24, name="!!value_a_1")
    d2.text(sc, 10.4, 3.5, 2.0, 0.6, "80 %", size=24, name="!!value_b_1")
    d2.rect(sc, 5.9, 2.2, 2.15, 0.15, fill="1B4D89", name="!!report_1_5")
    d2.rect(sc, 5.9, 3.7, 4.29, 0.15, fill="1B4D89", name="!!report_1_8")
    pc = tmp_path / "legacy_chart_bad.pptx"
    d2.save(pc)
    info = inspect_replicas(Presentation(str(pc)))
    assert any(f["code"] == "CHART_DATA_GRAPHIC_MISMATCH" for f in info["findings"])


def test_legacy_chart_with_offstage_bars_migrates_without_orphans(tmp_path):
    d = DeckBuilder(cache_dir=tmp_path)
    s1, s2, s3 = d.new_slide(), d.new_slide(), d.new_slide()
    set_morph(s2, 900)
    set_morph(s3, 900)
    # Slide 2: chart values + bars
    d.text(s2, 10.4, 2.0, 2.0, 0.6, "40 %", size=24, name="!!value_a_1")
    d.text(s2, 10.4, 3.5, 2.0, 0.6, "80 %", size=24, name="!!value_b_1")
    d.rect(s2, 5.9, 2.2, 2.15, 0.15, fill="1B4D89", name="!!report_2_5")
    d.rect(s2, 5.9, 3.7, 4.30, 0.15, fill="1B4D89", name="!!report_2_8")
    # Slide 1 and 3: offstage copies of the bars
    d.rect(s1, 5.9, 9.7, 2.15, 0.15, fill="1B4D89", name="!!report_2_5")
    d.rect(s1, 5.9, 11.2, 4.30, 0.15, fill="1B4D89", name="!!report_2_8")
    d.rect(s3, 5.9, -5.3, 2.15, 0.15, fill="1B4D89", name="!!report_2_5")
    d.rect(s3, 5.9, -3.8, 4.30, 0.15, fill="1B4D89", name="!!report_2_8")
    p = tmp_path / "legacy_chart_offstage.pptx"
    d.save(p)

    # First migration + check: zero orphan errors
    prs = Presentation(str(p))
    sync_replicas(prs)
    p_mig = tmp_path / "legacy_chart_offstage_mig.pptx"
    prs.save(str(p_mig))
    info = inspect_replicas(Presentation(str(p_mig)))
    assert not any(f["code"] == "REPLICA_ORPHAN_SOURCE_DELETED" for f in info["findings"])

    # Edit value 40 % -> 60 %; sync updates bar and both offstage copies to 0.75 ratio
    prs2 = Presentation(str(p_mig))
    next(s for s in prs2.slides[1].shapes if s.name == "!!value_a_1").text_frame.paragraphs[0].runs[0].text = "60 %"
    sync_replicas(prs2)
    b1 = next(s for s in prs2.slides[1].shapes if s.name == "!!report_2_5")
    b2 = next(s for s in prs2.slides[1].shapes if s.name == "!!report_2_8")
    b1_s1 = next(s for s in prs2.slides[0].shapes if s.name == "!!report_2_5")
    b1_s3 = next(s for s in prs2.slides[2].shapes if s.name == "!!report_2_5")
    assert abs((b1.width / b2.width) - 0.75) < 0.01
    assert abs(b1_s1.width - b1.width) <= 100
    assert abs(b1_s3.width - b1.width) <= 100


def test_legacy_chart_mismatch_persists_after_other_group_migration(tmp_path):
    d = DeckBuilder(cache_dir=tmp_path)
    s1, s2 = d.new_slide(), d.new_slide()
    set_morph(s2, 900)
    # Normal migratable text group so deck becomes "bound" after sync_replicas
    d.text(s1, 0.9, 1.0, 6.0, 0.8, "Intro", size=32, name="!!report_1_1")
    d.text(s2, 0.9, -6.5, 6.0, 0.8, "Intro", size=32, name="!!report_1_1")
    # Unbound mismatched legacy chart on slide 2 (65 % vs 80 % but bar is still 0.50 ratio)
    d.text(s2, 10.4, 2.0, 2.0, 0.6, "65 %", size=24, name="!!value_a_1")
    d.text(s2, 10.4, 3.5, 2.0, 0.6, "80 %", size=24, name="!!value_b_1")
    b1 = d.rect(s2, 5.9, 2.2, 2.15, 0.15, fill="1B4D89", name="!!report_2_5")
    orig_w = int(b1.width)
    d.rect(s2, 5.9, 3.7, 4.30, 0.15, fill="1B4D89", name="!!report_2_8")
    p = tmp_path / "legacy_mixed_bad_chart.pptx"
    d.save(p)

    # Before sync
    info_before = inspect_replicas(Presentation(str(p)))
    assert any(f["code"] == "CHART_DATA_GRAPHIC_MISMATCH" for f in info_before["findings"])

    # After sync (text group migrated, deck is now bound, mismatch MUST persist and bar untouched)
    prs = Presentation(str(p))
    sync_replicas(prs)
    info_after = inspect_replicas(prs)
    assert info_after["mode"] == "bound"
    assert any(f["code"] == "CHART_DATA_GRAPHIC_MISMATCH" for f in info_after["findings"])
    assert int(next(s for s in prs.slides[1].shapes if s.name == "!!report_2_5").width) == orig_w

