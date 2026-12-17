"""Direct cut intent, frame evidence and negative controls for P0-1."""

import json

import numpy as np
import pytest
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

from scripts import DeckBuilder, audit_continuity, inspect_transition, mark_cut_intent
from scripts.audit_structure import audit_structure
from scripts.morph_engine import set_slide_dwell, set_transition
from scripts.qa_runner import apply_deterministic_autofixes, run_qa


@pytest.mark.parametrize("reason", ["static", "user"])
def test_intended_entry_survives_manual_and_timed_slides(tmp_path, reason):
    deck = DeckBuilder(cache_dir=tmp_path)
    for x in (2, 4, 7):
        page = deck.new_slide()
        deck.rect(page, x, 2, 1, 1, fill="FF803B", name="!!dial")
        if x != 2:
            mark_cut_intent(page)
            mark_cut_intent(page, reason)
        if x == 7:
            set_slide_dwell(page, 2200)
    path = tmp_path / "intent.pptx"
    deck.save(path)
    assert not apply_deterministic_autofixes(path, tmp_path / "copy.pptx")
    assert not any(f["code"] == "MISSING_MORPH_TRANSITION" for f in audit_structure(path)["findings"])
    rep = audit_continuity(path)
    assert rep["metrics"]["direct_cut_count"] == 2
    assert rep["metrics"]["11_unexpected_hard_cut_count"] == 0
    assert [row["entry_reason"] for row in rep["transitions"]] == [reason, reason]
    assert [row["advance_ms"] for row in rep["transitions"]] == [None, 2200]
    mark_cut_intent(page, None)
    assert inspect_transition(page).cut_intent is None


def test_sound_and_extensions_do_not_mask_cuts(tmp_path):
    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[6])
    for effect in ("sndAc", "extLst", "cut", "fade_black"):
        page = prs.slides.add_slide(prs.slide_layouts[6])
        if effect == "fade_black":
            set_transition(page, effect)
            continue
        set_slide_dwell(page, 1750)
        el = etree.SubElement(page._element.find(qn("p:transition")), qn("p:" + effect))
        if effect == "cut":
            el.set("thruBlk", "true")
        elif effect == "sndAc":
            etree.SubElement(el, qn("p:endSnd"))
    path = tmp_path / "entries.pptx"
    prs.save(path)
    r = run_qa(path, out_dir=tmp_path, continuity_profile="standard")
    a = r["continuity"]
    assert a["metrics"]["review_cut_targets"] == [2, 3]
    assert a["needs_visual_review"]
    assert [e["entry_reason"] for e in a["transitions"]][-2:] == ["through_black"] * 2
    assert "1 → 2 · unplanned" in (tmp_path / "qa_report.md").read_text(encoding="utf8")
    assert json.loads((tmp_path / "continuity_audit.json").read_text(encoding="utf8")) == a


def _write_movie(av, path, frames):
    with av.open(str(path), "w") as output:
        stream = output.add_stream("mpeg4", rate=30)
        stream.width, stream.height, stream.pix_fmt = 160, 90, "yuv420p"
        for rgb in frames:
            output.mux(stream.encode(av.VideoFrame.from_ndarray(rgb, format="rgb24")))
        output.mux(stream.encode())


@pytest.fixture(scope="module")
def render(tmp_path_factory):
    av = pytest.importorskip("av")
    folder = tmp_path_factory.mktemp("cuts")
    clip, mp4, deck = (folder / name for name in ("embedded.mp4", "render.mp4", "handoff.pptx"))
    old = np.full((90, 160, 3), 30, dtype=np.uint8)
    old[12:32, 10:60] = 190
    tail = old.copy()
    tail[40:80, 80:120] = 195
    changed = tail.copy()
    changed[46:51, 90:95] = 24  # tiny local change, low global mean
    _write_movie(av, clip, [old, old, tail])
    _write_movie(av, mp4, [old, old, tail, tail, changed])
    prs = Presentation()
    movie = prs.slides.add_slide(prs.slide_layouts[6])
    movie.shapes.add_movie(str(clip), 0, 0, prs.slide_width, prs.slide_height, mime_type="video/mp4")
    set_slide_dwell(prs.slides.add_slide(prs.slide_layouts[6]), 1000)
    prs.save(deck)
    return deck, mp4


@pytest.mark.parametrize("frame,status", [(1, "unverified"), (3, "matched"), (4, "mismatch"), (10, "unverified")])
def test_check_real_decoded_frames(render, frame, status):
    deck, mp4 = render
    result = audit_continuity(deck, mp4_path=mp4, movie_boundaries={2: frame})
    edge = result["transitions"][0]
    assert edge["movie_evidence"]["status"] == status
    assert edge["cut_needs_review"] == (status != "matched")
    assert result["metrics"]["direct_cut_count"] == 1
    assert result["metrics"]["11_unexpected_hard_cut_count"] == int(status != "matched")
    if frame == 4:
        assert edge["movie_evidence"]["adjacent_frames"]["mean_rgb_delta"] < 2


def test_movie_alone_is_not_evidence(render):
    deck, mp4 = render
    for options in ({}, {"mp4_path": mp4}, {"movie_boundaries": {2: 3}}):
        report = audit_continuity(deck, **options)
        assert report["metrics"]["unverified_movie_targets"] == [2]
        assert report["metrics"]["review_cut_targets"] == [2]
    for boundaries in ({2: 0}, {1: 3}, {3: 1}, {2: True}):
        with pytest.raises(ValueError):
            audit_continuity(deck, movie_boundaries=boundaries, mp4_path=mp4)


def test_default_qa_requires_review_until_movie_is_matched(render, tmp_path, monkeypatch):
    deck, mp4 = render
    # Isolate the QA decision from unrelated static checks and duration estimates on this 5-frame clip.
    passed = dict(passed=True, skipped=False, errors=0, warnings=0, findings=[])
    monkeypatch.setattr("scripts.qa_runner.audit_visual", lambda *a, **kw: dict(passed, png_count=2, verification_level="rendered_png_frames"))
    monkeypatch.setattr("scripts.qa_runner.audit_motion", lambda *a, **kw: dict(passed, frames=5, verification_level="rendered_mp4_video"))
    for index, status in [(None, "NEEDS_VISUAL_REVIEW"), (3, "PASS"), (4, "NEEDS_VISUAL_REVIEW")]:
        options = {} if index is None else {"movie_boundaries": {2: index}}
        rep = run_qa(deck, mp4_path=mp4, out_dir=tmp_path, **options)
        assert rep["status"] == status
        assert rep["tier1"]["direct_entries"] == [{"to": 2, "intent": None, "after_video": True}]
        reviewed = run_qa(deck, mp4_path=mp4, out_dir=tmp_path, visual_reviewed=True, **options)
        assert reviewed["status"] == status
