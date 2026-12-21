"""Regression probes for evidence surviving save, review flags and unrelated renders."""
from copy import deepcopy

import numpy as np
import pytest
from PIL import Image
from pptx import Presentation

from scripts import DeckBuilder, PresentationBrief, SlideInput
from scripts.audit_structure import audit_structure
from scripts.blender_renderer import render_studio_shot
from scripts.continuity_engine import save_live_copy
from scripts.exceptions import InvalidParameterError
from scripts.morph_engine import AKP_DECK_NS, read_deck_meta, write_deck_meta
from scripts.qa_runner import run_qa
from scripts.studio_dolly import travel


def _build(folder):
    items = [SlideInput("Speed", points=["One", "Two"], content_kind="mechanism"),
             SlideInput("Result", content_kind="summary", points=["Third", "Fourth"])]
    deck = DeckBuilder.from_brief(PresentationBrief("Probe", duration_min=4/60, slides_input=items),
                                  cache_dir=folder, auto_advance=True)
    path = folder / "probe.pptx"
    deck.save(path)
    return path, deck.direction_plan


@pytest.mark.parametrize("sync", [False, True])
def test_layout_evidence_survives_live_copy_but_detects_edits(tmp_path, sync):
    timed, plan = _build(tmp_path)
    live = tmp_path / "live.pptx"
    save_live_copy(timed, live)
    for path in (live, timed):
        data = audit_structure(path)
        assert data["layout_evidence"]["rendered_layouts"] == plan.rendered_layouts
        assert data["layout_evidence"]["rendered_layout_diversity_score"] == plan.rendered_layout_diversity_score
    reopened = DeckBuilder.from_existing(live)
    reopened.prs.slides[0].shapes[0].text = "Edited by hand"
    reopened.new_slide()
    # The default save also updates slide 2's offstage replica of the edited title.
    reopened.save(tmp_path / "edited.pptx", **({} if sync else {"sync_replicas": False}))
    qa = run_qa(tmp_path / "edited.pptx", out_dir=tmp_path / "qa")
    assert qa["qa_coverage"]["composition_mode"] == "from_brief"
    evidence = qa["qa_coverage"]["layout_evidence"]
    assert evidence["changed_slides"] == ([1, 2] if sync else [1])
    assert evidence["missing_slides"] == [3]
    assert evidence["rendered_layout_diversity_score"] is None
    assert evidence["rendered_layouts"] == [None, None if sync else "summary_grid", None]


def test_ambiguous_or_unrecognized_source_is_not_automatic(tmp_path):
    path, _ = _build(tmp_path)
    prs = Presentation(path)
    write_deck_meta(prs, reduced_motion=True)
    assert read_deck_meta(prs)["composition_mode"] == "from_brief"
    tag = prs._element.find(f".//{{{AKP_DECK_NS}}}deckMeta")
    tag.set("compositionMode", "forged")
    assert read_deck_meta(prs)["composition_mode"] == "unknown"
    tag.set("compositionMode", "from_brief")
    ext = tag.getparent()
    ext.getparent().append(deepcopy(ext))
    assert read_deck_meta(prs)["composition_mode"] == "unknown"
    with pytest.raises(InvalidParameterError):
        write_deck_meta(prs, composition_mode="bogus")


@pytest.mark.parametrize("case", ["matched", "reversed", "short", "corrupt"])
def test_qa_checks_timing_and_actual_holds(tmp_path, monkeypatch, case):
    path, _ = _build(tmp_path)
    mp4 = tmp_path / "clip.mp4"
    mp4.write_bytes(b"stub")
    pngs = tmp_path / "pngs"
    pngs.mkdir()
    poses = []
    for i in (0, 1):
        rgb = np.full((90, 160, 3), 20, dtype=np.uint8)
        rgb[10:60, 20 + 75*i:60 + 75*i] = 180
        Image.fromarray(rgb).save(pngs / f"s{i+1}.png")
        poses.append(rgb)
    if case == "reversed":
        poses.reverse()

    def sample(path, width, wanted=None):
        if case == "corrupt":
            raise ValueError("Unreadable container")
        n = 6 if case == "short" else 80
        for i in range(n):
            if wanted is None or i in wanted:
                yield i, i/20, poses[int(i >= n/2)]

    monkeypatch.setattr("scripts.audit_motion.iter_frames", sample)
    monkeypatch.setattr("scripts.frame_scan.iter_frames", sample)
    report = run_qa(path, out_dir=tmp_path / "qa", png_dir=pngs, mp4_path=mp4, visual_reviewed=True)
    assert report["full_verification_passed"] == (case == "matched")
    if case == "corrupt":
        assert report["status"] == "FAIL" and not report["qa_coverage"]["rendered_mp4_video"]
    elif case == "reversed":
        assert report["qa_coverage"]["video_alignment"]["unmatched"] == [1, 2]
    elif case == "short":
        assert report["qa_coverage"]["duration_consistent"] is False
    else:
        assert report["qa_coverage"]["video_alignment"]["matched"] == [1, 2]


def test_camera_runs_at_even_speed_without_an_endpoint_jump():
    poses = np.array([travel(i / 240) for i in range(241)])
    velocity = np.diff(poses)
    assert poses[0] == 0 and poses[-1] == 1 and (velocity > 0).all()
    assert velocity.max() < 1.33 * velocity.mean()
    assert velocity[0] < .001 * velocity.mean()
    assert np.ptp(velocity[60:180]) < 1e-12
    assert np.allclose(velocity, velocity[::-1])


@pytest.mark.parametrize("args", [{"fps": 0}, {"turntable_frames": True}, {"turntable_frames": 2}, {"width": 333}])
def test_turntable_rejects_invalid_cadence(tmp_path, args):
    path = tmp_path / "product.glb"
    path.touch()
    with pytest.raises(InvalidParameterError):
        render_studio_shot(path, tmp_path, mode="turntable", **args)
