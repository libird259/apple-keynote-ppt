"""Verify the asset contract, playback modes and user-supplied pictures."""
from zipfile import ZipFile

import pytest
from pptx import Presentation
from pptx.oxml.ns import qn

from examples.motion_showcase.build_graphite import build
from scripts import DeckBuilder, audit_continuity
from scripts.audit_motion import _estimate_slide_durations_sec
from scripts.audit_structure import audit_structure
from scripts.exceptions import InvalidParameterError
from scripts.morph_engine import inspect_transition
from scripts.picture_moves import PICTURE_MOVES
from scripts.product_stage import GRAPHITE, insert_studio_clip, product_pose


@pytest.mark.parametrize("effect", sorted(PICTURE_MOVES))
def test_photo_moves_use_only_supplied_media(tmp_path, effect):
    # A 4:3 image in a 16:9 deck exposes stretching and incorrect strip crops.
    src = GRAPHITE / "plate_copper.png"
    deck = DeckBuilder(cache_dir=tmp_path)
    a, b, bridges = deck.transition(effect=effect, actor="demo", artwork=src)
    assert not bridges
    for page in (a, b):
        names = [sh.name for sh in page.shapes]
        assert len(names) == len(set(names)) and names
        for shape in page.shapes:
            assert shape.name.startswith("!!demo")
            width, height = shape.image.size
            dx = 1-shape.crop_left-shape.crop_right
            dy = 1-shape.crop_top-shape.crop_bottom
            assert shape.width/shape.height == pytest.approx(width*dx/(height*dy), rel=.001)
    path = tmp_path/"out.pptx"
    deck.save(path)
    with ZipFile(path) as z:
        media = [z.read(name) for name in z.namelist() if name.startswith("ppt/media/")]
    assert media == [src.read_bytes()]
    report = audit_continuity(path)
    if effect == "split_gate":
        # Both shutters exit. A concealed photo becoming visible in place
        # does not qualify as a continuously visible moving subject.
        assert report["metrics"]["logical_handoffs"] == 0
        assert set(report["transitions"][0]["entries_or_exits"]) == {"!!demo::gate0", "!!demo::gate1"}
        assert a.shapes[0].crop_top > b.shapes[0].crop_top
    else:
        assert report["metrics"]["logical_handoffs"] == 1


def test_sequence_reuses_selected_photo_without_demo_art(tmp_path):
    path = GRAPHITE/"plate_board.png"
    d = DeckBuilder(cache_dir=tmp_path)
    states = d.sequence(scenes=[{"artwork": path}, {"effect":"infinite_push_in"}, {"effect":"infinite_pull_out"}])
    assert all(len(s.shapes) == 1 for s in states)
    assert states[-1].shapes[0].image.blob == path.read_bytes()
    assert states[1].shapes[0].crop_top > states[0].shapes[0].crop_top


def test_reject_bad_photo_before_changing_deck(tmp_path):
    d = DeckBuilder(cache_dir=tmp_path)
    with pytest.raises(InvalidParameterError):
        d.transition(effect="orbit_camera", artwork=GRAPHITE/"lead.png")
    with pytest.raises(FileNotFoundError):
        d.sequence(scenes=[{}, {"effect":"portal_zoom","artwork":tmp_path/"no.png"}])
    with pytest.raises(FileNotFoundError):
        insert_studio_clip(d, tmp_path/"no.mp4", GRAPHITE/"lead.png", milliseconds=1000)
    assert not len(d.prs.slides)
    slide = d.new_slide()
    with pytest.raises(ValueError):
        product_pose(d, slide, "invalid")
    assert not len(slide.shapes)


@pytest.mark.parametrize("movie,reduced,count", [(True,False,7), (False,False,6), (True,True,6)])
def test_product_modes_are_portable(tmp_path, movie, reduced, count):
    path = build(tmp_path/"motion.pptx", movie=movie, reduced=reduced)
    assert audit_structure(path)["passed"]
    d = Presentation(path)
    assert len(d.slides) == count
    for i, slide in enumerate(d.slides):
        if i < 5:
            assert len([s for s in slide.shapes if s.name.startswith("!!product::")]) == 6
        if reduced:
            assert not inspect_transition(slide).is_morph
            assert slide._element.find(qn("p:timing")) is None
    with ZipFile(path) as z:
        clips = [n for n in z.namelist() if n.endswith(".mp4")]
        if count == 7:
            assert len(clips) == 1 and z.read(clips[0]) == (GRAPHITE/"arc.mp4").read_bytes()
            xml = d.slides[5]._element
            assert xml.find(qn("p:transition")).get("advTm") == "4000"
            assert xml.find(".//"+qn("p:cMediaNode")+"/.//"+qn("p:cond")).get("delay") == "0"
            estimate = _estimate_slide_durations_sec(d, 18.633)
            assert estimate[5] == 4
            assert sum(estimate) == pytest.approx(18.633)
        else:
            assert not clips
