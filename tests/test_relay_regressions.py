"""Behavioural checks for the public relay APIs and generated files."""
from zipfile import ZipFile

import pytest
from lxml import etree
from pptx import Presentation

from scripts import DeckBuilder, audit_continuity, list_transitions
from scripts.audit_structure import flatten_slide_shapes
from scripts.continuity_engine import is_bridge_slide, save_live_copy
from scripts.morph_engine import inspect_transition
from scripts.qa_runner import run_qa


def test_sequence_dispatches_real_geometry_at_constant_duration(tmp_path):
    seen = {}
    for effect in list_transitions():
        d = DeckBuilder(cache_dir=tmp_path)
        d.sequence(scenes=[{"actor": "x"}, {"actor": "x", "effect": effect, "duration_ms": 920}])
        # Ignore titles, notes, names, timing and ZIP metadata entirely.
        fingerprint = tuple(tuple(sorted(
            (round(s.x, 2), round(s.y, 2), round(s.w, 2), round(s.h, 2))
            for s in flatten_slide_shapes(page) if s.name.startswith("!!")
        )) for page in d.prs.slides)
        assert fingerprint not in seen, (effect, seen.get(fingerprint))
        seen[fingerprint] = effect
        assert inspect_transition(d.prs.slides[-1]).duration_ms == 920
    assert len(seen) == 36


def test_prebuilt_target_order_and_live_copy(tmp_path):
    d = DeckBuilder()
    a, b, c = [d.new_slide(notes=n) for n in "ABC"]
    for s in (a, b, c):
        d.text(s, 1, 2, 5, 1, "Original copy", name="keep")
    d.transition(source=a, target=b, effect="foreground_wipe", actor="wipe")
    p = tmp_path / "ordered.pptx"
    d.save(p)
    loaded = DeckBuilder.from_existing(p)
    slides = list(loaded.prs.slides)
    assert [bool(is_bridge_slide(s)) for s in slides] == [False, True, False, False]
    assert loaded._slide_num(slides[2]) == 3
    for i, page in enumerate([slides[0], slides[2], slides[3]]):
        assert page.notes_slide.notes_text_frame.text == "ABC"[i]
        assert [s.text for s in page.shapes if s.has_text_frame and s.text] == ["Original copy"]
    live = save_live_copy(p, tmp_path / "live.pptx")
    assert [s.notes_slide.notes_text_frame.text for s in Presentation(live).slides] == list("ABC")
    assert len(Presentation(p).slides) == 4


@pytest.mark.parametrize("options", [{"strict_slide_count": True}, {"reduced_motion": True},
                                     {"motion_intensity": "minimal"}])
def test_no_hidden_bridge_in_restricted_modes(options):
    d = DeckBuilder(**options)
    d.sequence(scenes=[{}, {"effect": "hero_to_feature", "is_bridge": True},
                       {"effect": "foreground_wipe"}])
    assert len(d.prs.slides) == 2
    if "strict_slide_count" not in options:
        assert not inspect_transition(d.prs.slides[1]).is_morph


def test_reused_name_and_exit_are_not_a_chain(tmp_path):
    deck = DeckBuilder()
    for i, x in enumerate([1, 3, 16, 6, 7, 8]):
        s = deck.new_slide()
        deck.rect(s, x, 2, 1, 1, fill="2288FF", name="!!probe")
        if i:
            deck.add_morph(s)
    p = tmp_path / "runs.pptx"
    deck.save(p)
    rep = audit_continuity(p)
    assert [r["physical_slides"] for r in rep["runs"]] == [[1, 2], [4, 5, 6]]
    assert rep["metrics"]["3_max_continuity_chain_length"] == 3
    assert rep["metrics"]["visible_subject_matches"] == 3
    assert rep["metrics"]["2_meaningful_handoff_ratio"] == .6
    assert run_qa(p, continuity_profile="showcase")["status"] == "FAIL"


def test_one_bridge_one_logical_handoff(tmp_path):
    deck = DeckBuilder()
    for x in [1, 4, 8]:
        s = deck.add_bridge_slide(after_logical_slide=1) if x == 4 else deck.new_slide()
        deck.rect(s, x, 2, 2, 2, fill="2288FF", name="!!speaker")
        if x == 8:
            deck.add_morph(s)
    p = tmp_path / "bridge.pptx"
    deck.save(p)
    metrics = audit_continuity(p)["metrics"]
    assert metrics["logical_handoffs"] == metrics["logical_transitions"] == 1
    assert metrics["2_meaningful_handoff_ratio"] == 1


def test_native_model_poses_and_shared_payload(tmp_path):
    deck = DeckBuilder()
    deck.transition(effect="orbit_camera")
    p = tmp_path / "model.pptx"
    deck.save(p)
    with ZipFile(p) as z:
        models = [n for n in z.namelist() if n.endswith(".glb")]
        assert len(models) == 1 and z.read(models[0]).startswith(b"glTF")
        poses = []
        for i in [1, 2]:
            xml = etree.fromstring(z.read(f"ppt/slides/slide{i}.xml"))
            assert xml.find(".//{*}Fallback/{*}pic") is not None
            model = xml.find(".//{*}model3d")
            assert model is not None
            poses.append(etree.tostring(model.find(".//{*}rot")))
        assert poses[0] != poses[1]


def test_black_frame_detector_ignores_isolated_dark_frames():
    import numpy as np

    from scripts.audit_motion import _sustained_frames
    mask = np.array([True, True, False, True, False, True, True, True])
    assert _sustained_frames(mask, 3).tolist() == [5, 6, 7]


def test_extend_middle_of_deck_without_stealing_next_slide():
    d = DeckBuilder()
    first = d.new_slide()
    last = d.new_slide(notes="Unrelated")
    _, target, bridges = d.transition(source=first, effect="foreground_wipe")
    assert list(d.prs.slides) == [first, bridges[0], target, last]
    assert d._slide_num(last) == 4
    assert not inspect_transition(last).present


def test_two_transitions_do_not_share_the_same_bridge_frames():
    from types import SimpleNamespace

    from scripts.audit_motion import _split_bridge_windows
    mad = [5.] * 50
    mad[22] = 0.
    tr = SimpleNamespace(duration_ms=400)
    windows = _split_bridge_windows([(10, 35), (12, 44)], [False, True, False], [tr]*3, 30, mad)
    assert windows == [(10, 22), (23, 44)]
