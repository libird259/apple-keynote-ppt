"""Tests for ActorRegistry, MotionTimeline, BridgeSlideManager, sequence/handoff API, and anti-gaming ContinuityAudit."""
from __future__ import annotations

from pathlib import Path

import pytest

from scripts import (
    ActorRecord,
    ActorRegistry,
    DeckBuilder,
    EasingCurve,
    MotionIntensity,
    MotionTimeline,
    TimelineAction,
    TimelineStage,
    TimingRelation,
    audit_continuity,
)
from scripts.animation_engine import P_NS
from scripts.continuity_engine import is_bridge_slide
from scripts.exceptions import InvalidParameterError


def test_actor_registry_occluded_split_and_chains():
    reg = ActorRegistry()
    reg.register_actor(ActorRecord(actor_id="hub", source_slide=1, position=(4.0, 2.5), size=(4.0, 3.0), transition_role="occluder"))
    seeds = ActorRegistry.build_occluded_split_seeds((4.0, 2.5, 4.0, 3.0), ["c1", "c2", "c3", "c4"])
    assert len(seeds) == 4
    dests = [(1.0, 1.5, 2.5, 1.2), (9.5, 1.5, 2.5, 1.2), (1.0, 4.8, 2.5, 1.2), (9.5, 4.8, 2.5, 1.2)]
    for (cid, (sx, sy, sw, sh)), (dx, dy, dw, dh) in zip(seeds, dests):
        reg.register_actor(ActorRecord(actor_id=cid, source_slide=1, position=(sx, sy), size=(sw, sh), parent_actor="hub", transition_role="split_child"))
        reg.register_actor(ActorRecord(actor_id=cid, source_slide=2, position=(dx, dy), size=(dw, dh), parent_actor="hub", transition_role="persist"))
    chains = reg.compute_chains()
    assert len(chains) >= 4
    assert chains[0].length >= 2


def test_motion_timeline_writes_real_ooxml_timing_and_overshoot(tmp_path: Path):
    deck = DeckBuilder("Timeline Test", theme="keynote_dark")
    s1 = deck.new_slide()
    r1 = deck.rect(s1, 1.0, 2.0, 3.0, 1.5, fill="2997FF", name="node_1")
    r2 = deck.rect(s1, 5.0, 2.0, 3.0, 1.5, fill="5AC8FA", name="node_2")

    tl = MotionTimeline(slide_index=1)
    tl.add_action(TimelineAction(shape_id=r1.shape_id, stage=TimelineStage.SUBJECT_MOTION, relation=TimingRelation.WITH_PREVIOUS, duration=520, easing=EasingCurve.DECELERATED_GLIDE))
    tl.add_action(TimelineAction(shape_id=r2.shape_id, stage=TimelineStage.CONTENT_ENTRANCE, relation=TimingRelation.STAGGER, duration=480, stagger_interval=90, easing=EasingCurve.SUBTLE_OVERSHOOT))
    written = tl.apply_to_slide(s1)
    assert written == 2
    assert tl.total_duration_ms() >= 520

    # Verify XML contains real <p:timing> + accel/decel + 3-keyframe overshoot <p:tavLst>
    tavs = s1._element.xpath(".//p:anim//p:tav")
    assert len(tavs) >= 5  # 2 keyframes for node_1 + 3 keyframes (incl tm=76000 overshoot) for node_2
    assert s1._element.xpath(".//p:anim//p:tav[@tm='76000']")
    p = tmp_path / "tl.pptx"
    deck.save(p)
    assert p.is_file()


def test_bridge_slides_and_strict_slide_count_guards(tmp_path: Path):
    deck = DeckBuilder("Bridge Guard", theme="keynote_dark", allow_bridge_slides=True, strict_slide_count=False)
    s1 = deck.new_slide()
    deck.rect(s1, 1.0, 2.0, 3.0, 2.0, fill="2997FF", name="!!hero")
    br = deck.add_bridge_slide(after_logical_slide=1, transition_id="device_to_fullscreen", morph_dur_ms=400, adv_tm_ms=50)
    assert is_bridge_slide(br) is not None
    trs = br._element.findall(f".//{{{P_NS}}}transition")
    assert len(trs) >= 1
    tr = trs[0]
    assert tr.get("advClick") == "0"
    assert tr.get("advTm") == "50"
    assert deck.logical_page_manifest()["logical_slide_count"] == 1
    assert deck.logical_page_manifest()["physical_slide_count"] == 2

    locked = DeckBuilder("Locked", strict_slide_count=True)
    locked.new_slide()
    with pytest.raises(InvalidParameterError):
        locked.add_bridge_slide()


def test_sequence_and_handoff_api_produce_continuous_deck(tmp_path: Path):
    deck = DeckBuilder("Seq API", theme="keynote_dark", motion_intensity=MotionIntensity.CINEMATIC)
    scenes = deck.sequence(
        scenes=[
            {"actor": "hub", "effect": "hero_to_feature"},
            {"actor": "hub", "effect": "infinite_push_in"},
            {"actor": "hub", "effect": "device_to_fullscreen", "is_bridge": True, "duration_ms": 400},
            {"actor": "hub", "effect": "device_to_fullscreen"},
        ],
        mode="continuous",
        advance="single_click",
    )
    _, sb, _ = deck.handoff(
        source_actor="hub",
        target_actors=["mod_a", "mod_b", "mod_c", "mod_d"],
        effect="radial_explode",
        source_slide=scenes[-1],
    )
    deck.transition(source=sb, effect="magnetic_assembly", actor="hub")
    p = tmp_path / "seq_handoff.pptx"
    deck.save(p)

    rep = audit_continuity(p)
    assert rep["passed"] is True
    assert rep["metrics"]["9_bridge_slide_count"] == 1
    assert rep["metrics"]["1_subject_continuity_rate"] == 1.0


def test_continuity_audit_blocks_fake_glow_and_stationary_gaming(tmp_path: Path):
    """Adding !!glow1, !!foot, or motionless identical boxes must NOT count as meaningful continuity."""
    deck = DeckBuilder("Fake Continuity", theme="keynote_dark")
    for _ in range(3):
        s = deck.new_slide()
        deck.glow(s, 6.6, 3.7, 3.0, "2997FF", slot=1)
        deck.rect(s, 0.0, 0.0, 13.3, 7.5, fill="0B0D14", name="!!bg_layer")
        deck.rect(s, 2.0, 2.0, 3.0, 2.0, fill="2997FF", name="!!static_box")
        deck.add_morph(s, dur=950)
    p = tmp_path / "gaming.pptx"
    deck.save(p)

    rep = audit_continuity(p, profile="showcase")
    assert rep["passed"] is False
    assert rep["metrics"]["6_morph_subject_matches"] == 0
    assert rep["metrics"]["1_subject_continuity_rate"] == 0.0
    assert rep["metrics"]["13_meaningless_bg_match_count"] > 0
