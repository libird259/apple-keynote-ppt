"""Parameterized regression suite across all 36 Motion Continuity spatial relay transitions."""
from __future__ import annotations

from pathlib import Path

import pytest

from scripts import DeckBuilder, MotionIntensity, audit_continuity, get_transition_spec, list_transitions
from scripts.audit_structure import audit_structure
from scripts.choreography_engine import save_transitions_catalog_json
from scripts.morph_engine import inspect_transition

ALL_36_IDS = list_transitions()


def test_transitions_catalog_has_36_valid_entries(tmp_path: Path):
    assert len(ALL_36_IDS) == 36
    cat_path = save_transitions_catalog_json(tmp_path / "transitions_36.json")
    assert cat_path.is_file()
    for i, tid in enumerate(ALL_36_IDS, start=1):
        spec = get_transition_spec(tid)
        assert spec.number == i
        assert spec.start_state and spec.end_state and spec.fallback


@pytest.mark.parametrize("transition_id", ALL_36_IDS)
def test_every_transition_generates_valid_pptx_with_continuity(transition_id: str, tmp_path: Path):
    deck = DeckBuilder(
        f"Test {transition_id}",
        theme="keynote_dark",
        motion_intensity=MotionIntensity.CINEMATIC,
        allow_bridge_slides=True,
        cache_dir=tmp_path / ".cache",
    )
    sa, sb, bridges = deck.transition(effect=transition_id, actor="subj")
    pptx_path = tmp_path / f"{transition_id}.pptx"
    deck.save(pptx_path)

    st = audit_structure(pptx_path)
    assert st["passed"] is True, f"{transition_id} failed Tier 1: {st['findings']}"

    spec = get_transition_spec(transition_id)
    if spec.requires_bridge:
        assert len(bridges) >= 1
    assert inspect_transition(sb).is_morph is True

    cont = audit_continuity(pptx_path)
    assert cont["metrics"]["6_morph_subject_matches"] >= 1, f"{transition_id} produced 0 meaningful subject matches"
