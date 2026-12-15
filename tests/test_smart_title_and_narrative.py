"""Tests for smart CJK/EN title matching, 3 copy modes, metric extraction, and fact grounding."""
from __future__ import annotations

from pathlib import Path

import pytest

from scripts import (
    CopyMode,
    DeckBuilder,
    FactGroundingError,
    FactLedger,
    audit_grounding,
    distill_headline,
    extract_key_metrics,
)
from scripts.audit_structure import audit_structure
from scripts.narrative_engine import ClaimEvidenceLink, build_story_arc, generate_speaker_notes


def test_smart_title_matching_prevents_cjk_ghosting(tmp_path: Path):
    deck = DeckBuilder(theme="keynote_dark")
    s1 = deck.new_slide()
    t1 = deck.title(s1, "风随指动，毫秒响应。")
    deck.rect(s1, 1.0, 2.5, 3.0, 2.0, fill="1F1F24", name="!!hero")

    s2 = deck.new_slide()
    # Different Chinese headline -> MUST NOT stay !!title!
    t2 = deck.title(s2, "双核协同，静音运行。")
    deck.rect(s2, 5.0, 2.5, 3.0, 2.0, fill="1F1F24", name="!!hero")
    deck.add_morph(s2)

    s3 = deck.new_slide()
    # Identical consecutive headline -> keeps !!title continuity!
    t3_pre = deck.title(s3, "双核协同，静音运行。")
    deck.rect(s3, 8.0, 2.5, 3.0, 2.0, fill="1F1F24", name="!!hero")
    deck.add_morph(s3)

    assert t1.name == "title_s01"
    assert t2.name == "title_s02"
    assert t3_pre.name == "!!title"

    out = tmp_path / "smart_title.pptx"
    deck.save(out)
    res = audit_structure(out)
    assert not any(f["code"] == "TITLE_MORPH_GHOST_RISK" for f in res["findings"])


def test_copy_modes_and_fact_grounding():
    src = "本系统支持通过手机网页远程控制风扇，实测控制延迟为 35 ms，降噪 12 dB。"
    h_launch = distill_headline(src, CopyMode.PRODUCT_LAUNCH)
    h_defense = distill_headline(src, CopyMode.ACADEMIC_DEFENSE)
    h_tech = distill_headline(src, CopyMode.TECHNICAL_PRESENTATION)
    assert h_launch != "" and h_defense != "" and h_tech != ""
    assert "本系统支持" not in h_launch

    metrics = extract_key_metrics(src)
    vals = {m.value for m in metrics}
    assert "35" in vals and "12" in vals

    ledger = FactLedger.from_sources([src])
    assert audit_grounding(["延迟仅 35 ms，降噪 12 dB"], ledger) == []

    # Negative test: fabricated metric 99.9% MUST be caught!
    ungrounded = audit_grounding(["功耗降低 99.9%"], ledger)
    assert len(ungrounded) == 1
    with pytest.raises(FactGroundingError):
        audit_grounding(["功耗降低 99.9%"], ledger, strict=True)

    arc = build_story_arc(
        "无线声热协同控制",
        [ClaimEvidenceLink("传统调节响应滞后", "WebSocket 实时闭环", "实测延迟 35 ms")],
        mode=CopyMode.ACADEMIC_DEFENSE,
        target_slides=6,
    )
    assert len(arc) == 6
    notes = generate_speaker_notes("核心方案", ["亮点 A", "亮点 B"], morph_cue="[⏸ 翻下页停1秒]")
    assert "翻下页停1秒" in notes
