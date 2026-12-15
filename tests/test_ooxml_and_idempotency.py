"""Tests for namespace-aware Morph XML detection, missing clrMapOvr, and animation idempotency."""
from __future__ import annotations

from pathlib import Path

from lxml import etree
from pptx.oxml.ns import qn

from scripts import DeckBuilder, MotionLevel, clear_transition, inspect_transition, set_fade_black, set_morph
from scripts.morph_engine import P_NS


def test_morph_xml_namespace_detection_no_text_false_positive(tmp_path: Path):
    deck = DeckBuilder(theme="dark")
    s1 = deck.new_slide()
    # Negative test: slide contains literal text "morph" and "<p159:morph" as text, NOT transition XML!
    deck.text(s1, 1.0, 1.5, 8.0, 1.0, "This text mentions morph and p159:morph casually.")
    info1 = inspect_transition(s1)
    assert info1.present is False
    assert info1.is_morph is False

    s2 = deck.new_slide()
    set_morph(s2, dur=1150, option="byObject")
    info2 = inspect_transition(s2)
    assert info2.present is True
    assert info2.is_morph is True
    assert info2.morph_option == "byObject"
    assert info2.has_alternate_content is True
    assert info2.has_choice is True
    assert info2.choice_requires == "p159"
    assert info2.has_fallback is True
    assert info2.fallback_kind == "fade"
    assert info2.duration_ms == 1150
    assert info2.transition_count == 1

    s3 = deck.new_slide()
    set_fade_black(s3, dur=850)
    info3 = inspect_transition(s3)
    assert info3.present is True
    assert info3.is_morph is False
    assert info3.kind == "fade"
    assert info3.duration_ms == 850


def test_transition_works_without_clrmapovr():
    deck = DeckBuilder(theme="dark")
    s = deck.new_slide()
    sld = s._element
    clr = sld.find(qn("p:clrMapOvr"))
    if clr is not None:
        sld.remove(clr)
    assert sld.find(qn("p:clrMapOvr")) is None

    set_morph(s, dur=950)
    assert inspect_transition(s).is_morph is True
    set_fade_black(s, dur=800)
    assert inspect_transition(s).kind == "fade"
    assert inspect_transition(s).transition_count == 1
    clear_transition(s)
    assert inspect_transition(s).present is False


def test_animation_and_transition_idempotency_and_merge(tmp_path: Path):
    deck = DeckBuilder(theme="dark")
    s = deck.new_slide()
    r1 = deck.rect(s, 1.0, 2.0, 3.0, 1.5, fill="1F1F24", name="card_plain")
    t1 = deck.text(s, 1.2, 2.2, 2.6, 0.8, "Card body")

    # Repeated morph & fade_black calls must never duplicate nodes
    deck.add_morph(s, dur=900)
    deck.add_morph(s, dur=1050)
    deck.add_fade_black(s, dur=880)
    deck.add_morph(s, dur=1100)
    info = inspect_transition(s)
    assert info.transition_count == 1
    assert info.is_morph is True
    assert info.duration_ms == 1100

    # Preserve mode leaves existing transition untouched
    deck.add_fade_black(s, dur=500, mode="preserve")
    assert inspect_transition(s).is_morph is True
    assert inspect_transition(s).duration_ms == 1100

    # Repeated add_builds must stay single <p:timing> and preserve schema validity
    deck.add_builds(s, level=MotionLevel.SPATIAL_REFLOW)
    xml_once = etree.tostring(s._element.find(qn("p:timing")))
    deck.add_builds(s, level=MotionLevel.SPATIAL_REFLOW)
    assert len(s._element.findall(qn("p:timing"))) == 1
    xml_twice = etree.tostring(s._element.find(qn("p:timing")))
    assert xml_once == xml_twice

    # Clear tool-generated animations cleanly
    removed = deck.clear_generated_animations(s)
    assert removed > 0
    assert len(s._element.findall(qn("p:timing"))) == 0

    # Inject a simulated pre-existing user animation targeting r1, then merge t1 safely
    user_timing = etree.fromstring(
        f'<p:timing xmlns:p="{P_NS}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" nodeType="tmRoot">'
        f'<p:childTnLst><p:seq concurrent="1"><p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
        f'<p:childTnLst><p:par><p:cTn id="77" fill="hold" nodeType="clickEffect"><p:childTnLst>'
        f'<p:set><p:cBhvr><p:cTn id="78" dur="1"/><p:tgtEl><p:spTgt spid="{r1.shape_id}"/></p:tgtEl>'
        f'<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>'
        f'</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'
    )
    s._element.append(user_timing)
    added = deck.add_builds(s, mode="merge")
    assert added >= 1
    # User animation cTn id=77 preserved; tool generated new IDs > 78
    all_ids = {int(el.get("id")) for el in s._element.find(qn("p:timing")).findall(f".//{{{P_NS}}}cTn")}
    assert 77 in all_ids
    assert len(all_ids) > 2

    # Clearing tool-generated animations preserves user's cTn id=77!
    deck.clear_generated_animations(s)
    remaining_ids = {int(el.get("id")) for el in s._element.find(qn("p:timing")).findall(f".//{{{P_NS}}}cTn")}
    assert 77 in remaining_ids
    assert t1.shape_id is not None
