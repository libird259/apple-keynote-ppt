from PIL import Image
from pptx.util import Inches

from scripts import DeckBuilder
from scripts.audit_structure import audit_structure
from scripts.qa_runner import run_qa


def audit(tmp_path, effects, reduced=False):
    deck = DeckBuilder(reduced_motion=reduced, cache_dir=tmp_path)
    for effect in ["fade", *effects]:
        deck.set_transition(deck.new_slide(), kind=effect)
    result = audit_structure(deck.save(tmp_path / "test.pptx"))
    return result["transition_mix"], [
        f for f in result["findings"] if f["code"] == "REPEATED_PAGE_FADES"
    ]


def test_mixed_transitions_skip_cover_and_legacy_fallback(tmp_path):
    mix, warnings = audit(tmp_path, ["morph", "fade", "fade_black"] * 3)
    assert mix == {"boundaries": 9, "fade_targets": [3, 4, 6, 7, 9, 10],
                   "longest_fade_run": 2, "morph_count": 3}
    assert len(warnings) == 1 and not warnings[0]["autofixable"]


def test_morph_fallback_is_not_primary(tmp_path):
    mix, warnings = audit(tmp_path, ["morph"] * 6)
    assert not warnings and not mix["fade_targets"]


def test_run_and_reduced_motion(tmp_path):
    effects = ["fade"] * 4 + ["morph"] * 5
    assert audit(tmp_path, effects)[1]
    assert not audit(tmp_path, effects, True)[1]


def test_balanced_and_short_decks(tmp_path):
    assert not audit(tmp_path, ["fade", "morph"] * 4)[1]
    assert not audit(tmp_path, ["fade"] * 3)[1]


def test_text_only_match_on_changed_dominant_images(tmp_path):
    deck = DeckBuilder(cache_dir=tmp_path)
    for i, color in enumerate(["red", "blue", "blue", "red"]):
        asset = tmp_path / f"{color}.png"
        Image.new("RGB", (320, 180), color).save(asset)
        slide = deck.new_slide()
        width = deck.sw if i < 3 else 1.0
        slide.shapes.add_picture(str(asset), 0, 0, width=Inches(width))
        deck.text(slide, 1 + i, 2, 2, 1, "1.07 s", name="!!seconds")
        if i:
            deck.set_transition(slide, kind="morph")
    result = run_qa(deck.save(tmp_path / "demo.pptx"), out_dir=tmp_path / "qa")
    flagged = [f["slide"] for f in result["tier1"]["findings"]
               if f["code"] == "TEXT_ONLY_MORPH_OVER_IMAGE_CHANGE"]
    assert flagged == [2]
    assert "Morph 3 · Fade 0" in (tmp_path / "qa/qa_report.md").read_text(encoding="utf8")

