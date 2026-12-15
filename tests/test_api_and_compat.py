"""Tests for public API consistency, backward compatibility, and protected input handling."""
from __future__ import annotations

import hashlib
from pathlib import Path

import pytest

from scripts import DeckBuilder, InvalidParameterError, ProtectedInputError
from scripts.apple_deck_kit import TOKENS, rgb
from scripts.apple_deck_kit import DeckBuilder as CompatDeckBuilder


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_deck_builder_theme_and_compat(tmp_path: Path):
    d1 = DeckBuilder(theme="dark", deck_title="Dark Deck")
    assert d1.theme.name == "keynote_dark"
    s1 = d1.new_slide()
    d1.eyebrow(s1, "INTRO")
    d1.title(s1, "Hello World")
    d1.rect(s1, 1.0, 2.2, 4.0, 2.0, fill=TOKENS["CARD"], name="!!card_1")
    d1.glow(s1, 6.5, 3.5, 2.5, "2997FF", alpha=24)
    d1.footer(s1)
    p1 = tmp_path / "dark.pptx"
    d1.save(p1)
    assert p1.is_file()

    # Backward-compatible apple_deck_kit import
    d2 = CompatDeckBuilder(theme="light", deck_title="Light Compat")
    assert d2.theme.name == "keynote_light"
    assert str(rgb("2997FF")) == "2997FF"


def test_invalid_parameters_raise_clean_exceptions(tmp_path: Path):
    with pytest.raises(InvalidParameterError):
        DeckBuilder(slide_width_in=-1.0)
    d = DeckBuilder(theme="dark")
    s = d.new_slide()
    with pytest.raises(InvalidParameterError):
        d.text(s, 1, 1, 2, 1, "bad align", align="z")
    with pytest.raises(InvalidParameterError):
        d.text(s, 1, 1, 2, 1, "bad size", size=0)
    with pytest.raises(InvalidParameterError):
        d.rect(s, 1, 1, 0, 1)


def test_input_file_protection_on_existing_deck(tmp_path: Path):
    src = tmp_path / "original.pptx"
    d = DeckBuilder(theme="dark")
    s = d.new_slide()
    d.title(s, "Original")
    d.save(src)
    orig_hash = _sha256(src)

    loaded = DeckBuilder.from_existing(src)
    with pytest.raises(ProtectedInputError):
        loaded.save(src)
    assert _sha256(src) == orig_hash

    out = tmp_path / "upgraded.pptx"
    loaded.add_morph(loaded.prs.slides[0])
    loaded.save(out)
    assert out.is_file()
    assert _sha256(src) == orig_hash
