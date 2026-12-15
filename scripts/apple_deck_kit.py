"""Backward-compatible v1 facade (`apple_deck_kit.py`) re-exporting v2 `DeckBuilder`."""
from __future__ import annotations

import sys
from pathlib import Path

if not __package__:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
    __package__ = "scripts"

from .deck_builder import EMU, TOKENS, DeckBuilder, rgb
from .material_engine import apply_rounded_image_mask
from .morph_engine import P_NS, set_fade_black, set_morph

__all__ = [
    "DeckBuilder",
    "EMU",
    "P_NS",
    "TOKENS",
    "apply_rounded_image_mask",
    "rgb",
    "set_fade_black",
    "set_morph",
]
