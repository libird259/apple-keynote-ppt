"""Prevent placeholder regressions and verify the master edit boundaries."""

import numpy as np
import pytest
from pptx.enum.shapes import MSO_SHAPE_TYPE

from examples.motion_showcase.master_graphite import locate
from scripts import DeckBuilder


def test_parts_reuse_source_names(tmp_path):
    deck = DeckBuilder(cache_dir=tmp_path)
    fields = ["crown", "wheel", "sink", "chip"]
    _, spread, _ = deck.handoff(effect="radial_explode", source_actor="body", target_actors=fields)
    _, closed, _ = deck.transition(effect="magnetic_assembly", source=spread, actor="body")
    for page in (spread, closed):
        photos = [s.name for s in page.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
        for part in fields:
            assert photos.count("!!" + part) == 1


def test_native_signal_stays_editable(tmp_path):
    deck = DeckBuilder(cache_dir=tmp_path)
    a, b, _ = deck.transition(effect="ui_element_extraction", actor="audio")
    for page in (a, b):
        bars = [s for s in page.shapes if s.name.startswith("!!audio::wave")]
        assert len(bars) == 51
        assert all(s.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE for s in bars)
        assert len({s.name for s in bars}) == 51


def test_master_rejects_wrong_footage():
    arc = np.random.default_rng(42).normal(size=(240, 128))
    export = np.pad(arc[np.rint(np.arange(250) * 0.96).astype(int)], ((20, 30), (0, 0)))
    assert locate(export, arc, 62.5) == (20, 270)
    with pytest.raises(ValueError):
        locate(export, arc, 30)
    export[120:175] = 0
    with pytest.raises(ValueError):
        locate(export, arc, 62.5)
