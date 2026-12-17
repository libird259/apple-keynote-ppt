"""Camera joins, render evidence and speaker-controlled playback."""

import json
import math
from zipfile import ZipFile

import numpy as np
import pytest
from PIL import Image
from pptx import Presentation

from scripts import DeckBuilder
from scripts.blender_renderer import render_studio_shot
from scripts.exceptions import InvalidParameterError
from scripts.morph_engine import inspect_transition
from scripts.studio_dolly import nocturne_pose


def pose(name, t, side="left"):
    return nocturne_pose(name, t, (2, 2, 1), 55, 16/9, side)


def test_camera_windows_and_lighting_meet():
    for before, after, time in (("umbra", "zenith", .30), ("zenith", "afterglow", .63)):
        assert pose(before, 1) == pytest.approx(pose(after, 0))
        assert pose(after, 0) == pytest.approx(pose("nocturne", time))
    samples = [pose("nocturne", i / 240) for i in range(241)]
    assert all(math.isfinite(x) for frame in samples for x in frame.values())
    assert all(frame["focus"] > 0 and frame["distance"] > 0 for frame in samples)
    assert samples[0]["pitch"] < samples[140]["pitch"] > samples[-1]["pitch"]
    assert samples[-1]["shift"] == -pose("nocturne", 1, "right")["shift"]
    assert pose("nocturne", 1, "none")["shift"] == 0
    for k in ("pitch", "yaw", "shift", "sweep"):
        assert np.abs(np.diff([f[k] for f in samples], n=2)).max() < .002


@pytest.mark.parametrize("options", [
    {"shot": "umbra"}, {"mode": "dolly", "shot": "invalid"},
    {"mode": "dolly", "copy_side": "right"}, {"shot": "zenith", "mode": "dolly", "copy_side": "unknown"}
])
def test_bad_options_fail_before_blender(tmp_path, options):
    with pytest.raises(InvalidParameterError):
        render_studio_shot(tmp_path / "model.glb", tmp_path, **options)


def setup_folder(tmp_path, monkeypatch, side="left", fault=None):
    metadata = dict(fps=30, shot="nocturne", images=["original"] * 30, copy_side=side)
    (tmp_path / "render_manifest.json").write_text(json.dumps(metadata))
    (tmp_path / "dolly.mp4").write_bytes(b"stub")
    for i in (0, 15, 29):
        Image.new("RGB", (320, 180), (4*i, 85, 128)).save(tmp_path / f"dolly_{i:04d}.png")

    def decode(path, width):
        for i in range(29 if fault == "short" else 30):
            frame = np.full((180, 320, 3), (4*i, 85, 128), dtype=np.uint8)
            if fault == "pose" and i == 15:
                frame[:] = 0
            yield i, i / (24 if fault == "fps" else 30), frame

    monkeypatch.setattr("scripts.studio_reveal.iter_frames", decode)


@pytest.mark.parametrize("manual,side", [(True, "left"), (False, "right")])
def test_reveal_keeps_text_native_and_uses_real_duration(tmp_path, monkeypatch, manual, side):
    setup_folder(tmp_path, monkeypatch, side)
    deck = DeckBuilder(cache_dir=tmp_path)
    deck.studio_reveal(tmp_path, "夜航\nNOCTURNE", auto_advance=not manual)
    dest = tmp_path / "show.pptx"
    deck.save(dest)
    a, b = list(Presentation(dest).slides)
    assert inspect_transition(a).adv_tm_ms == (None if manual else 1000)
    assert inspect_transition(b).adv_tm_ms == (None if manual else 2600)
    assert bool(b._element.xpath("./p:timing")) == (not manual)
    if manual:
        assert not inspect_transition(b).has_visual_effect
    texts = [s for s in b.shapes if s.has_text_frame]
    assert [s.text for s in texts] == ["夜航", "NOCTURNE"]
    assert (texts[0].left > deck.prs.slide_width / 2) == (side == "right")
    assert b.shapes[0].image.blob == (tmp_path / "dolly_0029.png").read_bytes()


def test_reduced_uses_only_landing(tmp_path, monkeypatch):
    setup_folder(tmp_path, monkeypatch)
    (tmp_path / "dolly.mp4").unlink()
    deck = DeckBuilder(reduced_motion=True, cache_dir=tmp_path)
    movie, title = deck.studio_reveal(tmp_path, "静态")
    assert movie is None and len(deck.prs.slides) == 1 and not title._element.xpath("./p:timing")
    path = tmp_path / "calm.pptx"
    deck.save(path)
    with ZipFile(path) as z:
        assert not any(entry.endswith(".mp4") for entry in z.namelist())


@pytest.mark.parametrize("fault", ["pose", "short", "fps"])
def test_mismatched_clip_cannot_leave_half_a_reveal(tmp_path, monkeypatch, fault):
    setup_folder(tmp_path, monkeypatch, fault=fault)
    deck = DeckBuilder(cache_dir=tmp_path)
    with pytest.raises(InvalidParameterError):
        deck.studio_reveal(tmp_path, "标题")
    assert len(deck.prs.slides) == 0
