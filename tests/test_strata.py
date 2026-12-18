from types import SimpleNamespace

import numpy as np
import pytest
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation

from scripts.audit_motion import slider_progress
from scripts.exceptions import InvalidParameterError
from scripts.prism_depth import Stage, inverse_map, pose, project
from scripts.prism_glyph import glyph_box


def test_projection_varies_with_depth_and_round_trips():
    box = (200, 125, 450, 208)
    a = project(box, 0, pose(0.33))
    b = project(box, 300, pose(0.33))
    assert np.linalg.norm(a - b) > 100
    assert a[1, 1] != a[0, 1]
    p = np.array(inverse_map(b, 450, 208) + (1,)).reshape((3, 3))
    corners = np.c_[b, np.ones(4)] @ p.T
    assert np.allclose(corners[:, :2] / corners[:, 2:], [[0, 0], [450, 0], [450, 208], [0, 208]])
    assert np.allclose(project(box, 0, pose(1)), project(box, 0, pose(0)))


def test_independent_planes_manual_return(tmp_path):
    source = Image.new("RGB", (320, 180), "#444455")
    ImageDraw.Draw(source).rectangle((55, 35, 202, 102), fill="#DDDDF0")
    layers = [dict(box=[0.14, 0.18, 0.55, 0.48], height=125), dict(box=[0.18, 0.76, 0.53, 0.12], height=245)]
    stage = Stage(source, layers, width=320)
    for t in [0, 1]:
        assert np.array_equal(stage.composite(t), source)
    assert not np.array_equal(stage.composite(0.35), stage.composite(0.7))
    deck = tmp_path / "live.pptx"
    stage.live(deck)
    slides = Presentation(deck).slides
    assert len(slides) == 5
    for i, slide in enumerate(slides):
        assert len(slide.shapes) == 4
        assert len(set(s.name for s in slide.shapes)) == 4
        assert "advTm" not in slide._element.xml
        assert (":morph" in slide._element.xml) == bool(i)
    assert [s.image.sha1 for s in slides[0].shapes] == [s.image.sha1 for s in slides[-1].shapes]
    with pytest.raises(InvalidParameterError):
        Stage(source, layers + layers, width=320)
    with pytest.raises(InvalidParameterError):
        Stage(source, [dict(box=[0, 0.2, 0.4, 0.5], height=500)], width=320)


def test_local_motion_rejects_cut_and_uniform_dissolve():
    def level(w):
        return [SimpleNamespace(name="!!level_slider_primary::glass", x=5, y=9, h=4, w=w)]

    def shot(w):
        data = np.zeros((28, 128, 3), np.uint8)
        data[9:13, 5 : 5 + w] = 200
        return data

    frames = [shot(w) for w in (15, 25, 39, 55, 69, 86, 94)]
    args = (range(len(frames)), level(15), level(94), (128, 28))
    assert slider_progress(frames, *args)["moving"]
    assert not slider_progress([frames[0]] * 3 + [frames[-1]] * 4, *args)["moving"]
    dissolve = [(frames[0] * (1 - t) + frames[-1] * t).astype("uint8") for t in np.linspace(0, 1, 7)]
    assert not slider_progress(dissolve, *args)["moving"]
    assert slider_progress(frames[::-1], args[0], args[2], args[1], args[3])["moving"]


@pytest.mark.parametrize("canvas_width", [420, 1200])
def test_glyph_fallback_needs_unique_shape(tmp_path, canvas_width):
    for name in ("msyhbd.ttc", "DejaVuSans.ttf", "arial.ttf"):
        try:
            font = ImageFont.truetype(name, 25)
            break
        except OSError:
            continue
    else:
        pytest.skip("No test font installed")
    image = Image.new("RGB", (canvas_width, 180), "#101011")
    file = tmp_path / "text.png"
    scope = (0, 0, 1, 1)
    draw = ImageDraw.Draw(image)
    draw.text((35, 18), "Signal", font=font, fill="white")
    image.save(file)
    assert glyph_box(file, "Signal", scope, [name])
    assert glyph_box(file, "Sunset", scope, [name]) is None
    draw.text((35, 95), "Signal", font=font, fill="white")
    image.save(file)
    with pytest.raises(InvalidParameterError):
        glyph_box(file, "Signal", scope, [name])
