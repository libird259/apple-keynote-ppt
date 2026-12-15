"""A content-only sequence must never import the gallery's sample product."""
from zipfile import ZipFile

import pytest
from PIL import Image
from pptx import Presentation

from scripts import DeckBuilder
from scripts.exceptions import InvalidParameterError
from scripts.morph_engine import inspect_transition


@pytest.mark.parametrize("intensity", ["minimal", "balanced", "cinematic", "showcase"])
def test_unlabelled_steps_preserve_user_copy_only(tmp_path, intensity):
    titles = ["智能宠物饮水机", "滤芯结构", "噪声测试", "结论"]
    deck = DeckBuilder(cache_dir=tmp_path, motion_intensity=intensity)
    deck.sequence(scenes=[{"title": title, "notes": f"讲稿{i}"} for i, title in enumerate(titles)])
    output = tmp_path / "drinking-water.pptx"
    deck.save(output)
    loaded = Presentation(output)
    assert len(loaded.slides) == len(titles)
    for i, slide in enumerate(loaded.slides):
        assert [s.text for s in slide.shapes if s.has_text_frame] == [titles[i]]
        assert slide.notes_slide.notes_text_frame.text == f"讲稿{i}"
        if i:
            assert inspect_transition(slide).duration_ms == 400
    with ZipFile(output) as z:
        assert not any(p.startswith("ppt/media/") for p in z.namelist())


def test_photo_inheritance_and_explicit_zoom(tmp_path):
    src = tmp_path / "portrait.png"
    Image.new("RGB", (40, 80), "blue").save(src)
    deck = DeckBuilder(cache_dir=tmp_path)
    pages = deck.sequence(scenes=[
        {"artwork": src, "title": "瓶身"},
        {"title": "滤芯"},
        {"effect": "infinite_push_in", "title": "细节"},
        {"title": "结束", "artwork": None},
    ])
    assert inspect_transition(pages[2]).is_morph
    for slide in pages[:3]:
        pictures = [s for s in slide.shapes if hasattr(s, "image")]
        assert len(pictures) == 1
        assert pictures[0].image.blob == src.read_bytes()
    assert pages[0].shapes[0].width / pages[0].shapes[0].height == pytest.approx(.5)
    assert len(pages[3].shapes) == 1


def test_no_gallery_fallback_in_protected_sequences(tmp_path):
    src = tmp_path / "user.png"
    Image.new("RGB", (80, 40), "white").save(src)
    deck = DeckBuilder(cache_dir=tmp_path)
    with pytest.raises(InvalidParameterError, match="Scene 3"):
        deck.sequence(scenes=[{"artwork": src}, {"effect": "portal_zoom"}, {"effect": "radial_explode"}])
    for effect in ("device_to_fullscreen", "number_to_chart", "infinite_pull_out"):
        with pytest.raises(InvalidParameterError, match="demo assets"):
            deck.sequence(scenes=[{"title": "项目"}, {"effect": effect}], allow_demo_assets=False)
    with pytest.raises(FileNotFoundError):
        deck.sequence(scenes=[{"artwork": tmp_path / "absent.png"}, {"title": "结论"}])
    assert not len(deck.prs.slides)


def test_implicit_step_respects_existing_slides(tmp_path):
    deck = DeckBuilder(cache_dir=tmp_path)
    first, last = [deck.new_slide() for _ in range(2)]
    deck.text(first, 1, 1, 3, 1, "Start")
    deck.text(last, 1, 1, 3, 1, "End")
    deck.set_transition(last, kind="morph", dur=875)
    seq = deck.sequence(scenes=[{"slide": first}, {"title": "Middle"}, {"slide": last}])
    assert list(deck.prs.slides) == seq
    assert [[sh.text for sh in s.shapes] for s in seq] == [["Start"], ["Middle"], ["End"]]
    assert inspect_transition(last).duration_ms == 875


def test_distinct_opening_and_zoom_photos(tmp_path):
    deck = DeckBuilder(cache_dir=tmp_path)
    photos = [tmp_path / f"{color}.png" for color in ("red", "green")]
    for photo in photos:
        Image.new("RGB", (120, 90), photo.stem).save(photo)
    pages = deck.sequence(scenes=[
        {"artwork": photos[0]},
        {"artwork": photos[1], "effect": "infinite_push_in"},
    ])
    for page, path in zip(pages, photos):
        assert len(page.shapes) == 1
        assert page.shapes[0].image.blob == path.read_bytes()


def test_prebuilt_input_rejects_implicit_demo_assets(tmp_path):
    deck = DeckBuilder(cache_dir=tmp_path)
    page = deck.new_slide()
    deck.text(page, 1, 2, 7, 1, "Original")
    with pytest.raises(InvalidParameterError, match="Scene 2"):
        deck.sequence(scenes=[{"slide": page}, {"effect": "number_to_chart"}])
    assert len(deck.prs.slides) == 1
    assert [sh.text for sh in page.shapes] == ["Original"]
