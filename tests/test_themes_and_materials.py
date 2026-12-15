"""Tests for 8-theme system, custom registration, OS font fallbacks, and 15 visual materials."""
from __future__ import annotations

import json
from pathlib import Path

import pytest
from PIL import Image

from scripts import (
    DeckBuilder,
    InvalidParameterError,
    MaterialNotFoundError,
    ThemeNotFoundError,
    ThemeSpec,
    get_material_spec,
    get_theme,
    list_materials,
    list_themes,
    load_theme,
    register_theme,
    resolve_os_fonts,
)
from scripts.material_engine import render_liquid_glass_png, render_mesh_gradient_png


def test_all_eight_themes_and_aliases():
    themes = list_themes()
    for expected in (
        "keynote_dark",
        "keynote_light",
        "pro_titanium",
        "intelligence_gradient",
        "wwdc_developer",
        "liquid_glass",
        "education",
        "cinematic",
    ):
        assert expected in themes
        t = get_theme(expected)
        assert t.name == expected
        assert len(t.color("bg")) == 6
        assert len(t.color("fg")) == 6

    assert get_theme("dark").name == "keynote_dark"
    assert get_theme("light").name == "keynote_light"


def test_custom_theme_register_and_load_json(tmp_path: Path):
    custom_dict = {
        "name": "studio_emerald",
        "display_name": "Studio Emerald",
        "mode": "dark",
        "colors": {"bg": "04120C", "fg": "F2FBF7", "accent": "34D399"},
    }
    reg = register_theme(ThemeSpec.from_dict(custom_dict))
    assert get_theme("studio_emerald").color("bg") == "04120C"
    assert reg.display_name == "Studio Emerald"

    fp = tmp_path / "custom.json"
    fp.write_text(json.dumps(custom_dict), encoding="utf-8")
    loaded = load_theme(fp)
    assert loaded.name == "studio_emerald"

    with pytest.raises(ThemeNotFoundError):
        get_theme("definitely_nonexistent_theme_xyz")


def test_os_font_fallbacks():
    t = get_theme("keynote_dark")
    win = resolve_os_fonts(t, platform_override="win32")
    mac = resolve_os_fonts(t, platform_override="darwin")
    lin = resolve_os_fonts(t, platform_override="linux")
    assert win["cjk_bold"] == "Microsoft YaHei"
    assert mac["cjk_bold"] == "PingFang SC"
    assert lin["cjk_bold"] in ("Noto Sans CJK SC", "WenQuanYi Micro Hei")


def test_all_15_materials_and_liquid_glass_rendering(tmp_path: Path):
    mats = list_materials()
    assert len(mats) >= 15
    for m in mats:
        spec = get_material_spec(m)
        assert spec.implementation
        assert spec.fallback
        assert spec.native_editability

    with pytest.raises(MaterialNotFoundError):
        get_material_spec("missing_material")

    bg_png = render_mesh_gradient_png(tmp_path / "mesh.png", 320, 180)
    assert bg_png.is_file()
    glass_png = render_liquid_glass_png(
        tmp_path / "glass.png",
        width_in=4.0,
        height_in=2.2,
        theme=get_theme("liquid_glass"),
        backdrop_image=bg_png,
    )
    with Image.open(glass_png) as im:
        assert im.mode == "RGBA"
        assert im.size[0] > 400 and im.size[1] > 200
        # Verify genuine transparency padding around rounded glass silhouette
        assert im.getpixel((0, 0))[3] == 0
        assert im.getpixel((im.size[0] // 2, im.size[1] // 2))[3] > 150

    deck = DeckBuilder(theme="liquid_glass", cache_dir=tmp_path / "cache")
    s = deck.new_slide()
    deck.liquid_glass(s, 1.0, 1.5, 4.5, 2.5, name="!!glass_card")
    deck.liquid_glass(s, 6.2, 1.5, 4.5, 2.5, name="!!glass_native", native_only=True)
    out = tmp_path / "materials.pptx"
    deck.save(out)
    assert out.is_file()

    with pytest.raises(InvalidParameterError):
        render_liquid_glass_png(tmp_path / "bad.png", width_in=0.0, height_in=1.0)
