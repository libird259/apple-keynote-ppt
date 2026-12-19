"""Synthetic tests for single-strip UI scroll stitching and local double-contour ghost QA."""

from __future__ import annotations

import numpy as np
from PIL import Image, ImageDraw
from pptx import Presentation

from scripts import DeckBuilder, PresentationBrief, SlideInput
from scripts.audit_structure import audit_structure
from scripts.crop_motion import same_media
from scripts.frame_scan import local_double_contour
from scripts.prism import _register_vertical_scroll


def _make_long_ui(height=1200, width=320, *, top_bar=0, bot_bar=0):
    img = Image.new("RGB", (width, height), (18, 20, 32))
    draw = ImageDraw.Draw(img)
    colors = [(230, 80, 120), (80, 170, 240), (90, 220, 150), (240, 180, 70), (180, 120, 245)]
    for i in range(10):
        y0 = 20 + i * 115
        draw.rounded_rectangle((18, y0, width - 18, y0 + 92), radius=14, fill=(36, 40, 58), outline=colors[i % 5], width=3)
        draw.rectangle((36, y0 + 18, 120, y0 + 38), fill=(235, 240, 250))
        draw.rectangle((36, y0 + 50, 220, y0 + 66), fill=colors[i % 5])
        draw.line((180, y0 + 78, width - 36, y0 + 28), fill=(120, 230, 255), width=3)
    return img, top_bar, bot_bar


def _render_scroll_frames(tmp_path, offsets=(0, 120, 240), *, top_bar=0, bot_bar=0, view_h=600, popup_mid=False, diff_size=False):
    long_im, _, _ = _make_long_ui(height=1000, width=320)
    paths = []
    for idx, off in enumerate(offsets):
        w = 360 if (diff_size and idx == 1) else 320
        scroll_h = view_h - top_bar - bot_bar
        crop = long_im.crop((0, off, 320, off + scroll_h))
        if w != 320:
            crop = crop.resize((w, scroll_h))
        frame = Image.new("RGB", (w, view_h), (12, 14, 24))
        frame.paste(crop, (0, top_bar))
        d = ImageDraw.Draw(frame)
        if top_bar:
            d.rectangle((0, 0, w, top_bar), fill=(25, 28, 44))
            d.rectangle((20, 16, 120, top_bar - 16), fill=(230, 235, 245))
            d.ellipse((w - 60, 12, w - 20, top_bar - 12), fill=(70, 200, 160))
        if bot_bar:
            d.rectangle((0, view_h - bot_bar, w, view_h), fill=(22, 24, 38))
            for k in range(3):
                cx = w * (k + 1) // 4
                d.rectangle((cx - 18, view_h - bot_bar + 18, cx + 18, view_h - 18), fill=(150, 160, 220))
        if popup_mid and idx == 1:
            d.rectangle((24, top_bar + 60, w - 24, top_bar + 340), fill=(240, 240, 245), outline=(220, 40, 40), width=6)
            for y in range(top_bar + 90, top_bar + 320, 28):
                d.rectangle((48, y, w - 48, y + 12), fill=(30, 35, 50))
        p = tmp_path / f"scroll_{idx}.png"
        frame.save(p)
        paths.append(p)
    return paths


def _build_ui_deck(tmp_path, paths, regions):
    items = [
        SlideInput(f"State {i}", assets=[str(p)], content_kind="interface", ui_region=r)
        for i, (p, r) in enumerate(zip(paths, regions), 1)
    ]
    brief = PresentationBrief(
        "UI Scroll",
        product_type="hybrid",
        motion_intensity="cinematic",
        allow_bridge_slides=False,
        duration_min=0.3,
        slides_input=items,
    )
    deck = DeckBuilder.from_brief(brief, cache_dir=tmp_path)
    out = tmp_path / "ui.pptx"
    deck.save(out)
    return out, deck.direction_plan


def test_scroll_chain_uses_single_shared_media_and_crop_window(tmp_path):
    paths = _render_scroll_frames(tmp_path, offsets=(0, 120, 240))
    # Region tracks card #2 scrolling up inside 600px view
    regions = [(18 / 320, (250 - off) / 600, 284 / 320, 92 / 600) for off in (0, 120, 240)]
    out, plan = _build_ui_deck(tmp_path, paths, regions)
    assert all(m.get("mode") == "scroll_strip" for m in plan.prism_matches)
    assert all(b.recommended_transition == "continuous_vertical_scroll" for b in plan.storyboard)

    t1 = audit_structure(out)
    assert not any(f["code"] == "MORPH_IMAGE_ASSET_SWAP" for f in t1["findings"])
    prs = Presentation(str(out))
    pics = [[s for s in sl.shapes if s.name.startswith("!!prism_")] for sl in prs.slides]
    assert all(len(p) == 1 for p in pics)
    assert same_media(pics[0][0], pics[1][0]) and same_media(pics[1][0], pics[2][0])
    crops = [(p[0].crop_top, p[0].crop_bottom) for p in pics]
    assert crops[0][0] < crops[1][0] < crops[2][0]
    assert crops[0][1] > crops[1][1] > crops[2][1]


def test_scroll_chain_preserves_fixed_chrome_bars(tmp_path):
    paths = _render_scroll_frames(tmp_path, offsets=(0, 100, 200), top_bar=56, bot_bar=64)
    regions = [(18 / 320, (56 + 250 - off) / 600, 284 / 320, 92 / 600) for off in (0, 100, 200)]
    out, plan = _build_ui_deck(tmp_path, paths, regions)
    assert all(m.get("mode") == "scroll_strip" for m in plan.prism_matches)
    prs = Presentation(str(out))
    tops = [[s for s in sl.shapes if s.name.endswith("_top::screen")] for sl in prs.slides]
    bots = [[s for s in sl.shapes if s.name.endswith("_bot::screen")] for sl in prs.slides]
    assert all(len(t) == 1 for t in tops) and all(len(b) == 1 for b in bots)
    assert same_media(tops[0][0], tops[1][0]) and same_media(bots[0][0], bots[2][0])


def test_scroll_registration_rejects_small_local_refresh(tmp_path):
    paths = _render_scroll_frames(tmp_path)
    assert _register_vertical_scroll(paths[0], paths[1]) is not None
    im = Image.open(paths[1]).convert("RGB")
    ImageDraw.Draw(im).rectangle((86, 258, 100, 273), fill=(0, 0, 0))
    im.save(paths[1])
    assert _register_vertical_scroll(paths[0], paths[1]) is None


def test_scroll_registration_accepts_only_fully_opaque_rgba(tmp_path):
    paths = _render_scroll_frames(tmp_path)
    with Image.open(paths[1]) as raw:
        im = raw.convert("RGBA")
    im.save(paths[1])
    assert _register_vertical_scroll(paths[0], paths[1]) is not None
    im.putpixel((123, 120), (0, 0, 0, 0))
    im.save(paths[1])
    assert _register_vertical_scroll(paths[0], paths[1]) is None


def test_hybrid_chart_and_summary_preserve_scroll_media(tmp_path):
    paths = _render_scroll_frames(tmp_path)
    items = [SlideInput("Load", series=[("Low", 25), ("High", 90)], unit="%")]
    for i, path in enumerate(paths):
        items.append(SlideInput(f"State {i}", assets=[path], content_kind="interface",
                                ui_region=(18 / 320, (250 - i * 120) / 600, 284 / 320, 92 / 600)))
    items.append(SlideInput("Checks", points=["Speed", "Accuracy", "Battery"], content_kind="summary"))
    brief = PresentationBrief("Demo", product_type="hybrid", slides_input=items,
                              motion_intensity="cinematic", allow_bridge_slides=False)
    deck = DeckBuilder.from_brief(brief, cache_dir=tmp_path)
    file = tmp_path / "mixed.pptx"
    deck.save(file)
    assert audit_structure(file)["errors"] == 0
    assert [beat.reason for beat in deck.direction_plan.storyboard] == [
        "report_reading", "prism_scroll", "prism_scroll", "report_reading"
    ]
    assert all(beat.transition_kind == "morph" for beat in deck.direction_plan.storyboard)
    prs = Presentation(file)
    assert [sum(s.name.startswith("!!prism_") for s in slide.shapes) for slide in prs.slides] == [0, 1, 1, 1, 0]
    for static, reduced in [(True, False), (False, True)]:
        items[0].must_be_static = static
        brief.reduced_motion = reduced
        quiet = DeckBuilder.from_brief(brief, cache_dir=tmp_path)
        assert quiet.direction_plan.storyboard[0].transition_kind != "morph"


def test_scroll_registration_rejects_diff_size_and_local_popup(tmp_path):
    # Differing image dimensions / aspect ratios -> refuses to force-stitch
    paths_sz = _render_scroll_frames(tmp_path, offsets=(0, 120, 240), diff_size=True)
    regions_sz = [(18 / 320, (250 - off) / 600, 284 / 320, 92 / 600) for off in (0, 120, 240)]
    _, plan_sz = _build_ui_deck(tmp_path, paths_sz, regions_sz)
    assert not any(m.get("mode") == "scroll_strip" for m in plan_sz.prism_matches)

    # Local popup in middle frame -> refuses to force-stitch
    paths_pop = _render_scroll_frames(tmp_path, offsets=(0, 120, 240), popup_mid=True)
    _, plan_pop = _build_ui_deck(tmp_path, paths_pop, regions_sz)
    assert not any(m.get("mode") == "scroll_strip" for m in plan_pop.prism_matches)


def test_local_double_contour_catches_crossfade_and_passes_negatives():
    def frame_with_digit_and_chart(y_off):
        f = np.full((240, 140, 3), 18, dtype=np.uint8)
        f[30 + y_off : 54 + y_off, 20:95] = 235
        f[70 + y_off : 74 + y_off, 20:115] = 160
        f[130 + y_off : 134 + y_off, 20:120] = 120
        return f

    start = frame_with_digit_and_chart(40)
    end = frame_with_digit_and_chart(0)
    crossfade = ((start.astype(np.float32) + end.astype(np.float32)) * 0.5).astype(np.uint8)
    moved_single = frame_with_digit_and_chart(20)

    # Positive: crossfade ghosting is caught
    pos = local_double_contour(start, crossfade, end)
    assert pos["flagged"] and pos["max_band"] >= 0.8

    # Negative 1: static fine text / lines
    static = np.full((240, 140, 3), 18, dtype=np.uint8)
    static[40:42, 15:125] = 220
    static[90:92, 15:125] = 220
    assert local_double_contour(static, static, static)["flagged"] is False
    assert local_double_contour(static, static, static)["max_band"] == 0.0

    # Negative 2: normal table lines
    table = np.full((240, 140, 3), 24, dtype=np.uint8)
    for y in range(20, 220, 28):
        table[y : y + 1, 12:128] = 185
    for x in (12, 60, 128):
        table[20:200, x : x + 1] = 185
    assert local_double_contour(table, table, table)["flagged"] is False
    assert local_double_contour(table, table, table)["max_band"] == 0.0

    # Negative 3: single copy moving smoothly
    neg_move = local_double_contour(start, moved_single, end)
    assert neg_move["flagged"] is False
    assert neg_move["max_band"] < 0.1
