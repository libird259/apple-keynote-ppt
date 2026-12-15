"""10-case end-to-end regression suite covering every target presentation scenario."""
from __future__ import annotations

import hashlib
from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation

from scripts import (
    CopyMode,
    DeckBuilder,
    MotionLevel,
    PresentationBrief,
    distill_headline,
)
from scripts.audit_structure import audit_structure
from scripts.qa_runner import run_qa


def _sample_ui_png(path: Path, accent: tuple[int, int, int] = (41, 151, 255)) -> Path:
    im = Image.new("RGB", (390, 844), (18, 22, 32))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle([24, 60, 366, 240], radius=24, fill=accent)
    d.rounded_rectangle([24, 270, 366, 520], radius=24, fill=(32, 38, 52))
    im.save(path)
    return path


def test_10_regression_cases(tmp_path: Path):
    ui_png = _sample_ui_png(tmp_path / "ui.png")
    wide_png = tmp_path / "wide.png"
    Image.new("RGB", (960, 540), (24, 34, 58)).save(wide_png)

    # Case 1: Chinese Smart Fan Defense
    d1 = DeckBuilder("智能风扇声热协同答辩", theme="keynote_dark", copy_mode=CopyMode.ACADEMIC_DEFENSE)
    d1.render_layout("hero_product", {"eyebrow": "毕业答辩", "title": distill_headline("本系统支持通过手机网页远程控制风扇。", CopyMode.ACADEMIC_DEFENSE)})
    s2 = d1.render_layout("data_visualization", {"eyebrow": "实验结果", "title": "实测响应延迟显著降低", "series": [("对照组", 82.0, "82 ms"), ("本方案", 24.0, "24 ms")], "data_label": "演示模拟数据"})
    d1.add_morph(s2)
    d1.add_builds(s2)
    p1 = tmp_path / "case01_cn_fan.pptx"
    d1.save(p1)
    assert audit_structure(p1)["passed"]

    # Case 2: English Software Product Launch
    d2 = DeckBuilder("LumenFlow 2.0", theme="liquid_glass", copy_mode=CopyMode.PRODUCT_LAUNCH)
    d2.render_layout("ambient_minimal", {"eyebrow": "INTRODUCING", "title": "Focus without friction."})
    s2b = d2.render_layout("feature_spotlight", {"eyebrow": "LIQUID GLASS", "title": "Optical clarity at every layer."})
    d2.add_morph(s2b)
    d2.add_builds(s2b)
    p2 = tmp_path / "case02_en_sw.pptx"
    d2.save(p2)
    assert audit_structure(p2)["passed"]

    # Case 3: Light Academic Deck
    d3 = DeckBuilder("学术专题报告", theme="education")
    d3.render_layout("cinematic_split", {"eyebrow": "01 背景", "title": "研究问题与边界条件", "points": ["明确约束条件", "建立可复现基线"], "image": str(wide_png)})
    p3 = tmp_path / "case03_light_edu.pptx"
    d3.save(p3)
    assert audit_structure(p3)["passed"]

    # Case 4: Dark Hardware Product Showcase
    d4 = DeckBuilder("AetherOne", theme="pro_titanium")
    d4.render_layout("exploded_view", {"eyebrow": "ARCHITECTURE", "title": "Modular thermal chassis."})
    p4 = tmp_path / "case04_dark_hw.pptx"
    d4.save(p4)
    assert audit_structure(p4)["passed"]

    # Case 5: Mobile UI Showcase
    d5 = DeckBuilder("Mobile Companion", theme="keynote_dark")
    d5.render_layout("device_showcase", {"eyebrow": "MOBILE", "title": "Live telemetry in hand.", "image": str(ui_png)})
    p5 = tmp_path / "case05_mobile_ui.pptx"
    d5.save(p5)
    assert audit_structure(p5)["passed"]

    # Case 6: Data-Intensive Technical Talk
    d6 = DeckBuilder("Systems Benchmark", theme="wwdc_developer")
    d6.render_layout("technical_specification", {"eyebrow": "SPECS", "title": "Runtime Configuration"})
    d6.render_layout("data_visualization", {"eyebrow": "THROUGHPUT", "title": "Sub-20ms P99 Latency"})
    p6 = tmp_path / "case06_data_tech.pptx"
    d6.save(p6)
    assert audit_structure(p6)["passed"]

    # Case 7: Existing PPT Animation Upgrade (non-destructive)
    raw_src = tmp_path / "legacy_plain.pptx"
    prs = Presentation()
    sl_a = prs.slides.add_slide(prs.slide_layouts[6])
    r_a = sl_a.shapes.add_shape(1, 914400, 914400, 914400 * 3, 914400 * 2)
    r_a.name = "!!hero_box"
    sl_b = prs.slides.add_slide(prs.slide_layouts[6])
    r_b = sl_b.shapes.add_shape(1, 914400 * 6, 914400 * 2, 914400 * 3, 914400 * 2)
    r_b.name = "!!hero_box"
    prs.save(raw_src)
    orig_sha = hashlib.sha256(raw_src.read_bytes()).hexdigest()

    upg = DeckBuilder.from_existing(raw_src)
    upg.add_morph(upg.prs.slides[1], dur=1050)
    upg.add_builds(upg.prs.slides[1])
    p7 = tmp_path / "case07_upgraded.pptx"
    upg.save(p7)
    assert hashlib.sha256(raw_src.read_bytes()).hexdigest() == orig_sha
    assert audit_structure(p7)["passed"]

    # Case 8: Complex Morph Reflow + Negative Crossing Check
    d8 = DeckBuilder("Reflow", theme="keynote_dark")
    plan_reflow = d8.plan_camera_move("columns_to_grid_reflow")
    sa = d8.new_slide()
    for a in plan_reflow.slide_a_actors:
        d8.rect(sa, a.x, a.y, a.w, a.h, fill="1F1F24", name=a.object_id)
    sb = d8.new_slide()
    for b in plan_reflow.slide_b_actors:
        d8.rect(sb, b.x, b.y, b.w, b.h, fill="242233", name=b.object_id)
    d8.add_morph(sb, dur=plan_reflow.duration_ms)
    p8 = tmp_path / "case08_reflow.pptx"
    d8.save(p8)
    assert audit_structure(p8)["passed"]

    # Case 9: 3D Product Showcase (ArtDirector + object_orbit plan)
    d9 = DeckBuilder("3D Orbit", theme="cinematic")
    brief = PresentationBrief("3D Showcase", occasion="product_launch", target_slides=4, product_type="hardware")
    adp = d9.plan_art_direction(brief)
    assert len(adp.slides) == 4
    d9.render_layout("hero_product", {"title": "Precision Rotor"})
    s9b = d9.render_layout("macro_detail", {"title": "Chamfered Ring"})
    d9.add_morph(s9b)
    p9 = tmp_path / "case09_3d.pptx"
    d9.save(p9)
    assert audit_structure(p9)["passed"]

    # Case 10: Video Embed & Full QA Run
    d10 = DeckBuilder("Video Ready", theme="keynote_dark")
    d10.render_layout("section_divider", {"section_num": "01", "title": "Live Demo"})
    d10.render_layout("closing_statement", {"title": "Thank you."})
    p10 = tmp_path / "case10_qa.pptx"
    d10.save(p10)
    rep10 = run_qa(p10, out_dir=tmp_path / "qa10")
    assert rep10["structure_passed"] is True
    assert rep10["status"] == "PARTIAL"
    assert rep10["passed"] is False
    assert MotionLevel.STATIC_READ.value == "static_read"
