"""FOLIO regression tests: layout parity, pure-text craft, zero fades, picture runs & mixed boundaries."""

from __future__ import annotations

import re

import pytest
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt

from scripts import DeckBuilder, PresentationBrief, SlideInput
from scripts.audit_structure import audit_structure
from scripts.audit_visual import audit_visual
from scripts.choreography_engine import list_transitions
from scripts.morph_engine import inspect_transition
from scripts.qa_runner import run_qa
from scripts.replica_sync import inspect_replicas, sync_replicas

_STRUCT_FAMILY = {
    "split_feature": "left_right_split",
    "metric_callout": "left_right_split",
    "table_split": "left_right_split",
    "parallel_columns": "horizontal_columns",
    "contrast_pair": "horizontal_columns",
    "split_columns": "horizontal_columns",
    "column_trio": "horizontal_columns",
    "ordered_steps": "horizontal_columns",
    "numbered_steps": "horizontal_columns",
    "metric_compare": "horizontal_columns",
    "step_grid": "grid_matrix",
    "summary_grid": "grid_matrix",
    "stacked_copy": "vertical_stack",
    "technical_specification": "vertical_stack",
    "table_focus": "vertical_stack",
    "metric_strip": "vertical_stack",
    "hero_cover": "editorial_hero",
    "centered_title": "editorial_hero",
    "centered_close": "editorial_hero",
    "giant_metric": "editorial_hero",
    "editorial_statement": "editorial_hero",
}


def _synthetic_12_slide_brief_pages() -> list[SlideInput]:
    """Domain-neutral 12-slide pure-text deck exercising all FOLIO structural shapes."""
    return [
        SlideInput(
            title="边缘缓存试点",
            points=["接入", "回填", "校验"],
        ),
        SlideInput(
            title="冷启动为何拖慢体验",
            summary="高峰期请求集中落到源站，页面首字节延迟明显上升。",
            points=["网关连接复用不足", "热点索引分散在多个节点", "回源超时缺少分级降级"],
        ),
        SlideInput(
            title="延迟到底差在哪里",
            points=["冷缓存请求平均等待 12 秒", "热缓存命中响应只需 30 毫秒"],
        ),
        SlideInput(
            title="12 秒",
            summary="峰值时段用户需要多等一个完整的交互周期，远高于可接受上限。",
        ),
        SlideInput(
            title="首批试点的三个入口",
            points=["东区网关", "西区网关", "内部调试台"],
        ),
        SlideInput(
            title="两种扩容路径对比",
            points=[
                "增加源站实例：硬件投入高，且长尾延迟仍受跨区带宽限制。",
                "前置边缘缓存：改动集中在入口节点，可快速验证命中率收益。",
            ],
        ),
        SlideInput(
            title="三步完成灰度切换",
            points=[
                "第一步预热热点键并校验一致性摘要",
                "第二步切入百分之十只读流量观察延迟",
                "第三步确认错误率归零后逐步放大权重",
            ],
        ),
        SlideInput(
            title="回执需要记录什么",
            specs=[
                ("节点编号", "记录命中或回源的具体边缘节点"),
                ("缓存版本", "关联本次发布的配置快照标识"),
                ("耗时分解", "区分队列等待与上游传输时间"),
            ],
        ),
        SlideInput(
            title="灰度前后延迟对比",
            metrics=["12 秒", "4 秒"],
            points=["试点前高峰均值", "试点后高峰均值"],
        ),
        SlideInput(
            title="4 秒仍然太长",
            summary="虽然相比试点前缩短了三分之二，但在弱网环境下用户依然能感知明显停顿。下一步需要消除串行鉴权带来的额外往返，并把预取时机提前到页面路由解析阶段。",
        ),
        SlideInput(
            title="下一阶段验证清单",
            points=["完成跨区节点热备切换", "补充弱网重传退避测试", "收敛慢查询告警阈值"],
        ),
        SlideInput(
            title="让每次访问更顺畅",
        ),
    ]


@pytest.mark.parametrize(
    "tag,opts",
    [
        ("default", {}),
        ("report", dict(product_type="research", occasion="technical_talk")),
        ("defense", dict(occasion="academic_defense")),
    ],
)
def test_pure_text_12_slide_parity_hierarchy_and_zero_fades(tmp_path, tag, opts):
    pages = _synthetic_12_slide_brief_pages()
    brief = PresentationBrief(
        "边缘缓存试点",
        slides_input=pages,
        target_slides=len(pages),
        duration_min=4,
        allow_bridge_slides=False,
        **opts,
    )
    deck = DeckBuilder.from_brief(brief, auto_advance=False, cache_dir=tmp_path / f".cache_{tag}")
    out = tmp_path / f"{tag}.pptx"
    deck.save(out)
    plan = deck.direction_plan.to_dict()
    audit = audit_structure(out)
    prs = Presentation(str(out))

    # 1. Zero fades and zero hard cuts across all three general entries
    assert audit["transition_mix"]["fade_targets"] == [], f"{tag} had fades: {audit['transition_mix']}"
    assert audit["errors"] == 0, f"{tag} errors: {audit['findings']}"
    bad_codes = {"DECOR_ONLY_MORPH", "DUPLICATE_MORPH_NAME", "MORPH_IMAGE_ASSET_SWAP", "TEXT_ONLY_MORPH_OVER_IMAGE_CHANGE"}
    found_bad = [f for f in audit["findings"] if f["code"] in bad_codes]
    assert not found_bad, f"{tag} bad findings: {found_bad}"

    # 2. Planned selected == rendered_layout on every unlocked slide
    mismatches = []
    for i, sl in enumerate(plan["slides"], 1):
        chosen = next((c["render_path"] for c in sl.get("layout_candidates", []) if c.get("selected")), None)
        if chosen and chosen != sl["rendered_layout"]:
            mismatches.append((i, chosen, sl["rendered_layout"]))
    assert not mismatches, f"{tag} selected!=rendered: {mismatches}"

    # 3. Structural family anti-repetition (max consecutive identical family <= 2)
    families = [_STRUCT_FAMILY.get(r, r) for r in plan["rendered_layouts"]]
    run = 1
    max_run = 1
    for prev, cur in zip(families, families[1:]):
        run = run + 1 if cur == prev else 1
        max_run = max(max_run, run)
    assert max_run <= 2, f"{tag} structural monotony {max_run}: {list(zip(plan['rendered_layouts'], families))}"
    assert max(
        sum(1 for x in plan["rendered_layouts"][i:i + 3] if x == "split_feature")
        for i in range(len(plan["rendered_layouts"]) - 2)
    ) < 3, f"{tag} had 3 consecutive split_feature: {plan['rendered_layouts']}"

    # 4. Typography craft assertions on visible shapes of each slide
    def _visible_texts(slide_idx: int) -> list[str]:
        sl = prs.slides[slide_idx]
        sw, sh = prs.slide_width, prs.slide_height
        return [
            sh_.text.strip()
            for sh_ in sl.shapes
            if sh_.has_text_frame
            and sh_.text.strip()
            and sh_.left + sh_.width > 0
            and sh_.left < sw
            and sh_.top + sh_.height > 0
            and sh_.top < sh
        ]

    # S01 cover: no spoiler "→" arrow chip and balanced x-span
    s1_texts = _visible_texts(0)
    assert not any(t.startswith("→") for t in s1_texts), f"{tag} S01 spoiler arrow: {s1_texts}"
    s1_boxes = [
        (sh_.left.inches, sh_.left.inches + sh_.width.inches)
        for sh_ in prs.slides[0].shapes
        if sh_.has_text_frame and sh_.text.strip() and sh_.left >= 0 and sh_.left < prs.slide_width
    ]
    assert max(x1 for _, x1 in s1_boxes) > prs.slide_width.inches * 0.65, f"{tag} S01 corner crowded: {s1_boxes}"

    # S04 numeric-hero title renders as giant_metric
    assert plan["rendered_layouts"][3] == "giant_metric", f"{tag} S04 layout: {plan['rendered_layouts'][3]}"

    # S05 unordered parallel items: NO fake "01"/"02"/"03" badges
    s5_texts = _visible_texts(4)
    assert not any(re.fullmatch(r"0?[1-4]", t) for t in s5_texts), f"{tag} S05 fake numbers: {s5_texts}"
    assert plan["rendered_layouts"][4] == "parallel_columns", f"{tag} S05 layout: {plan['rendered_layouts'][4]}"

    # S07 ordered steps starting with "第一步" must NOT have duplicate "01" prefix
    s7_texts = _visible_texts(6)
    assert not any(re.fullmatch(r"0[1-3]", t) for t in s7_texts), f"{tag} S07 duplicate badge: {s7_texts}"
    assert plan["rendered_layouts"][6] == "ordered_steps", f"{tag} S07 layout: {plan['rendered_layouts'][6]}"

    # S09 metric_compare pairs each point directly beneath its matching metric column
    assert plan["rendered_layouts"][8] == "metric_compare", f"{tag} S09 layout: {plan['rendered_layouts'][8]}"
    s9_map = {
        sh_.text.strip(): sh_.left.inches
        for sh_ in prs.slides[8].shapes
        if sh_.has_text_frame and sh_.text.strip() and sh_.left >= 0 and sh_.left < prs.slide_width
    }
    assert abs(s9_map["12 秒"] - s9_map["试点前高峰均值"]) < 0.15
    assert abs(s9_map["4 秒"] - s9_map["试点后高峰均值"]) < 0.15

    # Zero stray !!anchor_rule_* shapes
    all_anchor_rules = [
        sh_.name for sl in prs.slides for sh_ in sl.shapes if sh_.name.startswith("!!anchor_rule_")
    ]
    assert not all_anchor_rules, f"{tag} stray anchor rules: {all_anchor_rules}"


def test_multiline_title_closing_zero_fade(tmp_path):
    pages = [
        SlideInput("阶段回顾", summary="本季度完成三项核心模块改造，稳定性达标。"),
        SlideInput("下一阶段", points=["扩展观测指标", "收敛告警规则", "推进自动化演练"]),
        SlideInput("保持简单\n让系统更可靠"),
    ]
    brief = PresentationBrief("回顾", slides_input=pages, allow_bridge_slides=False)
    deck = DeckBuilder.from_brief(brief, cache_dir=tmp_path / ".cache")
    out = tmp_path / "multiline.pptx"
    deck.save(out)
    audit = audit_structure(out)
    assert audit["transition_mix"]["fade_targets"] == []
    assert audit["errors"] == 0


@pytest.mark.parametrize("seq", ["AA", "AAB", "BAA", "BAAB", "ABA", "ABB", "ABBA"])
def test_picture_sequences_zero_fades_and_clean_identity(tmp_path, seq):
    img_a = tmp_path / "a.png"
    img_b = tmp_path / "b.png"
    Image.new("RGB", (640, 400), (40, 90, 160)).save(img_a)
    Image.new("RGB", (640, 400), (190, 75, 45)).save(img_b)
    pages = [
        SlideInput(title=f"View {i}", points=["Sample caption line"], assets=[str(img_a if ch == "A" else img_b)])
        for i, ch in enumerate(seq, 1)
    ]
    brief = PresentationBrief(
        "Sequence",
        product_type="hybrid",
        occasion="technical_talk",
        slides_input=pages,
        allow_bridge_slides=False,
    )
    deck = DeckBuilder.from_brief(brief, cache_dir=tmp_path / f".cache_{seq}")
    out = tmp_path / f"{seq}.pptx"
    deck.save(out)
    audit = audit_structure(out)
    assert audit["transition_mix"]["fade_targets"] == [], f"{seq} fades: {audit['transition_mix']}"
    bad_codes = {"MORPH_IMAGE_ASSET_SWAP", "TEXT_ONLY_MORPH_OVER_IMAGE_CHANGE", "DUPLICATE_MORPH_NAME"}
    bad = [f for f in audit["findings"] if f["code"] in bad_codes]
    assert not bad, f"{seq} bad findings: {bad}"
    assert audit["errors"] == 0


def test_one_side_photo_to_text_and_native_table_zero_fades(tmp_path):
    img = tmp_path / "photo.png"
    Image.new("RGB", (640, 400), (35, 110, 90)).save(img)
    table_rows = [["Item", "Before", "After"], ["Latency", "12 s", "4 s"], ["Error", "1.2%", "0.1%"]]
    pages = [
        SlideInput(title="Overview Photo", points=["System topology"], assets=[str(img)]),
        SlideInput(title="Key Takeaway", summary="Caching cut peak tail latency without changing client contracts."),
        SlideInput(title="Detail Photo", points=["Edge gateway rack"], assets=[str(img)]),
        SlideInput(title="Metrics Table", table=table_rows),
        SlideInput(title="Closing Photo", points=["Verified rollout"], assets=[str(img)]),
    ]
    brief = PresentationBrief("Mixed", slides_input=pages, allow_bridge_slides=False)
    deck = DeckBuilder.from_brief(brief, cache_dir=tmp_path / ".cache")
    out = tmp_path / "mixed.pptx"
    deck.save(out)
    audit = audit_structure(out)
    assert audit["transition_mix"]["fade_targets"] == [], audit["transition_mix"]
    bad_codes = {"MORPH_IMAGE_ASSET_SWAP", "TEXT_ONLY_MORPH_OVER_IMAGE_CHANGE", "DUPLICATE_MORPH_NAME"}
    assert not [f for f in audit["findings"] if f["code"] in bad_codes]
    assert audit["errors"] == 0
    # Native table must stay intact & editable verbatim
    prs = Presentation(str(out))
    tables = [sh.table for sh in prs.slides[3].shapes if sh.has_table]
    assert len(tables) == 1
    got = [[cell.text for cell in row.cells] for row in tables[0].rows]
    assert got == table_rows


def test_visual_balance_detects_corner_crowding_and_accepts_centered_statement(tmp_path):
    slides_dir = tmp_path / "pngs"
    slides_dir.mkdir()
    # Slide 1: corner-crowded pure-text slide
    p1 = Presentation()
    p1.slide_width = Inches(13.333)
    p1.slide_height = Inches(7.5)
    s1 = p1.slides.add_slide(p1.slide_layouts[6])
    tb1 = s1.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(3.2), Inches(1.0))
    tb1.text_frame.paragraphs[0].text = "Corner Title"
    tb1.text_frame.paragraphs[0].font.size = Pt(28)
    tb2 = s1.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(3.0), Inches(1.2))
    tb2.text_frame.paragraphs[0].text = "Small bullet"
    tb2.text_frame.paragraphs[0].font.size = Pt(18)
    pptx_crowded = tmp_path / "crowded.pptx"
    p1.save(pptx_crowded)
    Image.new("RGB", (1280, 720), "white").save(slides_dir / "s01.png")
    res_crowded = audit_visual(pptx_crowded, png_dir=slides_dir)
    assert any(f["code"] == "TEXT_CORNER_CROWDING" for f in res_crowded["findings"])
    assert "text_balance" in res_crowded

    # Slide 2: intentional centered statement should NOT trigger TEXT_CORNER_CROWDING
    slides_dir2 = tmp_path / "pngs2"
    slides_dir2.mkdir()
    p2 = Presentation()
    p2.slide_width = Inches(13.333)
    p2.slide_height = Inches(7.5)
    s2 = p2.slides.add_slide(p2.slide_layouts[6])
    tb_c = s2.shapes.add_textbox(Inches(1.5), Inches(2.6), Inches(10.333), Inches(1.8))
    tb_c.text_frame.paragraphs[0].text = "Simple statement"
    tb_c.text_frame.paragraphs[0].font.size = Pt(48)
    pptx_center = tmp_path / "center.pptx"
    p2.save(pptx_center)
    Image.new("RGB", (1280, 720), "white").save(slides_dir2 / "s01.png")
    res_center = audit_visual(pptx_center, png_dir=slides_dir2)
    assert not any(f["code"] == "TEXT_CORNER_CROWDING" for f in res_center["findings"])
    assert any(f["code"] == "NEAR_BLANK_SLIDE" for f in res_center["findings"])


def test_negative_controls_and_feature_freeze(tmp_path):
    assert len(list_transitions()) == 36
    pages = [
        SlideInput("Cover", summary="Intro"),
        SlideInput("Static Stop", points=["Hold still"], must_be_static=True),
        SlideInput("Metric", metrics=["42 ms"], content_kind="metric"),
        SlideInput("End"),
    ]
    # reduced_motion -> 0 morphs
    d_rm = DeckBuilder.from_brief(
        PresentationBrief("RM", slides_input=pages, reduced_motion=True, allow_bridge_slides=False),
        cache_dir=tmp_path / ".rm",
    )
    f_rm = tmp_path / "rm.pptx"
    d_rm.save(f_rm)
    assert audit_structure(f_rm)["transition_mix"]["morph_count"] == 0

    # must_be_static honored on Slide 2
    d_st = DeckBuilder.from_brief(
        PresentationBrief("ST", slides_input=pages, allow_bridge_slides=False),
        cache_dir=tmp_path / ".st",
    )
    f_st = tmp_path / "st.pptx"
    d_st.save(f_st)
    assert not inspect_transition(Presentation(str(f_st)).slides[1]).is_morph
    assert d_st.direction_plan.slides[2].layout == "giant_metric"


def test_folio_edit_once_idempotence_and_conflict(tmp_path):
    pages = [
        SlideInput("Intro", points=["Peak latency target is 1.25 s under load."]),
        SlideInput("Latency Check", metrics=["1.25 s"], points=["Measured during rollout."]),
        SlideInput("Done"),
    ]
    brief = PresentationBrief("Sync", slides_input=pages, allow_bridge_slides=False)
    deck = DeckBuilder.from_brief(brief, cache_dir=tmp_path / ".sync")
    orig = tmp_path / "orig.pptx"
    deck.save(orig)
    orig_bytes = orig.read_bytes()

    edited = tmp_path / "edited.pptx"
    prs = Presentation(str(orig))
    for sh in prs.slides[1].shapes:
        if sh.has_text_frame and sh.text.strip() == "1.25 s":
            sh.text_frame.paragraphs[0].runs[0].text = "1.45 s"
            break
    prs.save(str(edited))

    qa1 = run_qa(edited, out_dir=tmp_path / "qa1", auto_fix=True)
    assert qa1["autofix_rounds"] == 1
    fixed = Presentation(qa1["audited_pptx"])
    assert "1.45 s" in [sh.text.strip() for sh in fixed.slides[0].shapes if sh.has_text_frame]

    qa2 = run_qa(qa1["audited_pptx"], out_dir=tmp_path / "qa2", auto_fix=True)
    assert qa2["autofix_rounds"] == 0
    assert orig.read_bytes() == orig_bytes

    conflict = tmp_path / "conflict.pptx"
    pc = Presentation(qa1["audited_pptx"])
    for sh in pc.slides[0].shapes:
        if sh.has_text_frame and sh.text.strip() == "1.45 s":
            sh.text_frame.paragraphs[0].runs[0].text = "manual 9.99 s"
            break
    pc.save(str(conflict))
    assert any(f["code"] == "REPLICA_MANUALLY_EDITED" for f in inspect_replicas(Presentation(str(conflict)))["findings"])
    pc2 = Presentation(str(conflict))
    sync_replicas(pc2)
    assert any(sh.has_text_frame and sh.text.strip() == "manual 9.99 s" for sh in pc2.slides[0].shapes)


def test_phase_labels_and_dense_step_fallback(tmp_path):
    from scripts.layout_candidates import parse_ordered_steps

    parsed = parse_ordered_steps(["第一阶段预热", "第二阶段交付"])
    assert parsed == [("第一阶段", "预热"), ("第二阶段", "交付")]
    summary = "说明" * 100
    pages = [SlideInput("Start"), SlideInput("Plan", summary=summary, points=["第一步准备", "第二步执行"]), SlideInput("End")]
    deck = DeckBuilder.from_brief(PresentationBrief("Phases", slides_input=pages), cache_dir=tmp_path)
    assert any(s.has_text_frame and summary in s.text for s in deck.prs.slides[1].shapes)


def test_captions_follow_quantities_or_stay_unpaired():
    from scripts.directed_slides import _paired_captions

    metrics = ["10 ms", "20 ms"]
    assert _paired_captions(metrics, ["Slow 20 ms", "Fast 10 ms"], 5) == ["Fast 10 ms", "Slow 20 ms"]
    assert _paired_captions(metrics, ["Slow 120 ms", "Fast 10 ms"], 5) is None
    assert _paired_captions(metrics, ["10 ms to 20 ms", "Fast 10 ms"], 5) is None


def test_embedded_hero_no_duplicate_badge_or_next_heading(tmp_path):
    pages = [
        SlideInput("Start", points=["The delay is 28 ms", "Check the response"]),
        SlideInput("28 ms", summary="Observed during calibration."),
        SlideInput("Trial", metrics=["14 ms", "42 ms"], points=["Median", "Peak"]),
        SlideInput("42 ms is too slow", summary="Roll back the last change and retry the same test."),
        SlideInput("Recheck", points=["Warm up", "Repeat", "Inspect results"]),
        SlideInput("Finish"),
    ]
    deck = DeckBuilder.from_brief(PresentationBrief("Figures", slides_input=pages), cache_dir=tmp_path)
    dst = tmp_path / "figures.pptx"
    deck.save(dst)
    prs = Presentation(dst)
    for i, token, forbidden in [(0, "28 ms", set()), (3, "42 ms", {"Recheck"})]:
        visible_texts = [
            s.text for s in prs.slides[i].shapes if s.has_text_frame
            and s.left + s.width > 0 and s.top + s.height > 0
            and s.left < prs.slide_width and s.top < prs.slide_height
        ]
        # MOTIF splits single-line edge quantities inline (no duplicate corner badge!),
        # so the token must appear at most once across all visible shapes on the slide.
        assert sum(t.count(token) for t in visible_texts) == 1
        assert not set(visible_texts).intersection(forbidden)
    assert any("The delay is" in s.text for s in prs.slides[0].shapes if s.has_text_frame)
    assert audit_structure(dst)["transition_mix"]["morph_count"] == 5
    assert audit_structure(dst)["warnings"] == 0
