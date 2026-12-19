"""Synthetic generalization test for report choreography and combined edit-once sync."""

from __future__ import annotations

from pptx import Presentation

from scripts import DeckBuilder, PresentationBrief, SlideInput
from scripts.audit_structure import audit_structure
from scripts.qa_runner import run_qa
from scripts.relay_qa import check_live_deck_click_discipline


def _unfamiliar_microgrid_brief():
    return PresentationBrief(
        "Campus Microgrid Upgrade Plan",
        occasion="technical_talk",
        product_type="research",
        allow_bridge_slides=False,
        duration_min=2.0,
        language="zh",
        slides_input=[
            SlideInput("园区微电网改造方案", summary="整合光伏、储能与负荷预测，实现峰谷平滑与应急供电切换。"),
            SlideInput(
                "现有设施基线",
                specs=[
                    ("屋顶光伏", "装机容量 1.2 MWp，年发电约 135 万千瓦时"),
                    ("储能柜", "磷酸铁锂电池 2 MWh，支持并离网切换"),
                    ("监控网关", "采集电表与逆变器数据，周期 5 秒"),
                ],
            ),
            SlideInput(
                "调度策略与功率分配",
                points=[
                    "谷段充电\u3000夜间按 25% 功率补电，避免与空调尖峰叠加。",
                    "平段跟随\u3000依据光伏预测曲线以 55% 裕度动态调节。",
                    "峰段放电\u3000在电价峰值时段以 90% 额定功率削峰填谷。",
                ],
            ),
            SlideInput("三档功率分配", series=[("谷段", 25), ("平段", 55), ("峰段", 90)], unit="%"),
            SlideInput(
                "通信与安全双链路",
                points=[
                    "光纤主环网\u3000承担功率指令与保护跳闸信号，时延低于 10 毫秒。",
                    "无线备用通道\u3000用于状态遥测与断线告警，防止单点故障。",
                ],
            ),
            SlideInput(
                "联调实施四步",
                points=[
                    "① 单机核验\u3000检查保护定值与通信点表。",
                    "② 空载切换\u3000验证并网与离网母线电压稳定。",
                    "③ 带载阶跃\u3000按既定功率档位记录恢复时间。",
                    "④ 长期试运\u3000连续监测温升、损耗与告警日志。",
                ],
            ),
            SlideInput("下一步验收安排", summary="完成上述四步后提交并网检测报告，并归档全部参数与告警记录。"),
        ],
    )


def test_unfamiliar_report_has_varied_choreography_and_data_relay(tmp_path):
    brief = _unfamiliar_microgrid_brief()
    deck = DeckBuilder.from_brief(brief, cache_dir=tmp_path)
    out = tmp_path / "microgrid.pptx"
    deck.save(out)

    plan = deck.direction_plan
    assert check_live_deck_click_discipline(out)["passed"]
    t1 = audit_structure(out)
    assert t1["errors"] == 0

    # Diverse rendered layouts including structured columns, grid, and chart
    assert "column_trio" in plan.rendered_layouts
    assert "split_columns" in plan.rendered_layouts
    assert "step_grid" in plan.rendered_layouts
    assert "chart_bars" in plan.rendered_layouts

    # Data-to-chart transition triggered from S03 values -> S04 chart
    assert plan.storyboard[2].recommended_transition == "number_to_chart"
    # No 3 consecutive identical transitions
    actions = [b.recommended_transition for b in plan.storyboard]
    for i in range(len(actions) - 2):
        assert not (actions[i] == actions[i + 1] == actions[i + 2]), f"Repeated 3x: {actions}"
    assert len(set(actions)) >= 4

    # Edit-once roundtrip on the new choreography: edit chart value 55% -> 75%
    prs = Presentation(str(out))
    s4 = prs.slides[3]
    val_mid = next(s for s in s4.shapes if s.has_text_frame and s.text.strip() == "55 %")
    val_mid.text_frame.paragraphs[0].runs[0].text = "75 %"
    edited = tmp_path / "microgrid_edited.pptx"
    prs.save(str(edited))

    qa1 = run_qa(edited, out_dir=tmp_path / "qa1", auto_fix=True)
    assert qa1["autofix_rounds"] == 1
    fixed = Presentation(qa1["audited_pptx"])
    # Both Slide 3 preview chip AND Slide 4 bar width updated proportionally!
    s3_chip = next(s for s in fixed.slides[2].shapes if s.name == val_mid.name)
    assert s3_chip.text.strip() == "75 %"
    bar_mid = next(s for s in fixed.slides[3].shapes if s.name == "!!bar_4_1")
    bar_max = next(s for s in fixed.slides[3].shapes if s.name == "!!bar_4_2")
    assert abs((bar_mid.width / bar_max.width) - (75 / 90)) < 0.02

    # Second run is strictly zero changes
    qa2 = run_qa(qa1["audited_pptx"], out_dir=tmp_path / "qa2", auto_fix=True)
    assert qa2["autofix_rounds"] == 0 and qa2["autofixes_applied"] == []


def test_unfamiliar_report_reduced_motion_has_zero_morphs(tmp_path):
    brief = _unfamiliar_microgrid_brief()
    brief.reduced_motion = True
    deck = DeckBuilder.from_brief(brief, cache_dir=tmp_path)
    assert all(b.transition_kind != "morph" for b in deck.direction_plan.storyboard)


def test_dense_table_sweeps_labels_clear_of_descriptions(tmp_path):
    brief = PresentationBrief(
        "Factory", product_type="research", slides_input=[
            SlideInput("Overview", summary="Test station"),
            SlideInput("Sensors", summary="Inputs and units",
                       specs=[(f"Input {i}", f"Channel {i}") for i in range(6)]),
            SlideInput("Control", points=["Sample all inputs at the beginning of each control cycle.",
                                          "Check ranges", "Report state"]),
            SlideInput("Summary", summary="Ready"),
        ],
    )
    deck = DeckBuilder.from_brief(brief, cache_dir=tmp_path)
    out = tmp_path / "dense.pptx"
    deck.save(out)
    prs = Presentation(out)
    cover = {s.text: s for s in prs.slides[0].shapes if s.has_text_frame}
    assert cover["Sensors"].top < prs.slide_height / 3
    for i in range(6):
        label = cover[f"Input {i}"]
        assert label.left + label.width < 0
        assert f"Channel {i}" not in cover
    incoming = next(s for s in prs.slides[1].shapes if s.has_text_frame and s.text == "Control")
    assert incoming.top + incoming.height < 0
    assert not audit_structure(out)["warnings"]
