"""Official Demo 3: Chinese Academic & Engineering Defense (Light / Education Theme)."""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from PIL import Image, ImageDraw, ImageFont

from scripts import CopyMode, DeckBuilder, MotionIntensity, MotionLevel
from scripts.powerpoint_com import is_powerpoint_available, run_com_pipeline


def _font(size: int):
    for fp in ("C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/segoeui.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
        if Path(fp).is_file():
            try:
                return ImageFont.truetype(fp, size)
            except Exception:
                pass
    return ImageFont.load_default()


def _make_acoustic_curve_png(path: Path) -> Path:
    im = Image.new("RGB", (960, 720), (246, 245, 241))
    d = ImageDraw.Draw(im)
    f_md = _font(22)
    f_sm = _font(16)
    d.rounded_rectangle([32, 32, 928, 688], radius=24, fill=(255, 255, 255), outline=(216, 211, 200), width=2)
    d.text((64, 58), "声压级与温升权衡曲线（演示模拟数据）", fill=(24, 34, 48), font=f_md)
    # Axes
    d.line([110, 580, 860, 580], fill=(95, 108, 123), width=3)
    d.line([110, 140, 110, 580], fill=(95, 108, 123), width=3)
    # Baseline curve (steep noise rise)
    pts_base = [(130, 520), (280, 440), (450, 340), (630, 235), (830, 165)]
    d.line(pts_base, fill=(180, 185, 195), width=5)
    # Proposed curve (flat quiet envelope)
    pts_prop = [(130, 540), (280, 505), (450, 465), (630, 425), (830, 390)]
    d.line(pts_prop, fill=(27, 77, 137), width=7)
    for x, y in pts_prop:
        d.ellipse([x - 7, y - 7, x + 7, y + 7], fill=(27, 77, 137))
    d.text((610, 175), "传统开环调速", fill=(110, 118, 130), font=f_sm)
    d.text((590, 352), "声热协同闭环控制", fill=(27, 77, 137), font=f_sm)
    d.text((710, 600), "热负载功率", fill=(95, 108, 123), font=f_sm)
    im.save(path)
    return path


def build_demo3(out_dir: Path, *, use_com: bool = False) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    assets_dir = out_dir / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)
    curve_png = _make_acoustic_curve_png(assets_dir / "curve_demo.png")

    deck = DeckBuilder(
        "声热协同智能控制系统 · 学术答辩演示",
        theme="education",
        copy_mode=CopyMode.ACADEMIC_DEFENSE,
        motion_intensity=MotionIntensity.BALANCED,
        cache_dir=out_dir / ".cache",
    )
    th = deck.theme

    # Slide 1: Cover (introduces restrained !!acad_anchor pill linking softly to Slide 2)
    s1 = deck.render_layout(
        "ambient_minimal",
        {
            "eyebrow": "学术答辩演示模板 · EDUCATION THEME",
            "title": "面向桌面智能气流的自适应声热协同控制研究",
            "subtitle": "汇报人：示例答辩人  ·  指导方向：嵌入式实时控制与声学优化",
        },
        notes="【开场白】各位评委老师好，本次汇报聚焦桌面级主动散热中的噪声与温升协同控制问题。",
    )
    deck.rect(s1, 5.16, 5.35, 3.0, 0.56, fill=th.gradient("card_grad"), line=th.color("border"), radius=0.14, name="!!acad_anchor")
    deck.text(s1, 5.26, 5.48, 2.8, 0.30, "声热协同闭环控制 · 研究主线", size=12, bold=True, color=th.color("accent"), align="c")
    deck.add_builds(s1, level=MotionLevel.SUBTLE_ENTRANCE)

    # Slide 2: Problem Background (docks !!acad_anchor top-right & anchors !!curve_fig)
    s2 = deck.render_layout(
        "cinematic_split",
        {
            "eyebrow": "01 · 研究背景与问题定义",
            "title": "传统散热策略在静音与温控间难以兼顾",
            "points": [
                "固定占空比风扇在轻载时产生冗余风噪",
                "单环温度 PID 在突加负载时易发生转速过冲",
                "缺少声压级边界约束下的动态平滑调度",
            ],
            "image": str(curve_png),
            "image_name": "!!curve_fig",
        },
        notes="【问题痛点】结合右侧曲线说明传统开环及单环控制在声压级上的缺陷（曲线为演示模拟数据）。",
    )
    deck.rect(s2, 10.10, 0.72, 2.33, 0.46, fill=th.gradient("card_grad"), line=th.color("border"), radius=0.12, name="!!acad_anchor")
    deck.text(s2, 10.18, 0.82, 2.17, 0.28, "问题建模", size=11, bold=True, color=th.color("accent"), align="c")
    deck.add_morph(s2, dur=850)
    deck.add_builds(s2, level=MotionLevel.STANDARD_SWITCH)

    # Slide 3: Core Method Process Flow (keeps restrained !!acad_anchor & seeds !!ctrl_loop into architecture)
    s3 = deck.render_layout(
        "process_flow",
        {
            "eyebrow": "02 · 核心控制方法",
            "title": "四阶段声热协同闭环控制框架",
            "steps": [
                ("01", "多源感知", "同步采集温敏节点与声压采样"),
                ("02", "热阻估计", "在线更新瞬态热容与散热模型"),
                ("03", "最优调度", "求解低噪声平滑目标转速轨线"),
                ("04", "前馈抑制", "抑制 PWM 换相与叶片通过谐波"),
            ],
        },
        notes="[⏸ 翻下页停1秒 · 四阶段流程卡片平滑进入]",
    )
    deck.rect(s3, 10.10, 5.78, 2.33, 0.56, fill=th.gradient("card_grad"), line=th.color("border_highlight"), radius=0.12, name="!!ctrl_loop")
    deck.text(s3, 10.18, 5.92, 2.17, 0.30, "100 Hz 确定性闭环", size=11.5, bold=True, color=th.color("accent"), align="c")
    deck.add_morph(s3, dur=900)
    deck.add_builds(s3, level=MotionLevel.STANDARD_SWITCH)

    # Slide 4: System Architecture (enlarges !!ctrl_loop as MCU Core Controller!)
    s4 = deck.render_layout(
        "exploded_view",
        {
            "eyebrow": "03 · 系统软硬件架构",
            "title": "感知、决策与执行三层协同实现",
            "core_label": "MCU 核心控制器\n100 Hz 确定性闭环",
            "core_name": "!!ctrl_loop",
            "nodes": [
                ("传感采集层", "NTC 热敏阵列与数字麦克风前端"),
                ("实时控制核", "双核 MCU 定周期 100 Hz 闭环调度"),
                ("低噪驱动级", "正弦 FOC 驱动抑制电磁啸叫"),
                ("Web 可视化端", "局域网实时遥测与参数整定界面"),
            ],
        },
        notes="重点强调实时控制核与 Web 遥测端解耦设计，保证控制周期确定性。",
    )
    deck.add_morph(s4, dur=950)
    deck.add_builds(s4, level=MotionLevel.SPATIAL_REFLOW)

    # Slide 5: Technical Specification (Clean hairline layout + docked !!ctrl_loop reference badge)
    s5 = deck.render_layout(
        "technical_specification",
        {
            "eyebrow": "04 · 实验平台规格（演示参数）",
            "title": "测试环境与控制链路关键指标",
            "specs": [
                ("控制闭环周期", "10 ms (100 Hz)"),
                ("测量距离", "1.0 m 半消声箱"),
                ("采样率", "48 kHz / 24-bit"),
                ("通信协议", "WebSocket Telemetry"),
                ("调速分辨率", "0.1% Duty Step"),
                ("数据性质", "Demo Simulation Spec"),
            ],
        },
        notes="保持静止易读，留足评委阅读参数表的时间。",
    )
    deck.rect(s5, 10.10, 0.72, 2.33, 0.46, fill=th.gradient("card_grad"), line=th.color("border"), radius=0.12, name="!!ctrl_loop")
    deck.text(s5, 10.18, 0.82, 2.17, 0.28, "100 Hz 平台基准", size=11, bold=True, color=th.color("accent"), align="c")
    deck.add_morph(s5, dur=800)
    deck.add_builds(s5, level=MotionLevel.STATIC_READ)

    # Slide 6: Data Visualization (Explicit Demo Data badge + introduces !!exp_delta for Comparison/Giant Metric chain)
    s6 = deck.render_layout(
        "data_visualization",
        {
            "eyebrow": "05 · 实验对比结果（演示模拟数据）",
            "title": "满载工况下稳态噪声显著降低",
            "series": [
                ("开环定速基线", 38.2, "38.2 dBA"),
                ("传统温度 PID", 31.6, "31.6 dBA"),
                ("声热协同控制", 26.8, "26.8 dBA"),
            ],
            "insight_title": "实验结论摘要",
            "insight": "在同等温升约束下，通过平滑加速斜率与谐波抑制，稳态 A 计权声压级下降约 11.4 dBA。",
            "data_label": "注：以上数值仅作排版与图表功能演示（Demo Data）",
        },
    )
    deck.rect(s6, 10.10, 5.82, 2.33, 0.46, fill=th.gradient("card_grad"), line=th.color("border"), radius=0.12, name="!!ctrl_loop")
    deck.text(s6, 10.18, 5.92, 2.17, 0.28, "稳态测试对比", size=11, bold=True, color=th.color("fg_secondary"), align="c")
    deck.rect(s6, 7.65, 5.82, 2.20, 0.46, fill=th.gradient("card_hi_grad"), line=th.color("border_highlight"), radius=0.12, name="!!exp_delta")
    deck.text(s6, 7.75, 5.92, 2.00, 0.28, "稳态降噪 -11.4 dBA", size=11, bold=True, color=th.color("accent"), align="c")
    deck.add_morph(s6, dur=850)
    deck.add_builds(s6, level=MotionLevel.SUBTLE_ENTRANCE)

    # Slide 7: Product / Method Comparison (carries !!exp_delta neatly above highlighted column)
    s7 = deck.render_layout(
        "product_comparison",
        {
            "eyebrow": "06 · 消融实验对比",
            "title": "控制策略综合特性对照",
            "columns": [
                {"name": "开环定速", "rows": ["结构简单", "轻载噪声冗余", "无负载自适应"], "highlight": False},
                {"name": "单环 PID", "rows": ["控温准确", "突发负载易过冲", "无声学约束"], "highlight": False},
                {"name": "本方案（协同）", "rows": ["声热联合约束", "平滑斜率无过冲", "支持远程遥测"], "highlight": True},
            ],
        },
    )
    deck.rect(s7, 8.95, 5.78, 3.45, 0.56, fill=th.gradient("card_hi_grad"), line=th.color("border_highlight"), radius=0.14, name="!!exp_delta")
    deck.text(s7, 9.05, 5.92, 3.25, 0.30, "最优方案 · 降噪 -11.4 dBA", size=12, bold=True, color=th.color("accent"), align="c")
    deck.add_morph(s7, dur=900)
    deck.add_builds(s7, level=MotionLevel.STANDARD_SWITCH)

    # Slide 8: Giant Metric (!!exp_delta expands centrally to highlight key quantitative conclusion!)
    s8 = deck.render_layout(
        "giant_metric",
        {
            "eyebrow": "核心定量结果（演示模拟数据）",
            "metric": "-11.4 dBA",
            "unit": "对比开环定速基线的稳态降噪幅度",
            "title": "在满足温控边界的前提下实现明显静音改善",
            "subtitle": "演示数据仅用于展示学术答辩中的大数字结论页排版。",
        },
    )
    deck.rect(s8, 4.95, 5.65, 3.43, 0.62, fill=th.gradient("card_hi_grad"), line=th.color("border_highlight"), radius=0.16, name="!!exp_delta")
    deck.text(s8, 5.05, 5.80, 3.23, 0.34, "稳态降噪结论 · -11.4 dBA", size=13, bold=True, color=th.color("accent"), align="c")
    deck.add_morph(s8, dur=900)
    deck.add_builds(s8, level=MotionLevel.FOCAL_REVEAL)

    # Slide 9: Timeline (carries !!exp_delta result anchor to milestone planning)
    s9 = deck.render_layout(
        "timeline",
        {
            "eyebrow": "07 · 研究进度与后续工作",
            "title": "项目里程碑与下一阶段规划",
            "milestones": [
                ("阶段 01", "建模仿真", "建立声热耦合简化状态空间模型"),
                ("阶段 02", "样机验证", "完成嵌入式闭环固件与风道测试"),
                ("阶段 03", "多工况校准", "扩展多环境温度标定数据集"),
                ("阶段 04", "工程开源", "整理硬件图纸与控制代码发布"),
            ],
        },
    )
    deck.rect(s9, 9.95, 0.72, 2.48, 0.46, fill=th.gradient("card_hi_grad"), line=th.color("border_highlight"), radius=0.12, name="!!exp_delta")
    deck.text(s9, 10.03, 0.82, 2.32, 0.28, "验证成果：-11.4 dBA", size=11, bold=True, color=th.color("accent"), align="c")
    deck.add_morph(s9, dur=850)
    deck.add_builds(s9, level=MotionLevel.STANDARD_SWITCH)

    # Slide 10: Closing (settles !!exp_delta cleanly as compact badge)
    s10 = deck.render_layout(
        "closing_statement",
        {
            "eyebrow": "THANK YOU · Q&A",
            "title": "敬请各位专家批评指正",
            "subtitle": "apple-keynote-ppt v2.3.0 · 学术答辩浅色主题示例",
        },
    )
    deck.rect(s10, 5.36, 5.45, 2.60, 0.48, fill=th.gradient("card_hi_grad"), line=th.color("border_highlight"), radius=0.14, name="!!exp_delta")
    deck.text(s10, 5.46, 5.56, 2.40, 0.28, "感谢聆听 · -11.4 dBA 闭环验证", size=11, bold=True, color=th.color("accent"), align="c")
    deck.add_morph(s10, dur=800)
    deck.add_builds(s10, level=MotionLevel.SUBTLE_ENTRANCE)

    final_pptx = out_dir / "academic_defense.pptx"
    deck.save(final_pptx)

    if use_com and is_powerpoint_available():
        run_com_pipeline(
            final_pptx,
            export_png_dir=out_dir / "slides_png",
            png_width=1600,
            png_height=900,
            export_mp4_path=out_dir / "thermal_defense_preview.mp4",
            default_slide_duration=2.4,
            mp4_resolution=720,
            mp4_fps=30,
            use_timings=True,
        )
    return final_pptx


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--out-dir", type=Path, default=Path(__file__).resolve().parent / "output")
    ap.add_argument("--with-com", action="store_true")
    args = ap.parse_args()
    out = build_demo3(args.out_dir, use_com=args.with_com)
    print("Built Demo 3 ->", out)


if __name__ == "__main__":
    main()
