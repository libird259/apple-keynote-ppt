# Apple Keynote PPT (`apple-keynote-ppt`)

简体中文 | [English](./README.en.md)

[![Release](https://img.shields.io/github/v/release/libird259/apple-keynote-ppt?color=2997FF&label=Release)](https://github.com/libird259/apple-keynote-ppt/releases/latest)
[![CI](https://github.com/libird259/apple-keynote-ppt/actions/workflows/ci.yml/badge.svg)](https://github.com/libird259/apple-keynote-ppt/actions/workflows/ci.yml)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-30D158)](./LICENSE)

一套兼容 **OpenAI Codex**、**Claude Code** 与 **Google Antigravity** 的 Agent Skill。通过 Python OOXML 引擎、`ArtDirector` 视觉导演、空间 Morph 编舞与三层自动质检，生成**真正可编辑、无中文重影、经过 PowerPoint 实渲验收**的演示文稿（`.pptx`）。

![Apple Keynote PPT 实渲作品横幅](./docs/previews/banner.png)

## 动态转场效果预览

以下动画截取自本仓库 **Demo 1** 经 **Microsoft PowerPoint COM** 实际导出的 30fps 视频（包含 Blender 3D 工作室渲染图与原生 `.glb` 3D 模型跨页旋转 Morph）：

![PowerPoint 实渲动态转场预览](./docs/previews/motion_preview.gif)

---

## 核心能力

- **视觉导演与 20 种专业版式（`scripts/art_director.py`, `scripts/layout_catalog.py`）**：制作前先基于演讲场合、时长、受众与目标页数规划色彩、字体与版式节奏，拒绝所有内容机械套圆角卡片；覆盖 `hero_product`、`macro_detail`、`giant_typography`、`giant_metric`、`exploded_view`、`cinematic_split`、`before_after`、`full_bleed`、`bento_grid`、`ambient_minimal`、`product_comparison`、`technical_specification`、`timeline`、`feature_spotlight`、`device_showcase`、`gallery`、`process_flow`、`data_visualization`、`closing_statement`、`section_divider`。
- **空间镜头与跨页对象管理（`scripts/camera_engine.py`, `scripts/morph_engine.py`）**：升级 7 大空间 Morph 编舞并新增 15 种空间镜头语言（`camera_push_in`、`camera_pull_out`、`parallax`、`match_cut`、`mask_reveal`、`continuous_canvas`、`focus_shift`、`object_orbit`、`depth_transition`、`product_assembly`、`product_disassembly`、`device_screen_zoom`、`seamless_gallery`、`layered_reveal`、`cinematic_typography`）。
- **智能文字防重影与幂等动画（`scripts/morph_engine.py`, `scripts/animation_engine.py`）**：`SmartTextMatcher` 自动识别跨页标题是否一致，避免不同中文标题在 Morph 时产生笔画重影；`<p:timing>` 生成记录于标准 `<p:extLst>` 清单，支持 `replace`、`merge`、`preserve` 与 `clear_generated_animations`，不破坏原文件已有动画。
- **高级材质与多主题系统（`scripts/material_engine.py`, `scripts/theme_engine.py`）**：提供 8 套内置主题、自定义 JSON 主题注册、跨平台中英文字体回退及 15 种视觉组件，其中 `liquid_glass` 支持背景采样、毛玻璃模糊、边缘折射、RGB 色散、高光与原生 OOXML 降级。
- **可选 Blender 3D 与 PowerPoint COM（`scripts/blender_renderer.py`, `scripts/export_powerpoint.ps1`）**：有 Blender 时可无损归一化并渲染 `.blend/.glb/.gltf/.obj/.fbx` 产品图；在 Windows PowerPoint 可用时支持 `.glb` 原生 3D 模型旋转、MP4/封面嵌入、转场 `.wav` 音效及高分 PNG/MP4 导出，且严格保护用户已打开的其它演示文稿。
- **三层自动质检（`scripts/qa_runner.py`）**：涵盖 Tier 1（OOXML 命名空间、旋转包围盒、组合对象识别与轨迹交叉）、Tier 2（实渲 PNG WCAG 2.1 对比度、截断与联系表）及 Tier 3（PyAV/FFmpeg 视频帧分析与转场检查条），支持有界自动修复与 JSON/Markdown 报告。

---

## 实际作品画廊

> 所有展示案例均由本仓库 `examples/` 中的 Python 脚本生成，并通过 **Microsoft PowerPoint 桌面版** 实际渲染导出。案例中的性能指标与对比数值已明确标注为**演示模拟数据**。

| Demo 1：智能硬件发布会（`pro_titanium`） | Demo 2：现代软件发布会（`liquid_glass`） | Demo 3：学术与工程答辩（`education`） |
|---|---|---|
| [![Demo 1](./docs/previews/demo1_preview.png)](./examples/demo1_hardware_launch/README.md) | [![Demo 2](./docs/previews/demo2_preview.png)](./examples/demo2_software_launch/README.md) | [![Demo 3](./docs/previews/demo3_preview.png)](./examples/demo3_academic_defense/README.md) |
| Blender 3D 渲染 + 原生 `.glb` 旋转 + 遮挡炸开 + Bento 总结 | 多层光学 Liquid Glass + 桌面屏幕推进 + 多端联动 | 中文智能防重影标题 + 细线参数表 + 实验柱状图与消融对比 |
| [脚本与 PPTX](./examples/demo1_hardware_launch/) | [脚本与 PPTX](./examples/demo2_software_launch/) | [脚本与 PPTX](./examples/demo3_academic_defense/) |

完整渲染视频（`.mp4`）与对应 `.pptx` 文件可直接在 [GitHub Releases v2.0.0](https://github.com/libird259/apple-keynote-ppt/releases/tag/v2.0.0) 下载。

---

## 快速安装

### macOS / Linux (Bash)

```bash
# OpenAI Codex（个人全局目录 / 标准共享目录）
git clone https://github.com/libird259/apple-keynote-ppt.git ~/.codex/skills/apple-keynote-ppt
# 或共享目录：
git clone https://github.com/libird259/apple-keynote-ppt.git ~/.agents/skills/apple-keynote-ppt

# Claude Code（个人全局目录）
git clone https://github.com/libird259/apple-keynote-ppt.git ~/.claude/skills/apple-keynote-ppt

# Google Antigravity（全局配置目录）
git clone https://github.com/libird259/apple-keynote-ppt.git ~/.gemini/config/skills/apple-keynote-ppt

# 安装核心 Python 依赖
python3 -m pip install -e ~/.agents/skills/apple-keynote-ppt
```

### Windows (PowerShell)

```powershell
# OpenAI Codex / 共享多智能体目录
git clone https://github.com/libird259/apple-keynote-ppt.git "$HOME\.codex\skills\apple-keynote-ppt"
git clone https://github.com/libird259/apple-keynote-ppt.git "$HOME\.agents\skills\apple-keynote-ppt"

# Claude Code
git clone https://github.com/libird259/apple-keynote-ppt.git "$HOME\.claude\skills\apple-keynote-ppt"

# Google Antigravity
git clone https://github.com/libird259/apple-keynote-ppt.git "$HOME\.gemini\config\skills\apple-keynote-ppt"

# 安装核心 Python 依赖（可选视频质检增加 [video]）
python -m pip install -e "$HOME\.agents\skills\apple-keynote-ppt"
```

<details>
<summary>手动 ZIP 安装、更新与卸载命令</summary>

- **手动 ZIP 安装**：从 [Releases](https://github.com/libird259/apple-keynote-ppt/releases/latest) 下载 `apple-keynote-ppt-v2.0.0.zip`，校验 `SHA256SUMS.txt` 后解压至目标技能目录，并运行 `pip install -e .`。
- **项目级安装**：也可放在仓库根目录下的 `.agents/skills/apple-keynote-ppt` 或 `.claude/skills/apple-keynote-ppt`。
- **更新**：进入安装目录执行 `git pull --ff-only`。
- **卸载**：直接删除对应的 `apple-keynote-ppt` 文件夹即可。

</details>

---

## 快速使用

```python
from scripts import CopyMode, DeckBuilder, MotionLevel

deck = DeckBuilder("AetherOne Demo", theme="pro_titanium", copy_mode=CopyMode.PRODUCT_LAUNCH)
deck.render_layout(
    "hero_product",
    {"eyebrow": "FLAGSHIP", "title": "Silence, machined.", "subtitle": "Laminar acoustic hub."},
)
s2 = deck.render_layout(
    "giant_metric",
    {"eyebrow": "DEMO DATA", "metric": "21.4 dBA", "title": "Quiet under sustained load."},
)
deck.add_morph(s2, dur=1050)
deck.add_builds(s2, level=MotionLevel.FOCAL_REVEAL)
deck.save("demo.pptx")
```

运行三层质检：

```bash
python scripts/qa_runner.py demo.pptx --out-dir qa_out --auto-fix
```

## Prompt 示例

- **硬件发布会**：`使用 apple-keynote-ppt 为我的开源桌面空气净化器制作一套 10 页 pro_titanium 主题发布会 PPT，包含 Blender 渲染图位置、爆炸图与 Bento 总结页，并运行结构与视觉质检。`
- **中文学术答辩**：`帮我把这篇论文实验数据整理成 10 页浅色 education 主题中文答辩 PPT，保证技术参数页静止易读，无中文标题重影。`
- **旧 PPT 升级**：`请在不覆盖原文件的前提下，用 apple-keynote-ppt 为 existing_slides.pptx 增加跨页 Morph 转场与自动入场动画，并输出质检报告。`

---

## 8 套主题实渲预览

由 `DeckBuilder` 生成并经 **PowerPoint COM** 导出的全部 8 套内置主题：

![8 套主题实渲图鉴](./docs/previews/themes_preview.png)

---

## 动画效果与防重影对照（实渲验证）

在 v1 中，所有页面标题均强制命名为 `!!title`，导致不同中文标题在 Morph 时产生明显的笔画重叠残影；v2 引入 `SmartTextMatcher`，仅在连续两页标题完全一致时保留 `!!title` 连续性，内容变化时自动切为滑入/淡出：

![中文标题防重影实渲 A/B 对照](./docs/previews/title_ghosting_ab.png)

---

## 平台兼容性矩阵

| 功能模块 | Windows | macOS | Linux | 说明 |
|---|---|---|---|---|
| 核心 PPTX 生成 / 主题 / 版式 / 材质 | ✅ | ✅ | ✅ | 纯 Python 跨平台运行 |
| Tier 1 OOXML 与轨迹交叉质检 | ✅ | ✅ | ✅ | 无 Office 依赖 |
| Tier 2 PNG 视觉对比度与联系表 | ✅ | ✅ (需已有 PNG) | ✅ (需已有 PNG) | 自动导出需 Windows PowerPoint |
| Tier 3 MP4 视频动态质检 | ✅ | ✅ (需已有 MP4) | ✅ (需已有 MP4) | 依赖 `av` (PyAV) 或 `ffmpeg` |
| Blender 3D 自动化工作室渲染 | ✅ (可选) | ✅ (可选) | ✅ (可选) | 无 Blender 时自动跳过不影响核心功能 |
| PowerPoint COM (.glb / MP4 / PNG 导出) | ✅ (可选) | ❌ | ❌ | 仅限安装桌面版 PowerPoint 的 Windows |

---

## 工程架构

```text
apple-keynote-ppt/
├── SKILL.md                    # 精简技能入口与渐进式加载索引
├── agents/openai.yaml          # Codex UI 与触发策略配置
├── pyproject.toml              # 依赖、pytest 与 ruff 配置
├── assets/
│   ├── themes/                 # 8 套主题 JSON 配置
│   ├── materials/catalog.json  # 15 种视觉组件参数与降级契约
│   └── presets/                # 版式与运动等级预设
├── references/                 # 10 份按需加载的专业设计/技术指南
├── scripts/                    # 核心引擎、Blender 渲染、COM 与三层 QA
├── examples/                   # 3 套可复现官方演示案例
├── tests/                      # 单元、负向测试与 10 场景回归测试
└── docs/                       # 架构说明与实渲预览图
```

更多模块交互细节请参阅 [architecture.md](./docs/architecture.md)。

---

## 环境依赖

- **核心必选（纯 Python）**：Python `>= 3.10`、`python-pptx >= 1.0.0`、`lxml >= 5.0.0`、`Pillow >= 10.0.0`、`numpy >= 1.26.0`、`PyYAML >= 6.0`
- **可选视频分析**：`av`（PyAV）或系统 `ffmpeg`
- **可选 3D 渲染**：Blender `3.6+` / `4.x`
- **可选自动化导出**：Windows 桌面版 Microsoft PowerPoint（用于 COM 导出 PNG/MP4 与注入原生 `.glb` / `.mp4` / `.wav`）

## 常见问题

1. **没有安装 PowerPoint 或 Blender 还能用吗？**
   可以。核心 `.pptx` 生成、8 套主题、20 种版式、Liquid Glass 材质合成以及 Tier 1 OOXML 质检全部纯 Python 运行，不依赖 PowerPoint 或 Blender。
2. **普通的办公汇报会被强制改成黑底苹果风吗？**
   不会。v2 优化了触发描述，并支持浅色 `keynote_light` / `education` 主题与按需触发规则，不会对普通模板型请求强行套用发布会风格。
3. **会覆盖我原来的 `.pptx` 文件或关闭我正打开的 PPT 吗？**
   不会。`DeckBuilder.from_existing()` 与 `qa_runner.py --auto-fix` 默认禁止覆盖原文件；`export_powerpoint.ps1` 会检查并复用已有 PowerPoint 进程，绝不退出用户原有窗口。

## 已知限制

- PowerPoint **原生 3D `.glb` 模型注入**与 **MP4/PNG 自动导出**目前仅支持安装了桌面版 PowerPoint 的 Windows 环境（macOS/Linux 需手动打开生成的 `.pptx` 导出）。
- Tier 2/Tier 3 中部分审美与碰撞检测（如文本截断、中文字孤字、转场瞬间碰撞）属于启发式分析，会生成联系表和 `transition_Sxx_Syy.png` 检查条供视觉复核。
- 本项目不打包任何未授权商业字体（如 SF Pro / PingFang 字体文件），在各平台通过安全字体回退链自动映射。

## Roadmap

- 支持更多原生 OOXML 图表类型（折线图、散点图与双轴数据图）。
- 支持 LibreOffice Impress 无头转图路径作为 Linux/macOS 下的 Tier 2 辅助预览备选。
- 增加交互式 Keynote 时间轴规划预览器。

## Contributing & License

欢迎提交 Issue 与 Pull Request，请参阅 [CONTRIBUTING.md](./CONTRIBUTING.md) 与 [CHANGELOG.md](./CHANGELOG.md)。
本项目基于 [MIT License](./LICENSE) 开源（Copyright © 2026 libird259）。
