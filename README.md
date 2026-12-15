# Apple Keynote PPT (`apple-keynote-ppt` v2.1.0)

简体中文 | [English](./README.en.md)

[![Release](https://img.shields.io/github/v/release/libird259/apple-keynote-ppt?color=2997FF&label=Release)](https://github.com/libird259/apple-keynote-ppt/releases/latest)
[![CI](https://github.com/libird259/apple-keynote-ppt/actions/workflows/ci.yml/badge.svg)](https://github.com/libird259/apple-keynote-ppt/actions/workflows/ci.yml)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-30D158)](./LICENSE)

一套兼容 **OpenAI Codex**、**Claude Code** 与 **Google Antigravity** 的 Agent Skill。以 **Motion Continuity Engine**、**36 种空间接力转场**、**5 阶段物理时间线**、**无感 Bridge Slide 自动过渡页**、**Blender 4.5 工作室渲染**与 **3 层动态视频验收**为核心，生成**跨页连续运动、100% 原生可编辑、经过 Microsoft PowerPoint 实渲与放映验收**的演示文稿（`.pptx`）。

---

## 动态演示集锦（Microsoft PowerPoint 原生实渲）

> 🎬 **真实来源说明**：以下动态画面与 [Release v2.1.0](https://github.com/libird259/apple-keynote-ppt/releases/tag/v2.1.0) 中的 `motion_continuity_highlight_reel.mp4` 均直接剪辑自 **Microsoft PowerPoint Office 16 COM (`CreateVideo -UseTimings`, 720p, 30 fps)** 导出的真实幻灯片视频（含 Blender 4.5 Cycles OptiX 渲染与原生 `.glb` 3D 嵌入），**未在后期添加任何 PPT 原生工程中不存在的虚假特效**。

![PowerPoint 实渲连续转场集锦](./docs/previews/v21_highlight_reel.gif)

---

## Before / After：v2.0.0 vs v2.1.0 动画连续性对比

在 v2.0.0 独立评审中，排除页脚、页码与背景光晕后，3 套示例共 25 次转场仅 **4 次（16.0%）**存在显式主体连续匹配。v2.1.0 引入跨页 `ActorRegistry` 与 `TransitionPlanner` 后，所有官方示例的主体视觉连续性得到彻底重构：

![v2.0.0 vs v2.1.0 主体动画连续性实测对比](./docs/previews/continuity_ab_v21.png)

| 演示项目 | v2.0.0 主体连续率 | v2.1.0 主体连续率 | 主体匹配数 | 最长连续链 | Bridge 自动过渡页 |
|---|---|---|---|---|---|
| **AeroCore S1 Showcase（新增旗舰）** | — | **100.0% (20/20)** | **43** | **8 页（`!!aerocore_hero`）** | 1（单次点击自动推进） |
| **Demo 1：硬件发布会（AetherOne）** | 22.2% (2/9) | **100.0% (9/9)** | **19** | **7 页** | 0 |
| **Demo 2：软件发布会（LumenFlow）** | 28.6% (2/7) | **100.0% (7/7)** | **13** | **5 页** | 0 |
| **Demo 3：中文学术答辩（Education）** | 0.0% (0/9) | **88.9% (8/9)** | **8** | **4 页（克制学术节奏）** | 0 |

---

## v2.1.0 核心能力

- **Motion Continuity Engine（`actor_registry.py`, `continuity_engine.py`, `transition_planner.py`）**：制作页面前先规划跨页分镜链，追踪持久主体 `actor_id`、层级、遮挡埋种与 `1->N` / `N->1` 视觉接力；提供高层 API `deck.transition()`、`deck.handoff()`、`deck.sequence()` 与 4 档 `MotionIntensity`（`minimal` / `balanced` / `cinematic` / `showcase`）。
- **36 种接力式空间转场（`choreography_engine.py`, [transition_gallery.md](./references/transition_gallery.md)）**：涵盖主体接力（A）、拆解聚合（B）、连续镜头（C）、UI 与设备联动（D）、数据与结构重排（E）、高级遮罩揭示（F），全部带有可执行独立 `.pptx` 样例与分类预览表。
- **5 阶段时间线与 OOXML 物理缓动（`motion_timeline.py`）**：支持 `with_previous`、`after_previous`、`stagger`、`cascade`、`synchronized_finish` 及 `decelerated_glide`、`subtle_overshoot`（真实 3 关键帧 `<p:animScale><p:tavLst>`）等 OOXML `<p:timing>` 节点。
- **无感中间状态页（Bridge Slides）**：按需插入 `advClick="0" advTm="50"` 自动过渡页实现单次点击完成多阶段接力，已在 PowerPoint COM 真实 `SlideShowSettings.Run()` 实测正向自动跳转，并在 `strict_slide_count=True` 时严格禁用。
- **13 项防刷分连续性审计（`transition_audit.py`）**：严格剔除 `!!glow*`、页脚、页码、固定标题栏、画布外占位及静止全屏背景，准确评估主体移动距离、轨迹碰撞（同时豁免同心放射拆解与磁吸汇聚）与多样性。
- **三层 QA 升级与 5 状态裁决（`qa_runner.py`, `audit_motion.py`）**：
  - 区分 `PASS` / `FAIL` / `PARTIAL`（跳过 PNG 或 MP4 检查时绝不报 `PASS`）/ `SKIPPED` / `NEEDS_VISUAL_REVIEW`。
  - Tier 3 提取 **10 关键帧**（`0%, 10%, 25%, 40%, 50%, 60%, 75%, 90%, 100%, t_text`），导出 `motion_timeline.json` 与独立转场 MP4 片段，严格分离结构风险 `TITLE_GHOSTING_RISK`、视觉存疑 `TITLE_GHOSTING_SUSPECTED` 与像素实证 `TITLE_GHOSTING_CONFIRMED`。

---

## 旗舰作品与案例画廊

> 所有展示画面均来自 `examples/` 可复现 Python 脚本生成的 `.pptx` 并由 **Microsoft PowerPoint COM** 导出。模拟性能数据均明确标为演示数据。

| 旗舰 Demo：AeroCore S1（20 节拍 · Blender Cycles OptiX） | Demo 1：智能硬件发布会（`pro_titanium`） | Demo 2：现代软件发布会（`liquid_glass`） | Demo 3：中文学术与工程答辩（`education`） |
|---|---|---|---|
| [![AeroCore Showcase](./docs/previews/showcase_preview.png)](./examples/motion_showcase/build_motion_showcase.py) | [![Demo 1](./docs/previews/demo1_preview.png)](./examples/demo1_hardware_launch/README.md) | [![Demo 2](./docs/previews/demo2_preview.png)](./examples/demo2_software_launch/README.md) | [![Demo 3](./docs/previews/demo3_preview.png)](./examples/demo3_academic_defense/README.md) |
| Blender 4.5 倒角金属机身 + OLED/M1 芯片特写 + 原生 `.glb` + Bridge 页 + 100% 连续链路 | 9/9 主体连续接力 + 原生 `.glb` 3D 旋转 + 遮挡炸开 + Bento | 7/7 主体连续接力 + 多层光学 Liquid Glass + 桌面/手机接力 | 8/9 克制连续过渡 + 细线技术参数表 + 实验柱状图与消融对照 |

完整演示 `.pptx` 与 30fps MP4 视频请前往 [GitHub Release v2.1.0](https://github.com/libird259/apple-keynote-ppt/releases/tag/v2.1.0) 下载。

---

## 36 种空间转场画廊与原生兼容性

全部 36 个独立 `.pptx` 与汇总画册位于 [`examples/transition_gallery/`](./examples/transition_gallery/)，完整参数与降级说明见 [transition_gallery.md](./references/transition_gallery.md)：

<details>
<summary>点击展开六大分类（01–36）PowerPoint 实渲起止对照画廊</summary>

| A. 主体接力 (01–06) | B. 拆解与聚合 (07–12) |
|---|---|
| ![Category A](./docs/previews/transitions_cat_A.png) | ![Category B](./docs/previews/transitions_cat_B.png) |

| C. 连续镜头 (13–20) | D. UI 与设备接力 (21–26) |
|---|---|
| ![Category C](./docs/previews/transitions_cat_C.png) | ![Category D](./docs/previews/transitions_cat_D.png) |

| E. 数据与结构接力 (27–32) | F. 高级揭示 (33–36) |
|---|---|
| ![Category E](./docs/previews/transitions_cat_E.png) | ![Category F](./docs/previews/transitions_cat_F.png) |

</details>

### 实现方式与 PowerPoint 原生兼容性对照

| 动画类别 | 实现机制 | 原生可编辑 | 说明与诚实限制 |
|---|---|---|---|
| **1 对 1 移动/缩放/裁剪/视角切换** | PowerPoint 原生 `<p159:morph>` | ✅ 100% | 单页直接支持位移、尺度与裁剪位置连续插值 |
| **1 对 N 炸开 / N 对 1 聚合** | 原生 Morph + 遮挡预置（`z_seed < z_core`） | ✅ 100% | PowerPoint 原生不支持单 ID 裂变，需通过同层序预置与非交叉轨线完成 |
| **多阶段连续擦除与运镜** | Bridge Slide（`advClick="0" advTm="50"`） | ✅ 100% | 单次翻页自动跨状态页播放；严格锁定物理页数时自动退化为单页实现 |
| **真 3D 环绕旋转 / 门户透视** | Windows COM `.glb` 3D 模型 / Blender 多角度渲染 / 镂空 PNG | ⚠️ 需 3D 模型或 PNG | 原生 `.glb` 仅在 Windows PowerPoint 可见立体旋转；通用模式以高精度 Blender PNG 序列替代 |
| **时间线延迟、错落与微过冲** | 原生 OOXML `<p:timing>` (`accel`/`decel` 与 `<p:tavLst>`) | ✅ 100% | PowerPoint 原生 Morph 本身不支持每对象独立延时或自定义三次贝塞尔曲线，精细时序通过页内时间线或 Bridge 页实现 |

---

## Motion Continuity 快速代码接入

```python
from scripts import DeckBuilder, MotionIntensity, audit_continuity

deck = DeckBuilder(
    "AeroCore Briefing",
    theme="keynote_dark",
    motion_intensity=MotionIntensity.CINEMATIC,
)

# 1. 连续多幕序列（Bridge 页单次点击自动过渡）
scenes = deck.sequence(
    scenes=[
        {"title": "产品亮相", "actor": "aerocore", "effect": "hero_to_feature"},
        {"title": "深入内部", "actor": "aerocore", "effect": "infinite_push_in"},
        {"actor": "aerocore", "effect": "device_to_fullscreen", "is_bridge": True, "duration_ms": 420},
        {"title": "全屏界面", "actor": "aerocore", "effect": "device_to_fullscreen"},
    ],
    mode="continuous",
    advance="single_click",
)

# 2. 1 对 N 放射拆解 -> 磁吸汇聚
_, sb, _ = deck.handoff(
    source_actor="aerocore",
    target_actors=["mic", "heatsink", "impeller", "thread"],
    effect="radial_explode",
    source_slide=scenes[-1],
    stagger_ms=65,
)
deck.transition(source=sb, effect="magnetic_assembly", actor="aerocore")
deck.save("continuity_demo.pptx")

# 3. 连续性与三层质量检查
print(audit_continuity("continuity_demo.pptx")["metrics"])
```

---

## 快速安装

### macOS / Linux (Bash)

```bash
git clone https://github.com/libird259/apple-keynote-ppt.git ~/.codex/skills/apple-keynote-ppt
# 或共享目录 / Claude Code / Antigravity：
# ~/.agents/skills/apple-keynote-ppt | ~/.claude/skills/apple-keynote-ppt | ~/.gemini/config/skills/apple-keynote-ppt
python3 -m pip install -e ~/.codex/skills/apple-keynote-ppt
```

### Windows (PowerShell)

```powershell
git clone https://github.com/libird259/apple-keynote-ppt.git "$HOME\.codex\skills\apple-keynote-ppt"
# 共享目录 / Claude Code / Antigravity：
# "$HOME\.agents\skills\apple-keynote-ppt" | "$HOME\.claude\skills\apple-keynote-ppt" | "$HOME\.gemini\config\skills\apple-keynote-ppt"
python -m pip install -e "$HOME\.codex\skills\apple-keynote-ppt"
```

<details>
<summary>手动 ZIP 安装、更新与卸载命令</summary>

- **手动 ZIP 安装**：从 [Releases v2.1.0](https://github.com/libird259/apple-keynote-ppt/releases/tag/v2.1.0) 下载 `apple-keynote-ppt-v2.1.0.zip`，校验 `SHA256SUMS.txt` 后解压至目标技能目录并运行 `pip install -e .`。
- **更新**：`git pull --ff-only`。
- **卸载**：删除 `apple-keynote-ppt` 目录即可。

</details>

---

## 工程架构与环境依赖

```text
apple-keynote-ppt/
├── SKILL.md                          # 精简入口与 Motion Continuity 核心准则
├── agents/openai.yaml                # Codex UI 配置
├── assets/themes/, materials/, presets/  # 8 主题、15 材质、20 版式与 transitions_36.json
├── references/                       # 12 份按需加载设计/技术参考文档
├── scripts/                          # 连续性/编舞/时间线/材质/Blender/COM 与 3 层 QA 引擎
├── examples/                         # AeroCore 旗舰展示、36 转场库、链式 API、3 套官方 Demo
├── tests/                            # 75 项单元、负向、36 转场、COM/Blender 与回归测试
└── docs/                             # 架构说明与 PowerPoint 实渲视觉预览
```

- **核心必选（纯 Python）**：Python `>= 3.10`、`python-pptx >= 1.0.0`、`lxml >= 5.0.0`、`Pillow >= 10.0.0`、`numpy >= 1.26.0`、`PyYAML >= 6.0`
- **可选组件**：`av` (PyAV) 或系统 `ffmpeg`（Tier 3 视频分析）；Blender `3.6+`/`4.5+`（自动化 3D 工作室渲染）；Windows Microsoft PowerPoint（COM 导出 PNG/MP4、`VerifySlideShow` 与 `.glb`/视频嵌入）

---

## 已知限制与开源协议

- Windows PowerPoint COM 仅支持安装桌面版 Office 的 Windows 主机；macOS / Linux 下纯 Python 仍可完整生成所有 `.pptx` 并运行 Tier 1 结构与连续性审计。
- PowerPoint 原生 Morph 不提供公开的自定义三次贝塞尔控制点，复杂缓动通过 `<p:timing>`、多关键帧 `<p:tavLst>` 或 Bridge Slides 表达。
- 欢迎提交 Issue 与 Pull Request，请参阅 [CONTRIBUTING.md](./CONTRIBUTING.md) 与 [CHANGELOG.md](./CHANGELOG.md)。
- 本项目基于 [MIT License](./LICENSE) 开源（Copyright © 2026 libird259）。
