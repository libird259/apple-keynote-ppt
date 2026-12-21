# PRISM · Apple Keynote PPT

**正式版 3.5.0** · [软件演示指南](./references/prism.md) · [拾光示例](./examples/prism/build_prism.py)

[运行包](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.5.0/apple-keynote-ppt-v3.5.0-runtime.zip) · [可选示例包](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.5.0/apple-keynote-ppt-v3.5.0-examples.zip) · [校验清单](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.5.0/SHA256SUMS.txt)

**RELAY 维护更新** · 在 PowerPoint 改正页并保存，在技能目录运行 `python -m scripts.qa_runner deck.pptx --auto-fix --out-dir synced`，或在 Windows 把文件拖到 [sync_deck.cmd](./scripts/sync_deck.cmd)。检查输出副本及冲突提示后再放映。本次还改进了文字稿编排和手机滚动接力。下方 AeroCore 样片录制于 v3.3.0。

**[RELAY · 跟着一个读数走](./references/relay.md)** 手机里的卡片移到图表旁边，柱端的 21.4 dBA 随后放大成标题，再落到设备旁。软件稿则让 14.2 ms 从扫描窗一路接到结论页。两组数据均为演示用。

[![RELAY · AeroCore S1](./docs/previews/relay.gif)](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.3.0/relay-chapter.mp4)

[20 页现场稿](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.3.0/aerocore_s1_relay_live.pptx) · [20 页定时稿](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.3.0/aerocore_s1_relay_recorded.pptx) · [6 页接力短稿](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.3.0/aerocore_s1_6slide_relay_live.pptx) · [完整视频](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.3.0/aerocore-relay.mp4) · [软件现场稿](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.3.0/software_relay_demo.pptx) · [软件视频](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.3.0/software-relay.mp4)

预览来自 Windows 桌面版 PowerPoint 导出。现场稿不含自动翻页和视频桥接，建议等动作落位再翻页。

**[STRATA KINETIC · 空间旋转](./references/strata_kinetic.md)** 让同一张界面从正面转向侧面。五页手动稿使用原生三维 Morph，四个图层贴合旋转。需要侧栏和控制条浮起时，使用视频桥接稿或连续短片。

[![STRATA 立体分层预览](./docs/previews/strata.gif)](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.2.1/strata.mp4)

[三页纯旋转](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.2.1/rotation.pptx) · [五页原生旋转](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.2.1/strata-live.pptx) · [PowerPoint 实录](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.2.1/strata-powerpoint.mp4) · [分层桥接 PPT](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.2.1/strata-bridge.pptx) · [1080p60 分层视频](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.2.1/strata.mp4) · [全部下载](https://github.com/libird259/apple-keynote-ppt/releases/tag/v3.2.1)

**Vela 交互样片**  ·  [示例代码](./examples/prism/build_vela.py)

按界面文字定位，滑杆跟随拖动，开关快速回弹，导出按钮展开成玻璃菜单。原生版保留可点击跳转和可编辑的菜单文字，Fluid 版按每一帧的背景重新计算折射。示例使用 Windows 中文 OCR、微软雅黑和 PyAV。

```powershell
python examples/prism/build_vela.py --export --check-live --fluid --depth
```

让同一张图片从图库进入详情页，让按钮展开成可编辑菜单。支持界面局部匹配、点击提示、分段输入和跨设备接力。自动输出现场版、减弱动态版和定时版，并在视频中抽查主体是否串图。

```powershell
python examples/prism/build_prism.py --out-dir build/prism
python -m scripts.prism_pipeline build/prism/aura/story.json --export --check-live
```

第二条命令需要 Windows PowerPoint，视频检查需要 PyAV 或 FFmpeg。更换字体或 Office 版本后加 `--refresh`。样例中的应用为虚构原型。

[NOCTURNE 夜航镜头指南](./references/nocturne.md) · [硬件示例](./examples/directed/build_nocturne.py)

从金属边缘抬升到表盘，再拉远接入可编辑标题。支持左右留白、手动翻页和静态版。

简体中文 | [English](./README.en.md)

[![Release](https://img.shields.io/github/v/release/libird259/apple-keynote-ppt?color=2997FF&label=Release)](https://github.com/libird259/apple-keynote-ppt/releases/latest)
[![CI](https://github.com/libird259/apple-keynote-ppt/actions/workflows/ci.yml/badge.svg)](https://github.com/libird259/apple-keynote-ppt/actions/workflows/ci.yml)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-30D158)](./LICENSE)

用可编辑的 PowerPoint 对象制作产品发布会、演示和答辩。可在 Codex、Claude Code 和 Antigravity 中使用。

[v3.1.1 自动编排实测](./examples/directed/build_camera_demo.py) · [16 页手动版](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.1/fan-live.pptx) · [定时版](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.1/fan.pptx) · [PowerPoint 实渲](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.1/fan.mp4)

## Sona Dial · 一段录音，两个小节

这场 23 页的概念发布会从一段带掌声的录音开始。波形在屏幕上展开，金属外圈从中间露出来。镜头拉远，旋钮停在右侧，接着推近到同一组刻纹。下方截取成片中的连续 15 秒。

[![从波形进入旋钮特写](./docs/previews/sona-v31.gif)](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.0/sona.mp4)

[1080p60 成片](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.0/sona.mp4) · [同时间轴对比](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.0/comparison.mp4) · [自动播放](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.0/sona.pptx) · [手动演讲](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.0/sona-live.pptx) · [重建素材](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.1.0/sona-media.zip)

21 次 Morph，另一次换页接上 240 帧短片的尾帧。视频保留 PowerPoint 导出的音轨。手动版由演讲者翻页，包含讲者备注和试听音频。推荐使用支持平滑切换的桌面版 PowerPoint。

[复现和验收](./references/motion_review.md) · [22 个换页点](./docs/v3.1-motion-plan.zh-CN.md) · [换用自己的模型](./references/kinetics.md) · [早期纯原生样例和模型](https://github.com/libird259/apple-keynote-ppt/releases/tag/v3.0.0)

[硬件、软件、答辩分镜实录](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.0.0/director.mp4) · [下载三组分镜、手动和自动播放版](https://github.com/libird259/apple-keynote-ppt/releases/download/v3.0.0/director-examples.zip)

## 自动分镜

用 `DeckBuilder.from_brief(brief)` 从真实内容生成手动演讲版，加 `auto_advance=True` 生成自动播放版。程序按图像和数值的实际位置决定能否接力，给数据页留出阅读时间。参见[分镜说明](./references/art_direction.md)和[硬件、软件、答辩三个示例](./examples/directed/build_directed.py)。

## 36 组转场 · 新版精选

[![转场精选，点击观看 1080p 视频](./docs/previews/launch.gif)](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/highlights.mp4)

[20 秒精选](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/highlights.mp4) · [11 组新旧对比](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/before_after.mp4) · [Blender 原片，60 fps](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/arc60.mp4) · [完整画廊](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/transition_gallery_36.zip)

24 组转场换用产品零件、可编辑声波、表盘和数据图。点开视频看原速，GIF 仅作缩略预览。

## 石墨版 · 60 fps 观看版

[![AeroCore 石墨版](./docs/previews/graphite.gif)](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/graphite.mp4)

[1080p 观看版](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/graphite.mp4) · [7 页完整版](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/graphite.pptx) · [6 页现场版](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/graphite_native.pptx) · [减少动态版](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/graphite_reduced.pptx) · [新旧对比](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/before_after.mp4) · [36 组转场](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.3.0/transition_gallery_36.zip)

观看版保留 PowerPoint 导出的原生动画，按 60 fps 排列，并嵌回 Blender 逐帧渲染的 240 帧。前五页使用六张可独立编辑的零件图。第六页内嵌 4 秒、60 fps 的 Blender 镜头，从格栅特写拉到整机，随后自动切到末页。现场版保留原生 Morph，去掉视频和自动翻页。减少动态版使用短淡化。

[用自己的产品图制作转场](./references/graphite.md)支持推近、拉远、平移、视差、开门和分条揭示等 10 种效果。图片完整嵌入，PowerPoint 仍可调整裁切。演示中的产品与数据均为示例。

## v2.1.1 原生 3D 与长版演示

[六页短片](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.1.1/aerocore_relay_zh.mp4) · [PPTX](./examples/motion_showcase/aerocore_relay_zh.pptx)

短片由 Windows 桌面 PowerPoint 直接导出。前四页使用六张同机位的 Blender 透明渲染图，可分别选中、替换和移动。最后两页共享一个内嵌 GLB，由 PowerPoint 在两个姿态之间旋转。其他播放器可能只显示静态预览。

## 选哪一份

| 用途 | 文件 | 翻页方式 |
|---|---|---|
| 现场演讲、答辩 | [20 页现场版](./examples/motion_showcase/aerocore_s1_live.pptx) | 无自动过渡页，已实测 3 → 4 → 3 |
| 连贯演示、录屏 | [21 页演示版](./examples/motion_showcase/aerocore_s1_motion_showcase.pptx) · [完整视频](https://github.com/libird259/apple-keynote-ppt/releases/download/v2.1.1/aerocore_s1_motion_showcase.mp4) | 第 3 页单击后经第 4 页自动到第 5 页。实测按一次上一页会回到第 5 页 |

演示版共 20 个内容页。19 次内容页切换都有可见主体移动，最长连续 5 页。审计会分开记录中断后重现的对象，单纯入场或离场不计入连续接力。该指标描述对象轨迹，不能代替观看成片。产品与读数均为演示用。详见[验收记录](./docs/validation-2.1.1.md)。

## v3.5.0 核心能力

**MOTIF** 让默认 `from_brief` 按内容和近期动作选择数字接力、分栏展开、步骤入场和图文交接。审计会检查连续整页推移和重复时长。36 个显式转场继续可用，自动编舞按素材条件选用其中一部分。

**FOLIO** 为纯文字开场、并列要点、步骤、数值对比和结尾选择不同版式。默认入口支持跨页文字接力，同源图片能在多页之间保持主体身份。请检查实际放映，静态页、减少动效和无法安全接力的内容仍可使用淡切。

**CADENCE** 让相邻页用相同含义的数值或术语接力。将带单位的数值放入 `metrics`，键值对放入 `specs`，含表头的二维数据放入 `table`。自动编排会比较相邻页版式，表格保留为可编辑对象。图片、图表或动态标题请与表格分开放置，过密的表格请拆页。缺少可靠接力对象时允许淡切，视频只验证了部分转场时会报告 `PARTIAL`。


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
| Blender 4.5 倒角金属机身 + OLED/M1 芯片特写 + 原生 `.glb` + Bridge 页 + 19 次内容页接力 | 9/9 主体连续接力 + 原生 `.glb` 3D 旋转 + 遮挡炸开 + Bento | 7/7 主体连续接力 + 多层光学 Liquid Glass + 桌面/手机接力 | 8/9 克制连续过渡 + 细线技术参数表 + 实验柱状图与消融对照 |

完整演示 `.pptx` 与 30fps MP4 视频请前往 [GitHub Release v2.1.1](https://github.com/libird259/apple-keynote-ppt/releases/tag/v2.1.1) 下载。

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
| **1 对 1 移动/缩放/裁剪/视角切换** | PowerPoint 原生 `<p159:morph>` | 可编辑 | 单页直接支持位移、尺度与裁剪位置连续插值 |
| **1 对 N 炸开 / N 对 1 聚合** | 原生 Morph + 遮挡预置（`z_seed < z_core`） | 可编辑 | PowerPoint 原生不支持单 ID 裂变，需通过同层序预置与非交叉轨线完成 |
| **多阶段连续擦除与运镜** | Bridge Slide（`advClick="0" advTm="50"`） | 可编辑 | 单次翻页自动跨状态页播放；严格锁定物理页数时自动退化为单页实现 |
| **真 3D 环绕旋转 / 门户透视** | Windows COM `.glb` 3D 模型 / Blender 多角度渲染 / 镂空 PNG | ⚠️ 需 3D 模型或 PNG | Windows PowerPoint 已实测，其他播放器可能仅显示静态 PNG |
| **时间线延迟、错落与微过冲** | 原生 OOXML `<p:timing>` (`accel`/`decel` 与 `<p:tavLst>`) | 可编辑 | PowerPoint 原生 Morph 本身不支持每对象独立延时或自定义三次贝塞尔曲线，精细时序通过页内时间线或 Bridge 页实现 |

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

**分包安装**　使用拆分包时，只需把 `*-runtime.zip` 解压到技能目录，在 `apple-keynote-ppt` 下执行 `python -m pip install -e .` 和 `python -m scripts.qa_runner --check-env`。需要构建示例、查看离线预览或运行测试时，将同版本的 `*-examples.zip` 解压至同一父目录。两个包没有重复文件。

从 Git 工作区运行 `python .github/package_skill.py` 可在 `build/dist/` 生成两个 ZIP 和校验清单。运行包保留内置转场所需的素材，文档中的可选示例链接指向 GitHub。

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

- **手动 ZIP 安装**：从 [Releases v3.5.0](https://github.com/libird259/apple-keynote-ppt/releases/tag/v3.5.0) 下载 `apple-keynote-ppt-v3.5.0-runtime.zip`，校验 `SHA256SUMS.txt` 后解压至目标技能目录并运行 `pip install -e .`。
- **更新**：`git pull --ff-only`。
- **卸载**：删除 `apple-keynote-ppt` 目录即可。

</details>

---

## 工程架构与环境依赖

```text
apple-keynote-ppt/
├── SKILL.md                          # AI 执行入口：九类任务路由、默认流程与质量验收
├── agents/openai.yaml                # Codex UI 配置
├── assets/themes/, materials/, presets/  # 8 主题、15 材质、20 版式与 transitions_36.json
├── references/                       # 19 份按需加载设计/技术参考文档
├── scripts/                          # 连续性/编舞/时间线/材质/Blender/COM 与 3 层 QA 引擎
├── examples/                         # AeroCore 旗舰展示、36 转场库、链式 API、3 套官方 Demo
├── tests/                            # 101 项单元、负向、36 转场、COM/Blender 与回归测试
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
