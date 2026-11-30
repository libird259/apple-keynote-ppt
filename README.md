# `apple-keynote-ppt` — 苹果 Keynote 级平滑转场 PPT 技能包

简体中文 | [English](./README.en.md)

一套兼容 **Antigravity**、**OpenAI Codex** 与 **Claude Code** 的 Agent Skill，用于通过 Python（`python-pptx` + `lxml` OOXML）自动生成具有**苹果发布会「神奇移动（Morph）」级空间转场**的答辩与发布演示文稿（`.pptx`）。

---

## 核心特色

### 1. 双层混合动效引擎（`scripts/apple_deck_kit.py`）
- **第一层 · 确定性 `!!` 空间 Morph 转场**：跨页持久元素统一使用 `!!name` 前缀命名，配合原生 `p159:morph option="byObject"`（附带旧版 PowerPoint `p:fade` 降级兜底），实现卡片、图标、芯片、手机壳与氛围光晕的 1 对 1 丝滑位置/大小/圆角/旋转变形（`850–1200 ms`）。
- **第二层 · 零点击自动分组微浮入场（`<p:timing>`）**：新页面出现的文字、数据条与连线自动按所属卡片包围盒归组，在 Morph 结束后以 `afterEffect` 自动接力播放（`500 ms` 淡入 + `620 ms` 减速上浮 `0.026`），全程**无需额外多按一次翻页键**。

### 2. 七大经典空间转场编舞图谱（`references/morph_choreography_catalog.md`）
1. **遮挡埋种 → 放射展开**：把 6 张子模块卡严格藏在底部芯片不透明区域底层，翻页瞬间芯片居中、模块卡向左右放射炸开。
2. **双列架构 → `3×2` 引脚网格重排**：保留 5 张卡片平滑重组，同时让预置在画布外侧的第 6 张卡顺滑飞入补位。
3. **一字状态流 → 顺时针无交叉公转星环**：5 枚状态胶囊按顺时针不交叉映射飞成圆形轨道，隐藏在中心卡背后的主循环核同步绽放。
4. **同心唤醒波纹 + 双手机抽牌展开（Deck-Peel）**：开机球波纹放大 7 倍化作氛围光环，主控手机从待机手机背后丝滑抽出。
5. **画布外左右对向滑入 + `-5° → 0°` 倾斜摆正**：主屏幕带轻微倾角从左侧飞入摆正，右侧细节卡错峰滑入，带来真实物理惯性。
6. **`2×2` 模块卡 → 磁吸拼合 Apple Bento 全景页（`AT A GLANCE`）**：将零散模块卡与画布外组件一次性磁吸拼成苹果标志性网格总结页。
7. **开场极限特技（按需使用）**：支持 14 倍镂空星门穿屏、10 刀 `+0.012"` 防缝百叶撕裂、以及原生 `.glb` 3D 模型跨页旋转。

### 3. 自动结构审计与 COM 导出工具
- **`scripts/audit_pptx.py`**：纯 Python 静态质检器，自动排查同页 `!!` 重名、画布外预置元素漏边、跨页 Morph 轨迹打架、缺失 Morph XML 等隐蔽问题，并可一键拼出多页审片总览图。
- **`scripts/com_media_and_export.ps1`**：Windows PowerPoint COM 自动化脚本，支持一键全屏嵌入 1080p60 宣传片（含封面帧）、批量导出 `1600×900` 验收图以及直接渲染整套 PPT 预览视频。

---

## 快速安装

直接克隆到你所用智能体的全局技能目录即可生效：

```bash
# Antigravity / 通用多智能体标准目录
git clone https://github.com/libird259/-ppt.git ~/.agents/skills/apple-keynote-ppt

# OpenAI Codex
git clone https://github.com/libird259/-ppt.git ~/.codex/skills/apple-keynote-ppt

# Antigravity 全局配置目录
git clone https://github.com/libird259/-ppt.git ~/.gemini/config/skills/apple-keynote-ppt
```

Windows PowerShell 直接执行：

```powershell
git clone https://github.com/libird259/-ppt.git "$HOME\.agents\skills\apple-keynote-ppt"
git clone https://github.com/libird259/-ppt.git "$HOME\.codex\skills\apple-keynote-ppt"
```

---

## 使用方法

安装后，在 **Antigravity / Codex / Claude Code** 中直接对 AI 说类似需求，即可自动触发本技能：
- 「帮我用苹果平滑转场风格，给这个项目做一套 18 页答辩 PPT，最后加一张 Apple Bento 总结页」
- 「给现有这份 PPT 升级成苹果 Keynote 神奇移动转场，并做一遍动画轨迹质检」

## 环境依赖

- Python 3.10+：`python-pptx`、`lxml`、`Pillow`
- 可选（Windows）：本机安装 Microsoft PowerPoint 桌面版（用于 COM 导出高分 PNG、嵌入 `.glb` 3D 模型或内嵌 MP4 宣传片）

## 开源协议

MIT License
