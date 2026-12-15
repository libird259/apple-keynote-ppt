# v2.1.1 播放与验收记录

## 实际播放

在 Windows 桌面 PowerPoint 上通过 CreateVideo 导出，开启 UseTimings，目标为 1080p、30 fps。短片和长片使用各自的 PPTX。对比视频把 v2.1.0 和 v2.1.1 从第 23.6 秒起的 13 秒并排放置，保留各自播放速度。分屏标签只出现在对比视频中。

| 文件 | 验收结果 |
|---|---|
| [中文短片](../examples/motion_showcase/aerocore_relay_zh.pptx) | 6 页，检查了 463 个解码帧。前四页为独立零件图片，最后两页使用 PowerPoint 的 GLB 对象 |
| [演示版](../examples/motion_showcase/aerocore_s1_motion_showcase.pptx) | 21 个物理页，含第 4 页自动过渡。第 3 页一次 Next 落到 5，5 上一次 Previous 最终仍停在 5 |
| [现场版](../examples/motion_showcase/aerocore_s1_live.pptx) | 20 页，无自动过渡页。窗口放映中实测 3 → 4 → 3 |
| [转场库](../examples/transition_gallery/transition_gallery_36.pptx) | 36 组独立演示共 73 页。不同组之间有意硬切，不把整套当作一条连续故事 |

## 审计结果

演示版的 19 个内容页间隔都通过可见移动主体检查。跨越中间页时，每段都需要有效匹配。同名主体中断后重新出现会开启新的一段，最长连续 5 个内容页。轨迹统计不能判断遮挡、材质或审美。

自动质检保留 `NEEDS_VISUAL_REVIEW`。演示版结构、21 张实渲图片和 1,995 个解码帧均无错误。结构层有 18 条重叠或越界提示，包含拆解的透明图片、被遮挡的起始对象和边缘裁切。第 8 页有一处 0.10 英寸对齐提示。视频层有一条回装末段位移提示。抽帧可见外壳在最后阶段仍在合拢。未检测到持续黑场或空帧。短片亦保留合层与边缘裁切的人工复核提示。

![第 11 至 12 页的 10 帧检查](./previews/reassembly_check.jpg)

## 复现

从仓库根目录执行以下命令。前两条可使用自带的 Blender 渲染素材。完整实播导出和导航测试需要 Windows 桌面 PowerPoint。演示中的设备和读数均为示例。

```bash
python examples/motion_showcase/build_relay.py build/relay.pptx
python examples/motion_showcase/build_motion_showcase.py --no-blender --no-com --out-dir build/showcase
python examples/motion_showcase/build_motion_showcase.py --no-blender --out-dir build/office
python -m pytest -q
```

## English summary

The 21-slide recording deck advances from 3 to 5 in one click. Previous returns to 5 after the timed bridge. The separate 20-slide live deck passed 3 → 4 → 3. Desktop PowerPoint exports were inspected for placement, continuous motion and dark frames. QA retains review flags for deliberate overlaps, edge crops and one late movement during reassembly. The last pair in the six-slide demo shares one GLB with two native poses. Non-3D viewers may show fallback pictures.
