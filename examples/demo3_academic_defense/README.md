# Demo 3: Academic & Engineering Defense (Chinese)

- **Theme**: `education`
- **Choreography Highlights**: `CopyMode.ACADEMIC_DEFENSE`, CJK-safe `SmartTextMatcher` (zero stroke ghosting), calm legibility pacing (`STATIC_READ` on parameter tables, `SUBTLE_ENTRANCE` on data charts), hairline technical specifications, and structured ablation comparison.
- **Note**: All numerical curves and dBA comparisons (`-11.4 dBA`, `38.2 dBA -> 26.8 dBA`) are explicitly labeled **演示模拟数据 / Demo Data**.

![Demo 3 Preview](../../docs/previews/demo3_preview.png)

## Reproduce
```bash
python examples/demo3_academic_defense/build_demo.py
# Optional Windows PowerPoint COM PNG/MP4 export:
python examples/demo3_academic_defense/build_demo.py --with-com
```
