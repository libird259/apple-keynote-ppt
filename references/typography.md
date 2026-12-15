# Typography & Cross-Platform Font Stack (`scripts/theme_engine.py`)

## Dual-Script Font Locking
Every text run sets `a:latin`, `a:ea`, and `a:cs` explicitly so Chinese/English mixed copy never falls back to mismatched default fonts.

| Platform | Latin Primary | CJK Bold / Light | Monospace | Fallback |
|---|---|---|---|---|
| Windows | `Segoe UI` | `Microsoft YaHei` / `Microsoft YaHei Light` | `Consolas` / `Cascadia Mono` | `Arial` / `SimHei` |
| macOS | `SF Pro Display` | `PingFang SC` | `SF Mono` / `Menlo` | `Helvetica Neue` / `Hiragino Sans GB` |
| Linux | `Liberation Sans` | `Noto Sans CJK SC` | `DejaVu Sans Mono` | `DejaVu Sans` / `WenQuanYi Micro Hei` |

No unlicensed commercial fonts are bundled in the repository.

## Type Scale (`13.333" × 7.5"` Canvas)
- **Eyebrow**: `12.5–13 pt` Bold uppercase tracking (`char_sp=240`).
- **Hero Title**: `48–60 pt` Bold.
- **Slide Title**: `36–44 pt` Bold.
- **Giant Metric**: `92–118 pt` Bold gradient numerals.
- **Card Title**: `18–20 pt` Bold.
- **Body**: `13.5–14.5 pt`, line spacing `1.25–1.35`.
- **Footer / Slide Index**: `10 pt` muted foreground at `y = 7.02"`.

## CJK Morph Ghosting Prevention (`SmartTextMatcher`)
When consecutive slides share `!!title` with **different** Chinese strings, PowerPoint's Morph cross-fades overlapping strokes mid-transition. `DeckBuilder.title()` automatically keeps `!!title` continuous **only** when normalized text is identical across consecutive slides, and assigns slide-unique non-Morph names (`title_s02`) when text changes so old titles exit cleanly and new titles enter crisply via `MotionDirector`.
