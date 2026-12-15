# Copywriting Modes & Compression (`scripts/narrative_engine.py`)

Three copywriting modes adapt tone without distorting user facts:

| Mode | Focus | Typical Headline Pattern | Example (`本系统支持通过手机网页远程控制风扇。`) |
|---|---|---|---|
| `product_launch` | Human benefit & vivid action | Short active statement (`<= 12` CJK chars / `<= 7` EN words) | `把风，握在手里。` |
| `academic_defense` | Method, precision & claim scope | Clear method-to-outcome phrasing | `通过 Web 界面实现无线风速控制` |
| `technical_presentation` | System mechanism & architecture | Direct functional summary | `基于 Web 界面的无线风速控制链路` |

## Rules
- Strip filler prefixes (`本系统支持…`, `This system enables users to…`) and empty marketing superlatives (`颠覆性`, `revolutionary`) via `strip_empty_hype()`.
- Compress bullet lists to `<= 4` scannable items (`compress_bullets()`).
- Keep units, sample conditions, and citations intact on `technical_specification` and `data_visualization` slides.
