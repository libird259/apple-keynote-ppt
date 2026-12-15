"""20-layout catalog with design metadata and executable slide renderers."""
from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

from .exceptions import InvalidParameterError
from .material_engine import crop_to_aspect

LAYOUTS_JSON_PATH = Path(__file__).resolve().parent.parent / "assets" / "presets" / "layouts.json"


@dataclass(frozen=True)
class LayoutSpec:
    """Contract describing one layout's purpose, capacity, typography, motion, and anti-patterns."""

    name: str
    display_name: str
    use_cases: tuple[str, ...]
    content_capacity: str
    typography_rules: str
    visual_ratio: str
    recommended_motion: str
    anti_patterns: str


def _load_layout_specs() -> dict[str, LayoutSpec]:
    raw = json.loads(LAYOUTS_JSON_PATH.read_text(encoding="utf-8"))
    out: dict[str, LayoutSpec] = {}
    for item in raw["layouts"]:
        spec = LayoutSpec(
            name=item["name"],
            display_name=item["display_name"],
            use_cases=tuple(item["use_cases"]),
            content_capacity=item["content_capacity"],
            typography_rules=item["typography_rules"],
            visual_ratio=item["visual_ratio"],
            recommended_motion=item["recommended_motion"],
            anti_patterns=item["anti_patterns"],
        )
        out[spec.name] = spec
    return out


_LAYOUT_SPECS = _load_layout_specs()


def list_layouts() -> list[str]:
    """Return sorted list of all 20 layout names."""
    return sorted(_LAYOUT_SPECS.keys())


def get_layout_spec(name: str) -> LayoutSpec:
    """Return LayoutSpec metadata by name."""
    key = name.strip().lower()
    if key not in _LAYOUT_SPECS:
        raise InvalidParameterError(f"Unknown layout {name!r}. Available: {', '.join(list_layouts())}")
    return _LAYOUT_SPECS[key]


def _add_image_or_placeholder(builder, slide, img_path: str | Path | None, x: float, y: float, w: float, h: float, name: str | None = None, radius: float = 0.14):
    if img_path and Path(img_path).is_file():
        cropped = crop_to_aspect(img_path, w, h, out_dir=builder.materials.cache_dir)
        pic = builder.round_pic(slide.shapes.add_picture(str(cropped), Inches(x), Inches(y), Inches(w), Inches(h)), radius)
        if name:
            pic.name = name
        return pic
    return builder.rect(slide, x, y, w, h, fill=builder.theme.gradient("card_hi_grad"), line=builder.theme.color("border_highlight"), radius=radius, name=name)


def render_layout(builder, layout_name: str, content: dict[str, Any] | None = None, slide=None, notes: str = ""):
    """Render any of the 20 catalog layouts onto a slide using `DeckBuilder` primitives.

    Args:
        builder: Active `DeckBuilder` instance.
        layout_name: One of the 20 registered layout names.
        content: Dictionary of layout fields (`eyebrow`, `title`, `subtitle`, `items`, `metric`, `image`, etc.).
        slide: Optional pre-created slide; creates a new slide if omitted.
        notes: Optional presenter notes text.
    """
    spec = get_layout_spec(layout_name)
    c = dict(content or {})
    s = slide if slide is not None else builder.new_slide(notes=notes or c.get("notes", ""))
    t = builder.theme
    sw, sh = builder.sw, builder.sh
    mx = t.spacing.margin_x
    cw = sw - 2 * mx
    fg = t.color("fg")
    fg_sec = t.color("fg_secondary")
    muted = t.color("fg_muted")
    accent = t.color("accent")
    accent_grad = t.gradient("accent_grad")

    eyebrow_txt = c.get("eyebrow", "")
    title_txt = c.get("title", spec.display_name)
    subtitle_txt = c.get("subtitle", "")

    name = spec.name

    # 1. Hero Product (open stage, zero card clutter)
    if name == "hero_product":
        builder.glow(s, 9.2, 3.8, 4.0, t.glow.primary_color, alpha=t.glow.default_alpha, slot=1)
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=1.35, x=mx, w=5.6, grad=accent_grad)
        builder.title(s, title_txt, y=1.78, x=mx, w=5.6, size=t.type_scale.hero_title, h=1.85, grad=c.get("title_grad"))
        if subtitle_txt:
            builder.text(s, mx, 3.85, 5.2, 1.4, subtitle_txt, size=16, color=fg_sec, spacing=1.32)
        if c.get("image"):
            builder.materials.add_floating_product(s, 6.65, 1.15, 5.7, 5.2, c["image"], tag=c.get("tag", "hero_hw"))
        else:
            builder.materials.add_atmospheric_glow(s, 9.4, 3.8, 2.3, t.color("accent_secondary"), alpha=26, slot=2)
        builder.footer(s)
        return s

    # 2. Macro Detail
    if name == "macro_detail":
        builder.glow(s, 4.6, 4.1, 3.6, t.glow.primary_color, alpha=24, slot=1)
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=0.68, x=mx)
        builder.title(s, title_txt, y=1.04, x=mx, size=t.type_scale.slide_title)
        _add_image_or_placeholder(s_b := builder, s, c.get("image"), mx, 2.18, 6.8, 4.45, name=c.get("image_name", "!!macro_img"), radius=0.18)
        _ = s_b
        callouts = c.get("callouts") or [("Precision Tolerance", "0.02 mm"), ("Acoustic Chamber", "Sealed"), ("Thermal Path", "Direct")]
        for i, item in enumerate(callouts[:4]):
            lbl, val = item if isinstance(item, (list, tuple)) else (str(item), "")
            yy = 2.35 + i * 1.12
            builder.line(s, 7.95, yy + 0.18, 8.65, yy + 0.18, color=accent, w=1.5)
            builder.text(s, 8.82, yy, 3.6, 0.35, lbl, size=14, bold=True, color=fg)
            if val:
                builder.text(s, 8.82, yy + 0.36, 3.6, 0.42, val, size=13, color=muted)
        builder.footer(s)
        return s

    # 3. Giant Typography (pure open canvas)
    if name == "giant_typography":
        builder.glow(s, sw * 0.5, sh * 0.48, 4.4, t.glow.primary_color, alpha=22, slot=1)
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=1.75, x=1.5, w=sw - 3.0, align="c", grad=accent_grad)
        builder.title(s, title_txt, y=2.30, x=1.2, w=sw - 2.4, h=2.3, size=62, align="c", grad=c.get("title_grad", accent_grad), spacing=1.06)
        if subtitle_txt:
            builder.text(s, 2.2, 4.75, sw - 4.4, 1.0, subtitle_txt, size=18, color=fg_sec, align="c", spacing=1.35)
        builder.footer(s)
        return s

    # 4. Giant Metric
    if name == "giant_metric":
        builder.glow(s, sw * 0.5, sh * 0.46, 4.2, t.glow.primary_color, alpha=24, slot=1)
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=0.95, x=mx, w=cw, align="c", grad=accent_grad)
        metric_val = str(c.get("metric", "42%"))
        metric_unit = str(c.get("unit", ""))
        builder.text(s, 1.0, 1.95, sw - 2.0, 2.1, metric_val, size=t.type_scale.giant_metric, bold=True, align="c", grad=accent_grad)
        if metric_unit:
            builder.text(s, 1.5, 4.05, sw - 3.0, 0.55, metric_unit, size=24, bold=True, color=fg, align="c")
        builder.title(s, title_txt, y=4.72, x=1.6, w=sw - 3.2, h=0.85, size=28, align="c")
        if subtitle_txt:
            builder.text(s, 2.2, 5.58, sw - 4.4, 0.85, subtitle_txt, size=14, color=muted, align="c", spacing=1.3)
        builder.footer(s)
        return s

    # 5. Exploded View
    if name == "exploded_view":
        builder.glow(s, sw * 0.5, 4.35, 3.3, t.glow.secondary_color, alpha=26, slot=1)
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=0.68, x=mx)
        builder.title(s, title_txt, y=1.04, x=mx, size=40)
        core_shape = _add_image_or_placeholder(builder, s, c.get("image"), 4.66, 2.45, 4.0, 3.6, name=c.get("core_name", "!!hero_hw"), radius=0.22)
        if not c.get("image"):
            core_title = c.get("core_label", "Core Engine")
            builder.text(s, 4.9, 3.75, 3.52, 1.0, core_title, size=18, bold=True, color=fg, align="c", anchor="m")
        _ = core_shape
        nodes = c.get("nodes") or [
            ("Input Stage", "Sensor & signal conditioning"),
            ("Control Core", "Real-time deterministic loop"),
            ("Power Stage", "Low-ripple driver regulation"),
            ("Acoustic Path", "Damped laminar outlet"),
        ]
        coords = [(mx, 2.35), (mx, 4.35), (9.03, 2.35), (9.03, 4.35), (mx, 5.75), (9.03, 5.75)]
        for i, item in enumerate(nodes[:4]):
            head, desc = item if isinstance(item, (list, tuple)) else (str(item), "")
            nx, ny = coords[i]
            builder.rect(s, nx, ny, 3.40, 1.55, fill=t.gradient("card_grad"), line=t.color("border"), radius=0.14, name=f"!!mod_{i+1}")
            builder.text(s, nx + 0.22, ny + 0.22, 2.96, 0.36, head, size=17, bold=True, color=fg)
            builder.text(s, nx + 0.22, ny + 0.65, 2.96, 0.72, desc, size=12.5, color=fg_sec, spacing=1.25)
        builder.footer(s)
        return s

    # 6. Cinematic Split
    if name == "cinematic_split":
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=1.25, x=mx, w=5.2)
        builder.title(s, title_txt, y=1.68, x=mx, w=5.3, size=40, h=1.4)
        points = c.get("points") or ([subtitle_txt] if subtitle_txt else ["Concise statement explaining the core problem or insight."])
        for i, pt in enumerate(points[:3]):
            yy = 3.35 + i * 1.02
            builder.line(s, mx, yy + 0.14, mx + 0.28, yy + 0.14, color=accent, w=2.2)
            builder.text(s, mx + 0.42, yy, 4.8, 0.85, pt, size=14.5, color=fg_sec, spacing=1.3)
        _add_image_or_placeholder(builder, s, c.get("image"), 6.65, 1.15, 5.78, 5.35, name=c.get("image_name", "!!split_media"), radius=0.18)
        builder.footer(s)
        return s

    # 7. Before / After
    if name == "before_after":
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=0.68, x=mx)
        builder.title(s, title_txt, y=1.04, x=mx, size=40)
        before = c.get("before", {"label": "Before", "metric": "Baseline", "detail": "Prior limitation or unoptimized state"})
        after = c.get("after", {"label": "After", "metric": "Improved", "detail": "Measured outcome after optimization"})
        # Left (muted)
        builder.rect(s, mx, 2.25, 5.55, 4.25, fill=t.gradient("card_grad"), line=t.color("border"), radius=0.16, name="!!ba_before")
        builder.text(s, mx + 0.35, 2.55, 4.8, 0.35, before.get("label", "BEFORE"), size=13, bold=True, color=muted)
        builder.text(s, mx + 0.35, 3.10, 4.8, 1.1, str(before.get("metric", "")), size=48, bold=True, color=fg_sec)
        builder.text(s, mx + 0.35, 4.35, 4.8, 1.6, str(before.get("detail", "")), size=14, color=muted, spacing=1.3)
        # Right (highlighted)
        builder.rect(s, mx + 5.98, 2.25, 5.55, 4.25, fill=t.gradient("card_hi_grad"), line=t.color("border_highlight"), radius=0.16, name="!!ba_after")
        builder.text(s, mx + 6.33, 2.55, 4.8, 0.35, after.get("label", "AFTER"), size=13, bold=True, grad=accent_grad)
        builder.text(s, mx + 6.33, 3.10, 4.8, 1.1, str(after.get("metric", "")), size=48, bold=True, grad=accent_grad)
        builder.text(s, mx + 6.33, 4.35, 4.8, 1.6, str(after.get("detail", "")), size=14, color=fg, spacing=1.3)
        builder.footer(s)
        return s

    # 8. Full Bleed
    if name == "full_bleed":
        _add_image_or_placeholder(builder, s, c.get("image"), 0.0, 0.0, sw, sh, name=c.get("image_name", "!!full_bleed"), radius=0.0)
        scrim_col = "000000" if t.mode == "dark" else "F5F5F7"
        builder.rect(s, 0.0, 4.35, sw, 3.15, fill=(scrim_col, scrim_col), line=None, radius=0.0, shape=MSO_SHAPE.RECTANGLE, alpha=72.0)
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=4.72, x=mx, grad=accent_grad)
        builder.title(s, title_txt, y=5.12, x=mx, size=44, h=1.1)
        if subtitle_txt:
            builder.text(s, mx, 6.18, cw, 0.65, subtitle_txt, size=15, color=fg_sec)
        builder.footer(s)
        return s

    # 9. Bento Grid
    if name == "bento_grid":
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=0.58, x=mx)
        builder.title(s, title_txt, y=0.92, x=mx, size=36, h=0.72)
        tiles = c.get("tiles") or [
            ("Core Architecture", "Modular low-latency pipeline"),
            ("Key Metric", "Measured runtime improvement"),
            ("Highlight", "Primary takeaway"),
            ("System Integration", "Cross-platform compatibility"),
            ("Live Preview", "Interactive device view"),
        ]
        boxes = [
            ("!!bento_a", 0.90, 1.75, 4.85, 2.185, "card_hi_grad"),
            ("!!bento_b", 5.91, 1.75, 3.46, 2.185, "card_grad"),
            ("!!bento_d", 0.90, 4.095, 3.15, 2.185, "card_grad"),
            ("!!bento_e", 4.21, 4.095, 5.16, 2.185, "card_grad"),
            ("!!bento_c", 9.53, 1.75, 2.90, 4.53, "card_success_grad"),
        ]
        for idx_b, (bname, bx, by, bw, bh, gkey) in enumerate(boxes):
            builder.rect(s, bx, by, bw, bh, fill=t.gradient(gkey), line=t.color("border_highlight" if idx_b == 0 else "border"), radius=0.16, name=bname)
            if idx_b < len(tiles):
                th, tb = tiles[idx_b] if isinstance(tiles[idx_b], (list, tuple)) else (str(tiles[idx_b]), "")
                builder.text(s, bx + 0.24, by + 0.24, bw - 0.48, 0.42, th, size=18, bold=True, color=fg)
                if tb:
                    builder.text(s, bx + 0.24, by + 0.74, bw - 0.48, bh - 0.96, tb, size=13, color=fg_sec, spacing=1.28)
        strip_txt = c.get("strip", "Verified end-to-end architecture · Editable native components")
        builder.rect(s, 0.90, 6.42, 11.53, 0.44, fill=t.gradient("card_grad"), line=t.color("border"), radius=0.20, name="!!bento_strip")
        builder.text(s, 1.15, 6.48, 11.0, 0.32, strip_txt, size=12, color=fg_sec, align="c")
        builder.footer(s)
        return s

    # 10. Ambient Minimal
    if name == "ambient_minimal":
        builder.glow(s, sw * 0.5, sh * 0.45, 4.3, t.glow.primary_color, alpha=20, slot=1)
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=2.15, x=2.0, w=sw - 4.0, align="c")
        builder.title(s, title_txt, y=2.62, x=1.4, w=sw - 2.8, h=1.7, size=50, align="c")
        if subtitle_txt:
            builder.text(s, 2.4, 4.45, sw - 4.8, 1.1, subtitle_txt, size=16, color=fg_sec, align="c", spacing=1.35)
        builder.footer(s)
        return s

    # 11. Product Comparison
    if name == "product_comparison":
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=0.68, x=mx)
        builder.title(s, title_txt, y=1.04, x=mx, size=40)
        cols = c.get("columns") or [
            {"name": "Baseline", "rows": ["Standard Latency", "Manual Setup", "Static Output"], "highlight": False},
            {"name": "Standard Pro", "rows": ["Low Latency", "Assisted Flow", "Dynamic Morph"], "highlight": False},
            {"name": "Proposed Architecture", "rows": ["Deterministic Control", "Automated QA", "Full 3-Tier Audit"], "highlight": True},
        ]
        n_cols = min(3, max(2, len(cols)))
        gap = 0.28
        col_w = (cw - gap * (n_cols - 1)) / n_cols
        for ci, col in enumerate(cols[:n_cols]):
            cx = mx + ci * (col_w + gap)
            hi = bool(col.get("highlight"))
            builder.rect(
                s,
                cx,
                2.20,
                col_w,
                4.35,
                fill=t.gradient("card_hi_grad" if hi else "card_grad"),
                line=t.color("border_highlight" if hi else "border"),
                radius=0.16,
                name=f"!!cmp_{ci+1}",
            )
            builder.text(s, cx + 0.25, 2.45, col_w - 0.5, 0.45, col.get("name", f"Option {ci+1}"), size=19, bold=True, grad=accent_grad if hi else None, color=fg)
            for ri, row_txt in enumerate(col.get("rows", [])[:5]):
                ry = 3.15 + ri * 0.64
                builder.line(s, cx + 0.25, ry - 0.08, cx + col_w - 0.25, ry - 0.08, color=t.color("border"), w=0.75)
                builder.text(s, cx + 0.25, ry, col_w - 0.5, 0.48, str(row_txt), size=13.5, color=fg if hi else fg_sec)
        builder.footer(s)
        return s

    # 12. Technical Specification (clean hairline rows, zero rounded-card spam)
    if name == "technical_specification":
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=0.68, x=mx)
        builder.title(s, title_txt, y=1.04, x=mx, size=38)
        specs = c.get("specs") or [
            ("Canvas Resolution", "13.333 × 7.5 in (16:9)"),
            ("Morph Engine", "p159:morph (byObject)"),
            ("Timing Manifest", "Idempotent OOXML extLst"),
            ("Font Fallback", "Windows / macOS / Linux"),
            ("Color Profile", "WCAG 2.1 Audited"),
            ("Export Pipeline", "PNG 1600×900 / MP4"),
        ]
        col_w = (cw - 0.6) / 2
        for idx_sp, item in enumerate(specs[:10]):
            k_txt, v_txt = item if isinstance(item, (list, tuple)) else (str(item), "")
            col_i = idx_sp // 5
            row_i = idx_sp % 5
            sx = mx + col_i * (col_w + 0.6)
            sy = 2.25 + row_i * 0.88
            builder.line(s, sx, sy, sx + col_w, sy, color=t.color("border"), w=0.85)
            builder.text(s, sx, sy + 0.14, col_w * 0.45, 0.55, k_txt, size=13, color=muted)
            builder.text(s, sx + col_w * 0.46, sy + 0.12, col_w * 0.54, 0.55, v_txt, size=14, bold=True, color=fg, font=t.fonts.mono, align="r")
        builder.footer(s)
        return s

    # 13. Timeline
    if name == "timeline":
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=0.68, x=mx)
        builder.title(s, title_txt, y=1.04, x=mx, size=40)
        milestones = c.get("milestones") or [
            ("Phase 01", "Discovery", "Problem & baseline analysis"),
            ("Phase 02", "Architecture", "Core engine & prototypes"),
            ("Phase 03", "Verification", "3-tier automated testing"),
            ("Phase 04", "Release", "Public v2.0.0 deployment"),
        ]
        n_ms = min(5, max(2, len(milestones)))
        builder.line(s, mx + 0.4, 3.35, sw - mx - 0.4, 3.35, color=t.color("border_highlight"), w=2.0)
        step_w = cw / n_ms
        for mi, ms in enumerate(milestones[:n_ms]):
            tag_t, head_t, desc_t = ms if len(ms) >= 3 else (f"0{mi+1}", ms[0], ms[1] if len(ms) > 1 else "")
            cx = mx + mi * step_w + 0.1
            dot = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx + 0.18), Inches(3.22), Inches(0.26), Inches(0.26))
            dot.fill.solid()
            dot.fill.fore_color.rgb = builder.rgb(accent)
            dot.line.fill.background()
            dot.name = f"!!tl_dot_{mi+1}"
            builder.text(s, cx, 2.55, step_w - 0.2, 0.36, tag_t, size=12, bold=True, grad=accent_grad, font=t.fonts.mono)
            builder.text(s, cx, 3.72, step_w - 0.2, 0.45, head_t, size=17, bold=True, color=fg)
            builder.text(s, cx, 4.25, step_w - 0.2, 1.5, desc_t, size=12.5, color=fg_sec, spacing=1.28)
        builder.footer(s)
        return s

    # 14. Feature Spotlight
    if name == "feature_spotlight":
        builder.glow(s, 3.8, 4.1, 3.6, t.glow.primary_color, alpha=26, slot=1)
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=0.68, x=mx)
        builder.title(s, title_txt, y=1.04, x=mx, size=40)
        if c.get("image"):
            _add_image_or_placeholder(builder, s, c["image"], mx, 2.18, 6.45, 4.4, name=c.get("image_name", "!!spot_media"), radius=0.20)
        else:
            builder.materials.add_surface_card(s, mx, 2.18, 6.45, 4.4, material=c.get("material", "liquid_glass"), name="!!spot_panel")
        pts = c.get("points") or [
            ("Optical Layering", "Real-time refraction & edge highlights"),
            ("Editable Structure", "Typography remains native PowerPoint text"),
        ]
        for pi, item in enumerate(pts[:3]):
            head, desc = item if isinstance(item, (list, tuple)) else (str(item), "")
            yy = 2.45 + pi * 1.38
            builder.text(s, 7.75, yy, 4.68, 0.40, head, size=19, bold=True, color=fg)
            builder.text(s, 7.75, yy + 0.44, 4.68, 0.80, desc, size=13.5, color=fg_sec, spacing=1.28)
        builder.footer(s)
        return s

    # 15. Device Showcase
    if name == "device_showcase":
        builder.glow(s, 9.2, 3.9, 3.5, t.glow.primary_color, alpha=26, slot=1)
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=0.95, x=mx, w=5.6)
        builder.title(s, title_txt, y=1.35, x=mx, w=5.6, size=40, h=1.35)
        if subtitle_txt:
            builder.text(s, mx, 2.95, 5.4, 2.2, subtitle_txt, size=15, color=fg_sec, spacing=1.35)
        if c.get("image") and Path(c["image"]).is_file():
            builder.materials.add_device_mockup(s, 7.9, 1.05, 5.4, c["image"], device_type=c.get("device_type", "phone"), tag=c.get("tag", "dev"))
        else:
            builder.rect(s, 7.8, 1.05, 2.8, 5.4, fill=t.gradient("card_hi_grad"), line=t.color("border_highlight"), radius=0.40, name=f"!!{c.get('tag', 'dev')}::frame")
        builder.footer(s)
        return s

    # 16. Gallery
    if name == "gallery":
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=0.68, x=mx)
        builder.title(s, title_txt, y=1.04, x=mx, size=40)
        items = c.get("items") or [
            ("View 01", None),
            ("View 02", None),
            ("View 03", None),
        ]
        n_it = min(4, max(2, len(items)))
        gap = 0.28
        iw = (cw - gap * (n_it - 1)) / n_it
        ih = min(3.65, max(2.05, iw * 9.0 / 16.0 + 0.35))
        iy = 2.45 + max(0.0, (3.65 - ih) * 0.45)
        for gi, it in enumerate(items[:n_it]):
            cap, img = it if isinstance(it, (list, tuple)) else (str(it), None)
            gx = mx + gi * (iw + gap)
            _add_image_or_placeholder(builder, s, img, gx, iy, iw, ih, name=f"!!gal_{gi+1}", radius=0.14)
            builder.text(s, gx, iy + ih + 0.16, iw, 0.42, cap, size=13, color=fg_sec, align="c")
        builder.footer(s)
        return s

    # 17. Process Flow
    if name == "process_flow":
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=0.68, x=mx)
        builder.title(s, title_txt, y=1.04, x=mx, size=40)
        steps = c.get("steps") or [
            ("01", "Ingest", "Structured brief & facts"),
            ("02", "Direct", "Theme & layout planning"),
            ("03", "Choreograph", "Morph & motion levels"),
            ("04", "Verify", "3-tier automated QA"),
        ]
        n_st = min(5, max(2, len(steps)))
        gap = 0.34
        bw = (cw - gap * (n_st - 1)) / n_st
        for si, st in enumerate(steps[:n_st]):
            num_s, head_s, desc_s = st if len(st) >= 3 else (f"{si+1:02d}", st[0], st[1] if len(st) > 1 else "")
            bx = mx + si * (bw + gap)
            builder.rect(s, bx, 2.45, bw, 3.45, fill=t.gradient("card_grad"), line=t.color("border"), radius=0.16, name=f"!!pill{si+1}")
            builder.text(s, bx + 0.22, 2.72, bw - 0.44, 0.4, num_s, size=13, bold=True, grad=accent_grad, font=t.fonts.mono)
            builder.text(s, bx + 0.22, 3.22, bw - 0.44, 0.55, head_s, size=18, bold=True, color=fg)
            builder.text(s, bx + 0.22, 3.92, bw - 0.44, 1.7, desc_s, size=13, color=fg_sec, spacing=1.28)
            if si < n_st - 1:
                builder.line(s, bx + bw + 0.04, 4.18, bx + bw + gap - 0.04, 4.18, color=accent, w=1.5, arrow=True)
        builder.footer(s)
        return s

    # 18. Data Visualization (native editable bar geometry + explicit units & data tag)
    if name == "data_visualization":
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=0.68, x=mx)
        builder.title(s, title_txt, y=1.04, x=mx, size=38)
        series = c.get("series") or [
            ("Baseline", 68.0, "68 ms"),
            ("Method A", 45.0, "45 ms"),
            ("Proposed", 18.0, "18 ms"),
        ]
        max_v = max((float(x[1]) for x in series), default=100.0) or 100.0
        chart_x, chart_y, chart_w = mx, 2.35, 7.2
        bar_h = 0.54
        for bi, (lbl, val, val_txt) in enumerate(series[:5]):
            by = chart_y + bi * 0.86
            builder.text(s, chart_x, by, 1.9, bar_h, str(lbl), size=13.5, bold=(bi == len(series) - 1), color=fg if bi == len(series) - 1 else fg_sec, anchor="m")
            bar_w = max(0.3, (float(val) / max_v) * (chart_w - 2.9))
            is_last = bi == len(series) - 1
            builder.rect(
                s,
                chart_x + 2.0,
                by + 0.06,
                bar_w,
                bar_h - 0.12,
                fill=accent_grad if is_last else t.gradient("card_grad"),
                line=None if is_last else t.color("border"),
                radius=0.10,
                name=f"!!bar_{bi+1}",
            )
            builder.text(s, chart_x + 2.15 + bar_w, by, 1.4, bar_h, str(val_txt), size=13.5, bold=is_last, color=fg if is_last else fg_sec, font=t.fonts.mono, anchor="m")
        # Right analytical insight column (open editorial, not boxed)
        insight = c.get("insight", subtitle_txt or "Key finding summarized cleanly with measurement methodology.")
        builder.line(s, 8.65, 2.35, 8.65, 6.25, color=t.color("border"), w=1.0)
        builder.text(s, 9.0, 2.40, 3.4, 0.36, c.get("insight_title", "Key Observation"), size=16, bold=True, grad=accent_grad)
        builder.text(s, 9.0, 2.92, 3.4, 2.6, insight, size=13.5, color=fg_sec, spacing=1.35)
        if c.get("data_label"):
            builder.text(s, 9.0, 5.85, 3.4, 0.4, str(c["data_label"]), size=11, color=muted)
        builder.footer(s)
        return s

    # 19. Closing Statement
    if name == "closing_statement":
        builder.glow(s, sw * 0.5, sh * 0.46, 4.2, t.glow.primary_color, alpha=22, slot=1)
        if eyebrow_txt:
            builder.eyebrow(s, eyebrow_txt, y=2.15, x=2.0, w=sw - 4.0, align="c")
        builder.title(s, title_txt, y=2.62, x=1.4, w=sw - 2.8, h=1.6, size=52, align="c", grad=c.get("title_grad", accent_grad))
        if subtitle_txt:
            builder.text(s, 2.2, 4.45, sw - 4.4, 0.9, subtitle_txt, size=16, color=fg_sec, align="c", spacing=1.3)
        builder.footer(s)
        return s

    # 20. Section Divider
    builder.glow(s, 3.2, 3.8, 3.6, t.glow.primary_color, alpha=24, slot=1)
    sec_num = str(c.get("section_num", "01"))
    builder.text(s, mx, 1.85, 3.5, 1.6, sec_num, size=96, bold=True, grad=accent_grad, font=t.fonts.mono)
    builder.title(s, title_txt, y=3.55, x=mx, w=cw, h=1.2, size=t.type_scale.section_title)
    if subtitle_txt:
        builder.text(s, mx, 4.78, 8.5, 0.85, subtitle_txt, size=16, color=fg_sec)
    builder.footer(s)
    return s
