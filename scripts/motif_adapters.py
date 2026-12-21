"""Reusable native OOXML geometry adapters & 36-transition capability matrix for MOTIF.

Zero demo assets, zero GRAPHITE imports, zero fake actors, zero bridge slides.
All adapters operate strictly on the user's real editable shapes and pictures,
preserving names of previously bound actors and checking trajectory safety.
"""

from __future__ import annotations

import io
import math
import re
import unicodedata
from copy import deepcopy
from typing import Any

from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from .choreography_engine import list_transitions
from .replica_sync import bind_offstage_replica, bind_preview_replica, ensure_source_binding, read_binding
from .trajectory import _overlap_window

# Complete honest capability table covering all 36 catalog transition IDs.
# auto_tier: "auto_primary" | "auto_conditional" | "explicit_only"
CAPABILITY_MATRIX_36: dict[str, dict[str, Any]] = {
    "hero_to_feature": dict(number=1, category="A_subject_handoff", auto_tier="auto_primary",
        required_subjects="Text/columns or alternating left/right distinct photos", allowed_assets="0 or 1 per slide",
        content_relation="Overview to feature split or opposite-side photo swap", native_editable=True, bridge_required=False,
        shared_implementation="motif_adapters.exec_photo_bilateral_swap / exec_bilateral_split_reveal",
        fallback_rule="Falls back to multi_layer_parallax or continuous pan on collision"),
    "feature_to_detail": dict(number=2, category="A_subject_handoff", auto_tier="auto_conditional",
        required_subjects="Shared picture zooming into macro detail", allowed_assets="1 shared image",
        content_relation="Same-source photo to tighter detail view", native_editable=True, bridge_required=False,
        shared_implementation="directed_slides._Stage.photo(zoom=detail_zoom)",
        fallback_rule="Falls back to fade only if image missing or static"),
    "detail_to_overview": dict(number=3, category="A_subject_handoff", auto_tier="auto_conditional",
        required_subjects="Shared picture pulling out from detail", allowed_assets="1 shared image",
        content_relation="Macro detail back to wider overview", native_editable=True, bridge_required=False,
        shared_implementation="directed_slides._Stage.photo + crop_motion",
        fallback_rule="Falls back to infinite_pull_out"),
    "object_to_object": dict(number=4, category="A_subject_handoff", auto_tier="auto_primary",
        required_subjects="Shared verified actor (picture, phrase, or metric)", allowed_assets="0 or 1 shared",
        content_relation="Persistent subject reposition across adjacent slides", native_editable=True, bridge_required=False,
        shared_implementation="transition_planner + directed_slides.render_brief",
        fallback_rule="Falls back to fade if stationary"),
    "object_to_typography": dict(number=5, category="A_subject_handoff", auto_tier="auto_primary",
        required_subjects="Verified quantity/entity/phrase promoting to headline or hero", allowed_assets="0",
        content_relation="Inline or standalone metric/entity -> headline/hero", native_editable=True, bridge_required=False,
        shared_implementation="motif_adapters.exec_inline_metric_relay",
        fallback_rule="Falls back to bilateral split or scroll if unsafe to split inline"),
    "typography_to_object": dict(number=6, category="A_subject_handoff", auto_tier="auto_primary",
        required_subjects="Verified hero metric/entity returning into body/clause", allowed_assets="0",
        content_relation="Headline/hero -> inline or standalone value in next slide", native_editable=True, bridge_required=False,
        shared_implementation="motif_adapters.exec_inline_metric_relay",
        fallback_rule="Falls back to bilateral split or scroll if unsafe to split inline"),
    "radial_explode": dict(number=7, category="B_assembly", auto_tier="auto_primary",
        required_subjects="Single headline/summary -> 3-4 parallel columns or steps", allowed_assets="0",
        content_relation="One concept fanning out into parallel items", native_editable=True, bridge_required=False,
        shared_implementation="motif_adapters.exec_radial_fan_columns",
        fallback_rule="Falls back to stack_peel or vertical scroll"),
    "magnetic_assembly": dict(number=8, category="B_assembly", auto_tier="auto_conditional",
        required_subjects="Multiple items converging into one summary/closing", allowed_assets="0",
        content_relation="Multi-item synthesis into unified statement", native_editable=True, bridge_required=False,
        shared_implementation="motif_adapters.exec_bento_converge",
        fallback_rule="Falls back to stack_collapse"),
    "layer_separation": dict(number=9, category="B_assembly", auto_tier="explicit_only",
        required_subjects="6 registered transparent assembly plates", allowed_assets="Multi-layer transparent PNGs",
        content_relation="Hardware exploded stack", native_editable=True, bridge_required=False,
        shared_implementation="assembly.add_assembly (explicit sequence only)",
        fallback_rule="Not triggered on ordinary brief decks without registered plates"),
    "stack_peel": dict(number=10, category="B_assembly", auto_tier="auto_primary",
        required_subjects="3-4 ordered steps or cards", allowed_assets="0",
        content_relation="Sequential rollout peeling across columns", native_editable=True, bridge_required=False,
        shared_implementation="motif_adapters.exec_radial_fan_columns",
        fallback_rule="Falls back to bilateral split"),
    "stack_collapse": dict(number=11, category="B_assembly", auto_tier="auto_primary",
        required_subjects="Closing statement or single-thesis recap slide", allowed_assets="0",
        content_relation="Preceding content parts outward as closing thesis settles", native_editable=True, bridge_required=False,
        shared_implementation="motif_adapters.exec_closing_curtain_settle",
        fallback_rule="Falls back to calm vertical settle"),
    "bento_magnetic_merge": dict(number=12, category="B_assembly", auto_tier="auto_primary",
        required_subjects="Grid, comparison, or table entry slide", allowed_assets="0",
        content_relation="Content converging from distinct perimeter quadrants", native_editable=True, bridge_required=False,
        shared_implementation="motif_adapters.exec_bento_converge",
        fallback_rule="Falls back to local reflow"),
    "infinite_push_in": dict(number=13, category="C_camera_continuity", auto_tier="auto_primary",
        required_subjects="Same-source photo on consecutive slides", allowed_assets="1 shared photo",
        content_relation="Framing tightens onto focal region of same photo", native_editable=True, bridge_required=False,
        shared_implementation="directed_slides._Stage.photo + picture_moves.picture_cover",
        fallback_rule="Falls back to stationary fade if static"),
    "infinite_pull_out": dict(number=14, category="C_camera_continuity", auto_tier="auto_conditional",
        required_subjects="Same-source photo widening back out", allowed_assets="1 shared photo",
        content_relation="Detail back to full framing", native_editable=True, bridge_required=False,
        shared_implementation="directed_slides._Stage.photo + picture_moves.picture_cover",
        fallback_rule="Falls back to infinite_push_in"),
    "continuous_horizontal_pan": dict(number=15, category="C_camera_continuity", auto_tier="auto_conditional",
        required_subjects="Horizontal section switch / table boundary fallback", allowed_assets="0 or 1",
        content_relation="Intentional chapter pan (capped to avoid monotony)", native_editable=True, bridge_required=False,
        shared_implementation="directed_slides.stage_panel",
        fallback_rule="Lowest priority behind semantic & non-sweep adapters"),
    "continuous_vertical_scroll": dict(number=16, category="C_camera_continuity", auto_tier="auto_conditional",
        required_subjects="Vertical detail deepening / table boundary fallback", allowed_assets="0 or 1",
        content_relation="Intentional vertical reading scroll (capped to avoid monotony)", native_editable=True, bridge_required=False,
        shared_implementation="directed_slides.stage_panel",
        fallback_rule="Lowest priority behind semantic & non-sweep adapters"),
    "diagonal_camera_travel": dict(number=17, category="C_camera_continuity", auto_tier="auto_conditional",
        required_subjects="Same-source photo with shifted focal coordinates", allowed_assets="1 shared photo",
        content_relation="Shift focus across the same photograph", native_editable=True, bridge_required=False,
        shared_implementation="picture_moves.picture_cover + crop_motion",
        fallback_rule="Not counted as a separate motion family from pan"),
    "multi_layer_parallax": dict(number=18, category="C_camera_continuity", auto_tier="auto_primary",
        required_subjects="Distinct photo or one-side photo<->text/table boundary", allowed_assets="1 photo on 1 or both slides",
        content_relation="Foreground copy & background image move at distinct speeds/depths", native_editable=True, bridge_required=False,
        shared_implementation="motif_adapters.exec_photo_parallax_handoff",
        fallback_rule="Falls back to bilateral swap or pan on collision"),
    "orbit_camera": dict(number=19, category="C_camera_continuity", auto_tier="explicit_only",
        required_subjects="Embedded 3D GLB model", allowed_assets="GLB 3D asset",
        content_relation="Native 3D orbit rotation", native_editable=True, bridge_required=False,
        shared_implementation="native_orbit.add_orbit_pose (explicit only)",
        fallback_rule="Not triggered without GLB model"),
    "portal_zoom": dict(number=20, category="C_camera_continuity", auto_tier="auto_primary",
        required_subjects="Incoming distinct photo (non-PRISM, non-RELAY)", allowed_assets="1 incoming photo",
        content_relation="Circular aperture expansion into full photographic frame", native_editable=True, bridge_required=False,
        shared_implementation="motif_adapters.exec_photo_aperture_reveal(geometry='ellipse')",
        fallback_rule="Falls back to multi_layer_parallax on collision"),
    "device_to_fullscreen": dict(number=21, category="D_ui_device", auto_tier="explicit_only",
        required_subjects="PRISM device bezel + screen", allowed_assets="UI screenshot",
        content_relation="Software device mockup to fullscreen UI", native_editable=True, bridge_required=False,
        shared_implementation="prism / launch_scenes (PRISM/explicit only)",
        fallback_rule="Skipped on non-UI decks"),
    "fullscreen_to_device": dict(number=22, category="D_ui_device", auto_tier="explicit_only",
        required_subjects="PRISM fullscreen UI -> bezel", allowed_assets="UI screenshot",
        content_relation="Fullscreen UI back into device frame", native_editable=True, bridge_required=False,
        shared_implementation="prism / launch_scenes (PRISM/explicit only)",
        fallback_rule="Skipped on non-UI decks"),
    "cross_device_handoff": dict(number=23, category="D_ui_device", auto_tier="explicit_only",
        required_subjects="Two PRISM device screenshots", allowed_assets="UI screenshots",
        content_relation="Cross-device continuity", native_editable=True, bridge_required=False,
        shared_implementation="prism / launch_scenes (PRISM/explicit only)",
        fallback_rule="Skipped on non-UI decks"),
    "ui_element_extraction": dict(number=24, category="D_ui_device", auto_tier="explicit_only",
        required_subjects="PRISM UI region crop", allowed_assets="UI screenshot + ui_region",
        content_relation="Extract control from interface", native_editable=True, bridge_required=False,
        shared_implementation="prism_focus (PRISM/explicit only)",
        fallback_rule="Skipped without explicit ui_region"),
    "ui_element_reintegration": dict(number=25, category="D_ui_device", auto_tier="explicit_only",
        required_subjects="PRISM UI region return", allowed_assets="UI screenshot + ui_region",
        content_relation="Return control into interface", native_editable=True, bridge_required=False,
        shared_implementation="prism_focus (PRISM/explicit only)",
        fallback_rule="Skipped without explicit ui_region"),
    "wake_ripple": dict(number=26, category="D_ui_device", auto_tier="explicit_only",
        required_subjects="Interactive tap target", allowed_assets="UI screenshot + ui_tap",
        content_relation="Tap interaction ripple", native_editable=True, bridge_required=False,
        shared_implementation="prism / launch_scenes (explicit only)",
        fallback_rule="Skipped without explicit ui_tap"),
    "number_to_chart": dict(number=27, category="E_data_structure", auto_tier="auto_primary",
        required_subjects="Text naming >=2 values of next slide's native chart", allowed_assets="0",
        content_relation="Prose/metric claim -> editable chart bars", native_editable=True, bridge_required=False,
        shared_implementation="directed_slides.try_data_to_chart",
        fallback_rule="Falls back to bilateral split if values do not match"),
    "chart_to_metric": dict(number=28, category="E_data_structure", auto_tier="auto_primary",
        required_subjects="Chart slide -> metric slide sharing value+unit+label", allowed_assets="0",
        content_relation="Chart bar takeaway -> giant metric", native_editable=True, bridge_required=False,
        shared_implementation="motif_adapters.exec_chart_to_metric_relay",
        fallback_rule="Never matches mismatched chart labels (stays fade)"),
    "list_to_orbit": dict(number=29, category="E_data_structure", auto_tier="explicit_only",
        required_subjects="4 registered product parts in orbit", allowed_assets="Transparent part plates",
        content_relation="Part list -> orbital diagram", native_editable=True, bridge_required=False,
        shared_implementation="launch_scenes (explicit sequence only)",
        fallback_rule="Skipped without registered parts"),
    "grid_to_architecture": dict(number=30, category="E_data_structure", auto_tier="explicit_only",
        required_subjects="4 registered parts in exploded stack", allowed_assets="Transparent part plates",
        content_relation="Grid -> labelled architecture stack", native_editable=True, bridge_required=False,
        shared_implementation="launch_scenes (explicit sequence only)",
        fallback_rule="Skipped without registered parts"),
    "timeline_to_feature": dict(number=31, category="E_data_structure", auto_tier="explicit_only",
        required_subjects="Explicit timeline sequence + hero detail", allowed_assets="0 or 1",
        content_relation="Milestone roadmap -> detail", native_editable=True, bridge_required=False,
        shared_implementation="launch_scenes (explicit sequence only)",
        fallback_rule="Skipped on ordinary brief decks without timeline kind"),
    "architecture_to_product": dict(number=32, category="E_data_structure", auto_tier="explicit_only",
        required_subjects="Labelled component stack -> physical hero", allowed_assets="Transparent part plates",
        content_relation="Architecture -> unified product", native_editable=True, bridge_required=False,
        shared_implementation="launch_scenes (explicit sequence only)",
        fallback_rule="Skipped without registered parts"),
    "foreground_wipe": dict(number=33, category="F_advanced_reveal", auto_tier="explicit_only",
        required_subjects="Bridge slide allowed + wiper media", allowed_assets="Image + bridge",
        content_relation="Hard act wipe across bridge slide", native_editable=True, bridge_required=True,
        shared_implementation="choreography_engine.apply (explicit/bridge only)",
        fallback_rule="Forbidden on allow_bridge_slides=False single-click decks"),
    "split_gate": dict(number=34, category="F_advanced_reveal", auto_tier="auto_primary",
        required_subjects="2-column or split layout boundary (non-table text)", allowed_assets="0",
        content_relation="Left/right balanced parting & converging entry", native_editable=True, bridge_required=False,
        shared_implementation="motif_adapters.exec_bilateral_split_reveal",
        fallback_rule="Falls back to bento_magnetic_merge or scroll"),
    "accordion_reveal": dict(number=35, category="F_advanced_reveal", auto_tier="explicit_only",
        required_subjects="High-res single photo (10 sliced strips)", allowed_assets="1 photo",
        content_relation="Editorial poster reveal", native_editable=True, bridge_required=False,
        shared_implementation="picture_moves.picture_move (explicit only; strip seam risk on auto decks)",
        fallback_rule="Kept explicit-only to avoid subpixel seams on busy slides"),
    "shape_mask_expansion": dict(number=36, category="F_advanced_reveal", auto_tier="auto_primary",
        required_subjects="Incoming distinct photo (non-PRISM, non-RELAY)", allowed_assets="1 incoming photo",
        content_relation="Rounded aperture expanding into crisp rectangular photo", native_editable=True, bridge_required=False,
        shared_implementation="motif_adapters.exec_photo_aperture_reveal(geometry='roundRect')",
        fallback_rule="Falls back to multi_layer_parallax on collision"),
}

assert set(CAPABILITY_MATRIX_36.keys()) == set(list_transitions()), "CAPABILITY_MATRIX_36 must cover all 36 IDs"


def _line_units(text: str) -> float:
    return sum(1.04 if unicodedata.east_asian_width(c) in "WF" else 0.61 for c in (text or ""))


def _sh_obb(sh, dx: float = 0.0, dy: float = 0.0) -> tuple[float, float, float, float]:
    return (
        sh.left.inches + dx,
        sh.top.inches + dy,
        sh.left.inches + sh.width.inches + dx,
        sh.top.inches + sh.height.inches + dy,
    )


def _copy_shape_font_props(src_sh, dst_sh) -> None:
    """Copy basic font properties cleanly from ``src_sh`` first run onto ``dst_sh``."""
    try:
        src_p = src_sh.text_frame.paragraphs[0]
        src_r = src_p.runs[0]
        dst_p = dst_sh.text_frame.paragraphs[0]
        dst_r = dst_p.runs[0]
        if src_r.font.name:
            dst_r.font.name = src_r.font.name
        if src_r.font.size is not None:
            dst_r.font.size = src_r.font.size
        dst_r.font.bold = bool(src_r.font.bold)
        if src_r.font.color and src_r.font.color.type:
            dst_r.font.color.rgb = RGBColor.from_string(str(src_r.font.color.rgb))
        # Preserve CJK ea/cs typeface tags & eaLnBrk
        s_rpr = src_r._r.get_or_add_rPr()
        d_rpr = dst_r._r.get_or_add_rPr()
        for tag in ("a:ea", "a:cs"):
            el = s_rpr.find(qn(tag))
            if el is not None:
                old = d_rpr.find(qn(tag))
                if old is not None:
                    d_rpr.remove(old)
                d_rpr.append(deepcopy(el))
        lang = s_rpr.get("lang")
        if lang:
            d_rpr.set("lang", lang)
        s_ppr = src_p._p.find(qn("a:pPr"))
        if s_ppr is not None:
            d_ppr = dst_p._p.get_or_add_pPr()
            for attr in ("eaLnBrk", "hangingPunct"):
                val = s_ppr.get(attr)
                if val is not None:
                    d_ppr.set(attr, val)
    except Exception:
        pass


def _shape_font_pt(shape, fallback: int = 24) -> int:
    try:
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                if r.font.size is not None:
                    return max(12, int(round(r.font.size.pt)))
    except Exception:
        pass
    return fallback


def _shape_color_hex(shape, fallback: str) -> str:
    try:
        r = shape.text_frame.paragraphs[0].runs[0]
        if r.font.color and r.font.color.type:
            return str(r.font.color.rgb)
    except Exception:
        pass
    return fallback


def _shape_bold(shape) -> bool:
    try:
        return bool(shape.text_frame.paragraphs[0].runs[0].font.bold)
    except Exception:
        return True


def split_inline_quantity_shape(stage, src_shape, token: str, relay_key: str) -> tuple[Any, Any] | None:
    """Split a single-line shape containing ``token`` at start or end into 2 tight baseline boxes.

    Never duplicates characters, never inserts corner badges, and preserves exact CJK/Latin font
    styling, alignment, and editability. Returns ``(token_shape, companion_shape)`` or ``None``.
    """
    if not getattr(src_shape, "has_text_frame", False):
        return None
    if read_binding(src_shape) is not None:
        return None
    if src_shape.name.startswith("!!"):
        return None
    full_text = src_shape.text or ""
    if "\n" in full_text or "\r" in full_text:
        return None
    tok = (token or "").strip()
    if not tok:
        return None
    # Match exact token occurrences (allowing optional inner whitespace difference)
    parts = tok.split()
    pat = re.compile(r"(?<![\d.+-])" + r"\s*".join(map(re.escape, parts)) + r"(?![.\dA-Za-z])")
    hits = list(pat.finditer(full_text))
    if len(hits) != 1:
        return None
    m = hits[0]
    matched_txt = m.group(0)
    prefix = full_text[: m.start()]
    suffix = full_text[m.end():]
    if prefix.strip() and suffix.strip():
        # Mid-sentence split is harder to keep kerning-perfect across PowerPoint locales.
        return None
    if not prefix.strip() and not suffix.strip():
        return None

    pt = _shape_font_pt(src_shape, 28)
    x, y, w, h = (
        src_shape.left.inches,
        src_shape.top.inches,
        src_shape.width.inches,
        src_shape.height.inches,
    )
    # Require comfortable single-line width before splitting (prevent accidental wrapping!)
    if _line_units(full_text) * pt > (w - 0.12) * 70.0:
        return None

    color_hex = _shape_color_hex(src_shape, stage.deck.theme.color("fg"))
    is_bold = _shape_bold(src_shape)
    existing_names = {s.name for s in stage.slide.shapes}
    if relay_key in existing_names:
        return None

    def _add_piece(bx, by, bw, bh, txt, *, name, color=color_hex):
        sh = stage.deck.text(
            stage.slide,
            bx,
            by,
            bw,
            bh,
            txt,
            size=pt,
            color=color,
            bold=is_bold,
            name=name,
            align="l",
            anchor="m",
        )
        _copy_shape_font_props(src_shape, sh)
        sh.text_frame.margin_left = Inches(0.0)
        sh.text_frame.margin_right = Inches(0.0)
        sh.text_frame.margin_top = Inches(0.0)
        sh.text_frame.margin_bottom = Inches(0.0)
        sh.text_frame.word_wrap = False
        return sh

    tok_w_est = max(0.35, _line_units(matched_txt) * pt / 68.0 + 0.12)
    comp_name = f"!!inline_ctx_{stage.spec.slide_index}_{src_shape.shape_id}"

    if not prefix.strip():
        # Token at START: e.g. "4 分钟仍然太长"
        lead_pad = _line_units(prefix) * pt / 68.0 if prefix else 0.0
        tx = x + lead_pad
        tw = min(w - 0.50, tok_w_est)
        sx = tx + tw + 0.02
        sw_rem = max(0.60, x + w - sx)
        if _line_units(suffix) * pt > sw_rem * 72.0:
            return None
        tok_sh = _add_piece(tx, y, tw, h, matched_txt, name=relay_key, color=stage.accent)
        comp_sh = _add_piece(sx, y, sw_rem, h, suffix, name=comp_name)
    else:
        # Token at END: e.g. "读者平均排队 12 分钟"
        pre_w = min(w - tok_w_est - 0.04, max(0.60, _line_units(prefix.rstrip()) * pt / 68.0 + 0.10))
        if pre_w <= 0.50 or _line_units(prefix.rstrip()) * pt > pre_w * 72.0:
            return None
        tx = x + pre_w + (0.08 if prefix.endswith(" ") else 0.02)
        tw = max(tok_w_est, x + w - tx)
        if tx + tok_w_est > x + w + 0.25:
            return None
        comp_sh = _add_piece(x, y, pre_w, h, prefix.rstrip(), name=comp_name)
        tok_sh = _add_piece(tx, y, tw, h, matched_txt, name=relay_key, color=stage.accent)

    # Remove original unsplit shape cleanly now that both native pieces are placed
    sp = src_shape._element
    sp.getparent().remove(sp)
    stage.boxes[relay_key] = (tok_sh.left.inches, tok_sh.top.inches, tok_sh.width.inches, tok_sh.height.inches)
    stage.boxes[comp_name] = (comp_sh.left.inches, comp_sh.top.inches, comp_sh.width.inches, comp_sh.height.inches)
    return tok_sh, comp_sh


def compute_motif_duration_ms(
    transition_id: str,
    *,
    travel_ratio: float = 0.5,
    scale_ratio: float = 1.0,
    reading_weight: float = 1.0,
    actor_count: int = 4,
    prev_durations: list[int] | None = None,
) -> int:
    """Content-grounded transition duration based on travel, scale delta, actors & reading load.

    Deterministic (zero randomness). Avoids flat 1080 ms plateaus by reflecting the
    actual geometry & narrative weight of each transition.
    """
    base_map = {
        "object_to_typography": 840,
        "typography_to_object": 820,
        "hero_to_feature": 780,
        "split_gate": 890,
        "radial_explode": 940,
        "stack_peel": 860,
        "stack_collapse": 960,
        "bento_magnetic_merge": 920,
        "magnetic_assembly": 900,
        "multi_layer_parallax": 1020,
        "shape_mask_expansion": 980,
        "portal_zoom": 1110,
        "number_to_chart": 940,
        "chart_to_metric": 880,
        "continuous_horizontal_pan": 930,
        "continuous_vertical_scroll": 870,
        "infinite_push_in": 1040,
        "infinite_pull_out": 990,
    }
    base = base_map.get(transition_id, 880)
    dist_adj = int(round((max(0.15, min(1.3, travel_ratio)) - 0.5) * 180))
    scale_adj = int(round(min(180.0, max(0.0, math.log(max(1.0, scale_ratio))) * 130.0)))
    read_adj = int(round((max(0.7, min(1.8, reading_weight)) - 1.0) * 140))
    crowd_adj = min(90, max(0, (actor_count - 4) * 12))
    raw = base + dist_adj + scale_adj + read_adj + crowd_adj
    ms = max(620, min(1220, int(round(raw / 10) * 10)))
    # Slight cadence separation only when identical to the immediate neighbor (bounded +-60 ms)
    if prev_durations and abs(ms - prev_durations[-1]) < 40:
        alt = ms + 70 if ms <= 1060 else ms - 70
        ms = max(620, min(1220, alt))
    return ms


def _clone_text_offstage(src_stage, dst_stage, shape, dx: float, dy: float, identify_fn, *, scale: float = 1.0) -> str | None:
    """Clone one non-table shape offstage onto ``dst_stage`` preserving binding & avoiding duplicates."""
    if getattr(shape, "has_table", False):
        return None
    if not getattr(shape, "has_text_frame", False) and not (shape.name or "").startswith("!!bar_"):
        return None
    key = identify_fn(src_stage, shape)
    if key in {s.name for s in dst_stage.slide.shapes}:
        return None
    dx_emu = int(round(dx * 914400))
    dy_emu = int(round(dy * 914400))
    el = deepcopy(shape._element)
    el.xpath("./p:nvSpPr/p:cNvPr")[0].set("id", str(dst_stage.slide.shapes._next_shape_id))
    el.x = shape.left + Emu(dx_emu)
    el.y = shape.top + Emu(dy_emu)
    if abs(scale - 1.0) > 0.02:
        nw = max(1, int(round(shape.width * scale)))
        nh = max(1, int(round(shape.height * scale)))
        el.x = el.x + Emu((shape.width - nw) // 2)
        el.y = el.y + Emu((shape.height - nh) // 2)
        el.cx, el.cy = Emu(nw), Emu(nh)
    dst_stage.slide.shapes._spTree.insert_element_before(el, "p:extLst")
    dst_shape = dst_stage.slide.shapes[-1]
    bind_offstage_replica(shape, dst_shape, dx_emu=dx_emu, dy_emu=dy_emu)
    dst_stage.boxes[key] = (
        dst_shape.left.inches,
        dst_shape.top.inches,
        dst_shape.width.inches,
        dst_shape.height.inches,
    )
    return key


def _clone_pic_offstage(
    src_stage,
    dst_stage,
    pic,
    target_box: tuple[float, float, float, float],
    *,
    zoom: float = 1.0,
    geometry: str | None = None,
    extra_crop: tuple[float, float, float, float] | None = None,
) -> Any | None:
    """Add an offstage copy of ``pic`` using the SAME canonical run-scoped actor name (zero asset swap)."""
    pic_name = pic.name
    if not pic_name or pic_name in {s.name for s in dst_stage.slide.shapes}:
        return None
    blob = pic.image.blob
    x, y, w, h = target_box
    dst_pic = dst_stage.slide.shapes.add_picture(
        io.BytesIO(blob),
        Inches(x),
        Inches(y),
        width=Inches(w),
        height=Inches(h),
    )
    dst_pic.name = pic_name
    cl, ct, cr, cb = pic.crop_left, pic.crop_top, pic.crop_right, pic.crop_bottom
    if extra_crop is not None:
        cl, ct, cr, cb = extra_crop
    elif zoom > 1.01:
        vis_w = max(0.1, 1.0 - cl - cr)
        vis_h = max(0.1, 1.0 - ct - cb)
        nw = vis_w / zoom
        nh = vis_h / zoom
        cl += (vis_w - nw) / 2.0
        cr += (vis_w - nw) / 2.0
        ct += (vis_h - nh) / 2.0
        cb += (vis_h - nh) / 2.0
    dst_pic.crop_left = max(0.0, min(0.45, cl))
    dst_pic.crop_right = max(0.0, min(0.45, cr))
    dst_pic.crop_top = max(0.0, min(0.45, ct))
    dst_pic.crop_bottom = max(0.0, min(0.45, cb))
    dst_pic.rotation = float(getattr(pic, "rotation", 0.0) or 0.0)
    if geometry:
        prst = dst_pic._element.spPr.find(qn("a:prstGeom"))
        if prst is not None:
            prst.set("prst", geometry)
    dst_stage.boxes[pic_name] = target_box
    return dst_pic


def exec_inline_metric_relay(left, right, a, b, match, identify_fn, *, prev_durations=None) -> dict[str, Any] | None:
    """Relay a matched quantity inline without corner badges (uses baseline split when single-line)."""
    if match is None or match.kind != "quantity" or not match.token:
        return None
    if left.content.assets or right.content.assets:
        return None
    if left.content.must_be_static or right.content.must_be_static:
        return None

    tok = match.token
    l_idx, r_idx = left.spec.slide_index, right.spec.slide_index
    relay_key = f"!!metric_relay_{l_idx}_{r_idx}"

    def _find_sole_exact(shapes):
        hits = [s for s in shapes if getattr(s, "has_text_frame", False) and s.text.strip() == tok]
        return hits[0] if len(hits) == 1 else None

    def _find_sole_contains(shapes):
        parts = tok.split()
        pat = re.compile(r"(?<![\d.+-])" + r"\s*".join(map(re.escape, parts)) + r"(?![.\dA-Za-z])")
        hits = [s for s in shapes if getattr(s, "has_text_frame", False) and pat.search(s.text or "")]
        return hits[0] if len(hits) == 1 else None

    l_sh = left.metric_shapes.get(match.left_index) if match.left_field == "metrics" else None
    r_sh = right.metric_shapes.get(match.right_index) if match.right_field == "metrics" else None
    if l_sh is None:
        l_sh = _find_sole_exact(a)
    if r_sh is None:
        r_sh = _find_sole_exact(b)

    # Prefer inline baseline split over corner badge when embedded at start/end of a single line
    l_split_comp = None
    r_split_comp = None
    l_was_bound = l_sh is not None and read_binding(l_sh) is not None
    r_was_bound = r_sh is not None and read_binding(r_sh) is not None
    if l_was_bound and l_sh.name.startswith("!!"):
        relay_key = l_sh.name
    elif r_was_bound and r_sh.name.startswith("!!"):
        relay_key = r_sh.name

    if l_sh is None:
        cand_l = _find_sole_contains(a)
        if cand_l is not None:
            res_l = split_inline_quantity_shape(left, cand_l, tok, relay_key)
            if res_l is not None:
                l_sh, l_split_comp = res_l
    if r_sh is None:
        cand_r = _find_sole_contains(b)
        if cand_r is not None:
            res_r = split_inline_quantity_shape(right, cand_r, tok, relay_key)
            if res_r is not None:
                r_sh, r_split_comp = res_r

    if l_sh is None or r_sh is None:
        # Do NOT invent a duplicate corner chip when inline split isn't safe — let caller choose bilateral/pan
        return None
    if l_was_bound and r_was_bound and l_sh.name != r_sh.name:
        return None

    # Adopt both shapes onto the shared relay key
    for st, sh in ((left, l_sh), (right, r_sh)):
        old_nm = sh.name
        if old_nm != relay_key:
            sh.name = relay_key
            st.boxes.pop(old_nm, None)
        st.boxes[relay_key] = (sh.left.inches, sh.top.inches, sh.width.inches, sh.height.inches)

    # Bind directionally so edit-once propagates from the larger/metric source to the inline token!
    l_pt = _shape_font_pt(l_sh, 24)
    r_pt = _shape_font_pt(r_sh, 24)
    l_is_metric = match.left_field == "metrics" or l_pt >= r_pt
    if l_is_metric:
        ensure_source_binding(l_sh)
        if read_binding(r_sh) is None or r_split_comp is not None:
            bind_preview_replica(
                l_sh, r_sh, anchor_side="left",
                anchor_edge_emu=int(r_sh.left),
                max_w_emu=int(round(max(r_sh.width.inches, 2.8) * 914400)),
                base_pt=r_pt,
            )
    else:
        ensure_source_binding(r_sh)
        if read_binding(l_sh) is None or l_split_comp is not None:
            bind_preview_replica(
                r_sh, l_sh, anchor_side="right",
                anchor_edge_emu=int(l_sh.left + l_sh.width),
                max_w_emu=int(round(max(l_sh.width.inches, 2.8) * 914400)),
                base_pt=l_pt,
            )

    # Non-relay shapes part cleanly outward along non-crossing lanes (not a rigid whole-slide sweep!)
    moved_keys = [relay_key]
    l_relay_obb = _sh_obb(l_sh)
    r_relay_obb = _sh_obb(r_sh)
    out_shapes = [s for s in left.slide.shapes if int(s.shape_id) != int(l_sh.shape_id) and s.left.inches + s.width.inches > 0 and s.left.inches < left.w and (getattr(s, "has_text_frame", False) or (s.name or "").startswith("!!bar_")) and not getattr(s, "has_table", False)]
    in_shapes = [s for s in right.slide.shapes if int(s.shape_id) != int(r_sh.shape_id) and s.left.inches + s.width.inches > 0 and s.left.inches < right.w and (getattr(s, "has_text_frame", False) or (s.name or "").startswith("!!bar_")) and not getattr(s, "has_table", False)]

    def _safe_move(sh, dx, dy, is_out):
        s0, s1 = (_sh_obb(sh), _sh_obb(sh, dx, dy)) if is_out else (_sh_obb(sh, dx, dy), _sh_obb(sh))
        return _overlap_window(s0, s1, l_relay_obb, r_relay_obb) is None

    for sh in out_shapes:
        cx = sh.left.inches + sh.width.inches / 2
        candidates = [(-left.w * 0.9, 0.0), (0.0, -left.h * 0.9)] if cx <= left.w * 0.55 else [(left.w * 0.9, 0.0), (0.0, -left.h * 0.9)]
        for dx, dy in candidates:
            if _safe_move(sh, dx, dy, True):
                k = _clone_text_offstage(left, right, sh, dx, dy, identify_fn)
                if k:
                    moved_keys.append(k)
                break
    for sh in in_shapes:
        cx = sh.left.inches + sh.width.inches / 2
        candidates = [(-right.w * 0.85, 0.0), (0.0, right.h * 0.85)] if cx < right.w * 0.45 else [(right.w * 0.85, 0.0), (0.0, right.h * 0.85)]
        for dx, dy in candidates:
            if _safe_move(sh, dx, dy, False):
                k = _clone_text_offstage(right, left, sh, dx, dy, identify_fn)
                if k:
                    moved_keys.append(k)
                break

    action = "object_to_typography" if r_pt > l_pt else "typography_to_object"
    dist = math.hypot(r_sh.left.inches - l_sh.left.inches, r_sh.top.inches - l_sh.top.inches)
    sc = max(r_pt / max(1, l_pt), l_pt / max(1, r_pt))
    ms = compute_motif_duration_ms(
        action,
        travel_ratio=dist / math.hypot(left.w, left.h),
        scale_ratio=sc,
        reading_weight=right.spec.reading_weight,
        actor_count=len(moved_keys),
        prev_durations=prev_durations,
    )
    return {
        "action": action,
        "family_tag": "type_relay",
        "key": relay_key,
        "ms": ms,
        "all_keys": moved_keys,
        "timing_basis": f"inline_metric_relay:dist={dist:.1f}in,scale={sc:.2f}x({ms}ms)",
    }


def exec_bilateral_split_reveal(left, right, a, b, identify_fn, *, action="split_gate", prev_durations=None) -> dict[str, Any] | None:
    """Part outgoing left/right outward and bring incoming left/right together from opposite sides."""
    if not a or not b or left.photo_shapes or right.photo_shapes:
        return None
    l_title_free = [s for s in a if not getattr(s, "has_table", False)]
    r_title_free = [s for s in b if not getattr(s, "has_table", False)]
    if not l_title_free or not r_title_free:
        return None
    head = r_title_free[0]
    head_key = identify_fn(right, head)
    moved_keys: list[str] = []

    mid = left.w * 0.50
    for i_s, sh in enumerate(l_title_free):
        cx = sh.left.inches + sh.width.inches / 2
        if i_s == 0 and sh.top.inches < left.h * 0.35 and sh.width.inches > left.w * 0.55:
            dx, dy = 0.0, -sh.bottom if hasattr(sh, "bottom") else -(sh.top.inches + sh.height.inches + 0.65)
        elif cx < mid:
            dx, dy = -(sh.left.inches + sh.width.inches + 1.1), 0.0
        else:
            dx, dy = (left.w - sh.left.inches + 1.1), 0.0
        k = _clone_text_offstage(left, right, sh, dx, dy, identify_fn)
        if k:
            moved_keys.append(k)

    for i_s, sh in enumerate(r_title_free):
        cx = sh.left.inches + sh.width.inches / 2
        if i_s == 0 and sh.top.inches < right.h * 0.35 and sh.width.inches > right.w * 0.55:
            dx, dy = 0.0, -(sh.top.inches + sh.height.inches + 0.70)
        elif cx < mid:
            dx, dy = -(sh.left.inches + sh.width.inches + 1.15), 0.0
        else:
            dx, dy = (right.w - sh.left.inches + 1.15), 0.0
        k = _clone_text_offstage(right, left, sh, dx, dy, identify_fn)
        if k:
            moved_keys.append(k)

    if head_key not in moved_keys:
        return None
    ms = compute_motif_duration_ms(
        action,
        travel_ratio=0.58,
        reading_weight=right.spec.reading_weight,
        actor_count=len(moved_keys),
        prev_durations=prev_durations,
    )
    return {
        "action": action,
        "family_tag": "bilateral_split",
        "key": head_key,
        "ms": ms,
        "all_keys": [head_key, *(k for k in moved_keys if k != head_key)],
        "timing_basis": f"bilateral_split:{ms}ms",
    }


def exec_radial_fan_columns(left, right, a, b, identify_fn, *, action="radial_explode", prev_durations=None) -> dict[str, Any] | None:
    """Fan 3-4 parallel/ordered columns in from distinct non-collinear perimeter vectors."""
    if not a or len(b) < 3 or left.photo_shapes or right.photo_shapes:
        return None
    head = b[0]
    head_key = identify_fn(right, head)
    moved_keys: list[str] = []

    # Outgoing shapes retract slightly upward-outward around center so incoming columns fan into open stage
    for i_s, sh in enumerate(a):
        cx = sh.left.inches + sh.width.inches / 2
        if i_s == 0:
            dx, dy = 0.0, -(sh.top.inches + sh.height.inches + 0.7)
        elif cx < left.w * 0.45:
            dx, dy = -(sh.left.inches + sh.width.inches + 0.9), -0.35
        elif cx > left.w * 0.55:
            dx, dy = (left.w - sh.left.inches + 0.9), -0.35
        else:
            dx, dy = 0.0, -(sh.top.inches + sh.height.inches + 0.9)
        k = _clone_text_offstage(left, right, sh, dx, dy, identify_fn)
        if k:
            moved_keys.append(k)

    # Group incoming body shapes by horizontal column center
    k_head = _clone_text_offstage(right, left, head, 0.0, -(head.top.inches + head.height.inches + 0.75), identify_fn)
    if k_head:
        moved_keys.append(k_head)
    body = [s for s in b[1:] if not getattr(s, "has_table", False)]
    col_buckets = sorted({round((s.left.inches + s.width.inches / 2) / 1.8) for s in body})
    n_cols = max(1, len(col_buckets))
    for sh in body:
        col_i = col_buckets.index(round((sh.left.inches + sh.width.inches / 2) / 1.8))
        if n_cols == 1:
            dx, dy = 0.0, right.h - sh.top.inches + 0.6
        elif col_i == 0:
            dx, dy = -(sh.left.inches + sh.width.inches + 0.95), 0.25
        elif col_i == n_cols - 1:
            dx, dy = (right.w - sh.left.inches + 0.95), 0.25
        elif col_i == 1 and n_cols == 4:
            dx, dy = -0.35, (right.h - sh.top.inches + 0.85)
        else:
            dx, dy = 0.35, (right.h - sh.top.inches + 0.95)
        k = _clone_text_offstage(right, left, sh, dx, dy, identify_fn)
        if k:
            moved_keys.append(k)

    if head_key not in moved_keys:
        return None
    ms = compute_motif_duration_ms(
        action,
        travel_ratio=0.64,
        reading_weight=right.spec.reading_weight,
        actor_count=len(moved_keys),
        prev_durations=prev_durations,
    )
    return {
        "action": action,
        "family_tag": "choreography",
        "key": head_key,
        "ms": ms,
        "all_keys": [head_key, *(k for k in moved_keys if k != head_key)],
        "timing_basis": f"radial_fan:{ms}ms",
    }


def exec_bento_converge(left, right, a, b, identify_fn, *, action="bento_magnetic_merge", prev_durations=None) -> dict[str, Any] | None:
    """Converge incoming shapes from perimeter quadrants while outgoing parts cleanly outward (native tables untouched)."""
    if not a or not b or left.photo_shapes or right.photo_shapes:
        return None
    head = b[0]
    head_key = identify_fn(right, head)
    moved_keys: list[str] = []

    for sh in a:
        cx = sh.left.inches + sh.width.inches / 2
        cy = sh.top.inches + sh.height.inches / 2
        if cy < left.h * 0.42:
            dx, dy = (0.0, -(sh.top.inches + sh.height.inches + 0.85))
        elif cx < left.w * 0.50:
            dx, dy = -(sh.left.inches + sh.width.inches + 0.9), 0.0
        else:
            dx, dy = (left.w - sh.left.inches + 0.9), 0.0
        k = _clone_text_offstage(left, right, sh, dx, dy, identify_fn)
        if k:
            moved_keys.append(k)

    for i_s, sh in enumerate(b):
        cx = sh.left.inches + sh.width.inches / 2
        cy = sh.top.inches + sh.height.inches / 2
        if i_s == 0:
            dx, dy = 0.0, -(sh.top.inches + sh.height.inches + 0.80)
        elif cy >= right.h * 0.58:
            dx, dy = 0.0, (right.h - sh.top.inches + 0.85)
        elif cx < right.w * 0.50:
            dx, dy = -(sh.left.inches + sh.width.inches + 0.95), 0.0
        else:
            dx, dy = (right.w - sh.left.inches + 0.95), 0.0
        k = _clone_text_offstage(right, left, sh, dx, dy, identify_fn)
        if k:
            moved_keys.append(k)

    if head_key not in moved_keys:
        return None
    ms = compute_motif_duration_ms(
        action,
        travel_ratio=0.56,
        reading_weight=right.spec.reading_weight,
        actor_count=len(moved_keys),
        prev_durations=prev_durations,
    )
    return {
        "action": action,
        "family_tag": "choreography",
        "key": head_key,
        "ms": ms,
        "all_keys": [head_key, *(k for k in moved_keys if k != head_key)],
        "timing_basis": f"bento_converge:{ms}ms",
    }


def exec_closing_curtain_settle(left, right, a, b, identify_fn, *, prev_durations=None) -> dict[str, Any] | None:
    """Part preceding slide outward while closing thesis settles gently up into center (calm, restrained)."""
    if not a or not b or left.photo_shapes or right.photo_shapes:
        return None
    head = b[0]
    head_key = identify_fn(right, head)
    moved_keys: list[str] = []

    for sh in a:
        cx = sh.left.inches + sh.width.inches / 2
        if cx < left.w * 0.48:
            dx, dy = -(sh.left.inches + sh.width.inches + 1.0), 0.0
        else:
            dx, dy = (left.w - sh.left.inches + 1.0), 0.0
        k = _clone_text_offstage(left, right, sh, dx, dy, identify_fn)
        if k:
            moved_keys.append(k)

    # Closing title rises gently from lower-center with subtle 0.84x scale (zero full-canvas sweep!)
    for sh in b:
        dy = max(2.1, right.h - sh.top.inches - 0.1)
        k = _clone_text_offstage(right, left, sh, 0.0, dy, identify_fn, scale=0.84)
        if k:
            moved_keys.append(k)

    if head_key not in moved_keys:
        return None
    ms = compute_motif_duration_ms(
        "stack_collapse",
        travel_ratio=0.36,
        scale_ratio=1.19,
        reading_weight=right.spec.reading_weight,
        actor_count=len(moved_keys),
        prev_durations=prev_durations,
    )
    return {
        "action": "stack_collapse",
        "family_tag": "closing_settle",
        "key": head_key,
        "ms": ms,
        "all_keys": [head_key, *(k for k in moved_keys if k != head_key)],
        "timing_basis": f"closing_curtain_settle:{ms}ms",
    }


def exec_photo_bilateral_swap(left, right, a, b, identify_fn, *, prev_durations=None) -> dict[str, Any] | None:
    """For opposite-side distinct photos (left<->right), each photo exits/enters its own near edge."""
    if len(left.photo_shapes) != 1 or len(right.photo_shapes) != 1:
        return None
    lp, rp = left.photo_shapes[0], right.photo_shapes[0]
    if lp.name == rp.name or lp.name.startswith(("!!prism_", "!!shell_", "!!lens_")) or rp.name.startswith(("!!prism_", "!!shell_", "!!lens_")):
        return None
    if lp.name in {s.name for s in right.slide.shapes} or rp.name in {s.name for s in left.slide.shapes}:
        return None

    l_pic_left = (lp.left.inches + lp.width.inches / 2) < left.w * 0.50
    r_pic_left = (rp.left.inches + rp.width.inches / 2) < right.w * 0.50
    if l_pic_left == r_pic_left:
        return None

    # Each photo leaves/enters from its OWN near edge (opposite directions, half the travel!)
    lp_dx = -(lp.left.inches + lp.width.inches + 0.65) if l_pic_left else (left.w - lp.left.inches + 0.65)
    rp_dx = -(rp.left.inches + rp.width.inches + 0.65) if r_pic_left else (right.w - rp.left.inches + 0.65)
    lp_box = (lp.left.inches + lp_dx, lp.top.inches, lp.width.inches, lp.height.inches)
    rp_box = (rp.left.inches + rp_dx, rp.top.inches, rp.width.inches, rp.height.inches)
    _clone_pic_offstage(left, right, lp, lp_box)
    _clone_pic_offstage(right, left, rp, rp_box)

    moved_keys = [rp.name, lp.name]
    for sh in a:
        if getattr(sh, "has_text_frame", False) and sh.name not in {s.name for s in right.slide.shapes}:
            k = _clone_text_offstage(left, right, sh, -lp_dx * 0.45, -(sh.top.inches + sh.height.inches + 0.6), identify_fn)
            if k:
                moved_keys.append(k)
    for sh in b:
        if getattr(sh, "has_text_frame", False) and sh.name not in {s.name for s in left.slide.shapes}:
            k = _clone_text_offstage(right, left, sh, -rp_dx * 0.45, right.h - sh.top.inches + 0.6, identify_fn)
            if k:
                moved_keys.append(k)

    ms = compute_motif_duration_ms(
        "hero_to_feature",
        travel_ratio=0.52,
        reading_weight=right.spec.reading_weight,
        actor_count=len(moved_keys),
        prev_durations=prev_durations,
    )
    return {
        "action": "hero_to_feature",
        "family_tag": "bilateral_photo",
        "key": rp.name,
        "ms": ms,
        "all_keys": moved_keys,
        "timing_basis": f"photo_bilateral_swap:{ms}ms",
    }


def exec_photo_parallax_handoff(left, right, a, b, identify_fn, *, direction: int = -1, prev_durations=None) -> dict[str, Any] | None:
    """Multi-layer depth parallax for distinct-photo or one-side photo<->text/table boundaries.

    Background photos travel slower with subtle depth scale (0.84x / zoom 1.14->1.0),
    while foreground typography glides faster across clean non-crossing corridors.
    """
    l_pics, r_pics = left.photo_shapes, right.photo_shapes
    if len(l_pics) > 1 or len(r_pics) > 1 or (not l_pics and not r_pics):
        return None
    for p in (*l_pics, *r_pics):
        if p.name.startswith(("!!prism_", "!!shell_", "!!lens_")):
            return None
    if l_pics and r_pics and l_pics[0].name == r_pics[0].name:
        return None
    if l_pics and l_pics[0].name in {s.name for s in right.slide.shapes}:
        return None
    if r_pics and r_pics[0].name in {s.name for s in left.slide.shapes}:
        return None

    moved_keys: list[str] = []
    lead = ""
    sign = -1.0 if direction < 0 else 1.0

    # Background photo layer: slower shorter drift + subtle depth scale
    if l_pics:
        lp = l_pics[0]
        sw_f, sh_f = lp.width.inches * 0.82, lp.height.inches * 0.82
        dx_p = sign * (lp.width.inches + lp.left.inches + 0.55) if sign < 0 else (left.w - lp.left.inches + 0.55)
        dy_p = (lp.height.inches - sh_f) / 2.0
        _clone_pic_offstage(left, right, lp, (lp.left.inches + dx_p, lp.top.inches + dy_p, sw_f, sh_f), zoom=1.10)
        moved_keys.append(lp.name)
        lead = lp.name
    if r_pics:
        rp = r_pics[0]
        sw_f, sh_f = rp.width.inches * 0.86, rp.height.inches * 0.86
        dx_p = -sign * (right.w - rp.left.inches + 0.55) if sign < 0 else -(rp.left.inches + rp.width.inches + 0.55)
        dy_p = (rp.height.inches - sh_f) / 2.0
        _clone_pic_offstage(right, left, rp, (rp.left.inches + dx_p, rp.top.inches + dy_p, sw_f, sh_f), zoom=1.14)
        moved_keys.insert(0, rp.name)
        lead = rp.name

    # Foreground text layer: faster longer drift (speed ratio >= 1.45x relative to background photo!)
    for sh in a:
        if getattr(sh, "has_text_frame", False) and not getattr(sh, "has_table", False):
            dx_t = sign * left.w * 1.32
            k = _clone_text_offstage(left, right, sh, dx_t, 0.0, identify_fn)
            if k:
                moved_keys.append(k)
    for sh in b:
        if getattr(sh, "has_text_frame", False) and not getattr(sh, "has_table", False):
            dx_t = -sign * right.w * 1.32
            k = _clone_text_offstage(right, left, sh, dx_t, 0.0, identify_fn)
            if k:
                moved_keys.append(k)

    if not lead:
        return None
    ms = compute_motif_duration_ms(
        "multi_layer_parallax",
        travel_ratio=0.72,
        scale_ratio=1.18,
        reading_weight=right.spec.reading_weight,
        actor_count=len(moved_keys),
        prev_durations=prev_durations,
    )
    return {
        "action": "multi_layer_parallax",
        "family_tag": "parallax",
        "key": lead,
        "ms": ms,
        "all_keys": moved_keys,
        "timing_basis": f"photo_parallax_handoff:{ms}ms",
    }


def exec_photo_aperture_reveal(left, right, a, b, identify_fn, *, geometry: str = "roundRect", prev_durations=None) -> dict[str, Any] | None:
    """Expand an incoming photo from a compact rounded/circular lens aperture (zero asset swap)."""
    if len(right.photo_shapes) != 1 or len(left.photo_shapes) > 1:
        return None
    rp = right.photo_shapes[0]
    if rp.name.startswith(("!!prism_", "!!shell_", "!!lens_")):
        return None
    if left.photo_shapes and left.photo_shapes[0].name == rp.name:
        return None
    if rp.name in {s.name for s in left.slide.shapes}:
        return None
    if left.photo_shapes and left.photo_shapes[0].name in {s.name for s in right.slide.shapes}:
        return None

    action = "portal_zoom" if geometry == "ellipse" else "shape_mask_expansion"
    # Stage incoming photo just outside its destination edge as a compact aperture (no Slide A overlap!)
    side = min(rp.width.inches, rp.height.inches) * 0.56
    r_on_left = (rp.left.inches + rp.width.inches / 2) < right.w * 0.50
    ap_x = -side - 0.55 if r_on_left else right.w + 0.55
    ap_y = max(0.4, min(right.h - side - 0.4, rp.top.inches + (rp.height.inches - side) / 2))
    _clone_pic_offstage(
        right, left, rp,
        (ap_x, ap_y, side, side),
        zoom=1.28,
        geometry=geometry,
    )
    moved_keys = [rp.name]

    # Outgoing photo retracts cleanly upward-opposite so lanes stay calm & uncluttered
    if left.photo_shapes:
        lp = left.photo_shapes[0]
        l_on_left = (lp.left.inches + lp.width.inches / 2) < left.w * 0.50
        out_x = -(lp.width.inches + 0.8) if l_on_left else (left.w + 0.8)
        out_y = max(-lp.height.inches, lp.top.inches - 0.8)
        _clone_pic_offstage(left, right, lp, (out_x, out_y, lp.width.inches * 0.84, lp.height.inches * 0.84), zoom=1.10)
        moved_keys.append(lp.name)

    for sh in a:
        if getattr(sh, "has_text_frame", False) and not getattr(sh, "has_table", False):
            k = _clone_text_offstage(left, right, sh, 0.0, -(sh.top.inches + sh.height.inches + 0.65), identify_fn)
            if k:
                moved_keys.append(k)
    for sh in b:
        if getattr(sh, "has_text_frame", False) and not getattr(sh, "has_table", False):
            k = _clone_text_offstage(right, left, sh, 0.0, right.h - sh.top.inches + 0.65, identify_fn)
            if k:
                moved_keys.append(k)

    ms = compute_motif_duration_ms(
        action,
        travel_ratio=0.76,
        scale_ratio=max(rp.width.inches / max(0.1, side), 1.4),
        reading_weight=right.spec.reading_weight,
        actor_count=len(moved_keys),
        prev_durations=prev_durations,
    )
    return {
        "action": action,
        "family_tag": "aperture_zoom",
        "key": rp.name,
        "ms": ms,
        "all_keys": moved_keys,
        "timing_basis": f"photo_aperture_{geometry}:{ms}ms",
    }


def exec_chart_to_metric_relay(left, right, a, b, match, identify_fn, *, prev_durations=None) -> dict[str, Any] | None:
    """Reverse data relay: when a chart slide feeds a matching single-metric slide, scale the matched value up."""
    if not left.chart_bars or not right.metric_shapes or match is None or match.kind != "quantity":
        return None
    if match.right_field != "metrics":
        return None
    r_sh = right.metric_shapes.get(match.right_index)
    if r_sh is None:
        return None
    # Match strictly by value + unit against chart bars
    tok_norm = match.token.replace(" ", "").lower()
    hit = next(
        (item for item in left.chart_bars if item[1] is not None and item[3].replace(" ", "").lower() == tok_norm),
        None,
    )
    if hit is None:
        return None
    _bar, val_sh, _val, _val_text, _lbl = hit
    key = r_sh.name if r_sh.name.startswith("!!") else f"!!metric_relay_{left.spec.slide_index}_{right.spec.slide_index}"
    old_l = val_sh.name
    old_r = r_sh.name
    if old_l in {s.name for s in right.slide.shapes if int(s.shape_id) != int(r_sh.shape_id)}:
        return None
    val_sh.name = key
    r_sh.name = key
    left.boxes.pop(old_l, None)
    right.boxes.pop(old_r, None)
    left.boxes[key] = (val_sh.left.inches, val_sh.top.inches, val_sh.width.inches, val_sh.height.inches)
    right.boxes[key] = (r_sh.left.inches, r_sh.top.inches, r_sh.width.inches, r_sh.height.inches)
    ensure_source_binding(val_sh)
    moved_keys = [key]
    for sh in a:
        if int(sh.shape_id) != int(val_sh.shape_id):
            k = _clone_text_offstage(left, right, sh, -left.w * 0.9, 0.0, identify_fn)
            if k:
                moved_keys.append(k)
    for sh in b:
        if int(sh.shape_id) != int(r_sh.shape_id):
            k = _clone_text_offstage(right, left, sh, 0.0, right.h - sh.top.inches + 0.65, identify_fn)
            if k:
                moved_keys.append(k)
    ms = compute_motif_duration_ms(
        "chart_to_metric",
        travel_ratio=0.55,
        scale_ratio=max(r_sh.height.inches / max(0.2, val_sh.height.inches), 1.3),
        reading_weight=right.spec.reading_weight,
        actor_count=len(moved_keys),
        prev_durations=prev_durations,
    )
    return {
        "action": "chart_to_metric",
        "family_tag": "data_chart",
        "key": key,
        "ms": ms,
        "all_keys": moved_keys,
        "timing_basis": f"chart_to_metric:{ms}ms",
    }
