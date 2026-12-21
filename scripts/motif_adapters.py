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
from pptx.util import Emu, Inches

from .choreography_engine import list_transitions
from .replica_sync import (
    bind_offstage_replica,
    bind_preview_replica,
    ensure_source_binding,
    read_binding,
)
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
        required_subjects="Distinct photo, one-side photo<->text/table, or layered text boundary", allowed_assets="0 or 1 photo per slide",
        content_relation="Foreground copy & background layer move at distinct speeds/depths", native_editable=True, bridge_required=False,
        shared_implementation="motif_adapters.exec_photo_parallax_handoff / exec_text_parallax_glide",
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
    if _line_units(full_text) * pt > (w + 0.15) * 72.0:
        return None

    color_hex = _shape_color_hex(src_shape, stage.deck.theme.color("fg"))
    is_bold = _shape_bold(src_shape)
    existing_names = {s.name for s in stage.slide.shapes}
    if relay_key in existing_names:
        return None

    # Keep exact vertical baseline center while giving 0.03" vertical clearance from flush-stacked siblings
    # so replica_sync._reflow_preview never mistakes a flush row edge for a collision.
    if h > 0.44:
        y = y + 0.03
        h = h - 0.06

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

    tok_w_est = max(0.35, _line_units(matched_txt) * pt / 68.0 + 0.08)
    comp_name = f"!!inline_ctx_{stage.spec.slide_index}_{src_shape.shape_id}"

    if not prefix.strip():
        # Leading measurement
        lead_pad = _line_units(prefix) * pt / 68.0 if prefix else 0.0
        tx = x + lead_pad
        tw = min(w - 0.45, tok_w_est)
        sx = tx + tw + 0.02
        sw_rem = max(0.55, x + w - sx)
        if _line_units(suffix) * pt > (sw_rem + 0.15) * 72.0:
            return None
        tok_sh = _add_piece(tx, y, tw, h, matched_txt, name=relay_key, color=stage.accent)
        comp_sh = _add_piece(sx, y, sw_rem, h, suffix, name=comp_name)
    else:
        # Trailing measurement
        pre_w = min(w - tok_w_est - 0.02, max(0.55, _line_units(prefix.rstrip()) * pt / 68.0 + 0.06))
        if pre_w <= 0.45 or _line_units(prefix.rstrip()) * pt > (pre_w + 0.15) * 72.0:
            return None
        tx = x + pre_w + (0.08 if prefix.endswith(" ") else 0.02)
        tw = max(tok_w_est, x + w - tx)
        if tx + tok_w_est > x + w + 0.35:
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


def _group_obb(boxes: list[tuple[float, float, float, float]]) -> tuple[float, float, float, float]:
    return (
        min(b[0] for b in boxes),
        min(b[1] for b in boxes),
        max(b[2] for b in boxes),
        max(b[3] for b in boxes),
    )


def _obbs_overlap(a: tuple[float, float, float, float], b: tuple[float, float, float, float], pad: float = 0.0) -> bool:
    return (
        a[0] - pad < b[2]
        and a[2] + pad > b[0]
        and a[1] - pad < b[3]
        and a[3] + pad > b[1]
    )


def _dst_foreground_obbs(dst_stage) -> list[tuple[float, float, float, float]]:
    obbs: list[tuple[float, float, float, float]] = []
    for s in dst_stage.slide.shapes:
        nm = s.name or ""
        if nm.startswith(("glow_", "bg_", "!!glow", "!!prism_", "!!shell_", "!!lens_")):
            continue
        if not (getattr(s, "has_text_frame", False) or getattr(s, "has_table", False) or nm.startswith(("!!", "pic_")) or s.shape_type == 13):
            continue
        obbs.append(_sh_obb(s))
    return obbs


def _ensure_group_clear(
    dst_stage,
    target_obbs: list[tuple[float, float, float, float]],
    dx: float,
    dy: float,
    *,
    axis: str = "y",
    direction: int = -1,
    pad: float = 0.45,
) -> tuple[float, float]:
    """Shift a group delta further outward along ``axis`` until it clears every existing shape on ``dst_stage``."""
    if not target_obbs:
        return dx, dy
    existing = _dst_foreground_obbs(dst_stage)
    for _ in range(10):
        shifted = [(b[0] + dx, b[1] + dy, b[2] + dx, b[3] + dy) for b in target_obbs]
        hit = None
        for sb in shifted:
            for eb in existing:
                if _obbs_overlap(sb, eb, pad=pad):
                    hit = eb
                    break
            if hit is not None:
                break
        if hit is None:
            break
        gx0, gy0, gx1, gy1 = _group_obb(shifted)
        if axis == "y":
            dy += (hit[1] - gy1 - pad - 0.12) if direction < 0 else (hit[3] - gy0 + pad + 0.12)
        else:
            dx += (hit[0] - gx1 - pad - 0.12) if direction < 0 else (hit[2] - gx0 + pad + 0.12)
    return dx, dy


def _ensure_box_clear(
    dst_stage,
    box: tuple[float, float, float, float],
    *,
    axis: str = "x",
    direction: int = -1,
    pad: float = 0.45,
) -> tuple[float, float, float, float]:
    x, y, w, h = box
    dx, dy = _ensure_group_clear(dst_stage, [(x, y, x + w, y + h)], 0.0, 0.0, axis=axis, direction=direction, pad=pad)
    return (x + dx, y + dy, w, h)


def _has_trajectory_crossing(
    out_specs: list[tuple[tuple[float, float, float, float], tuple[float, float, float, float]]],
    in_specs: list[tuple[tuple[float, float, float, float], tuple[float, float, float, float]]],
) -> bool:
    for s0, s1 in out_specs:
        for t0, t1 in in_specs:
            if _overlap_window(s0, s1, t0, t1) is not None:
                return True
    return False


def _clone_text_offstage(
    src_stage,
    dst_stage,
    shape,
    dx: float,
    dy: float,
    identify_fn,
    *,
    scale: float = 1.0,
    scale_origin: tuple[float, float] | None = None,
) -> str | None:
    """Clone one non-table shape offstage onto ``dst_stage`` preserving binding & avoiding duplicates."""
    if getattr(shape, "has_table", False):
        return None
    if not getattr(shape, "has_text_frame", False) and not (shape.name or "").startswith("!!bar_"):
        return None
    key = identify_fn(src_stage, shape)
    if key in {s.name for s in dst_stage.slide.shapes}:
        return None
    el = deepcopy(shape._element)
    el.xpath("./p:nvSpPr/p:cNvPr")[0].set("id", str(dst_stage.slide.shapes._next_shape_id))
    if abs(scale - 1.0) > 0.02 and scale_origin is not None:
        ox, oy = scale_origin
        cx0 = shape.left.inches + shape.width.inches / 2.0
        cy0 = shape.top.inches + shape.height.inches / 2.0
        nw_in = max(0.08, shape.width.inches * scale)
        nh_in = max(0.08, shape.height.inches * scale)
        ncx = ox + (cx0 - ox) * scale + dx
        ncy = oy + (cy0 - oy) * scale + dy
        nx_emu = int(round((ncx - nw_in / 2.0) * 914400))
        ny_emu = int(round((ncy - nh_in / 2.0) * 914400))
        el.x, el.y = Emu(nx_emu), Emu(ny_emu)
        el.cx, el.cy = Emu(int(round(nw_in * 914400))), Emu(int(round(nh_in * 914400)))
        dx_emu = nx_emu - int(shape.left)
        dy_emu = ny_emu - int(shape.top)
    else:
        dx_emu = int(round(dx * 914400))
        dy_emu = int(round(dy * 914400))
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
    l_bind = read_binding(l_sh)
    r_bind = read_binding(r_sh)
    if l_is_metric:
        ensure_source_binding(l_sh)
        if r_bind is None or r_bind.get("role") != "preview" or r_split_comp is not None:
            bind_preview_replica(
                l_sh, r_sh, anchor_side="left",
                anchor_edge_emu=int(r_sh.left),
                max_w_emu=int(round(max(r_sh.width.inches, 2.8) * 914400)),
                base_pt=r_pt,
            )
    else:
        ensure_source_binding(r_sh)
        if l_bind is None or l_bind.get("role") != "preview" or l_split_comp is not None:
            bind_preview_replica(
                r_sh, l_sh, anchor_side="left",
                anchor_edge_emu=int(l_sh.left),
                max_w_emu=int(round(max(l_sh.width.inches, 2.8) * 914400)),
                base_pt=l_pt,
            )

    # Non-relay shapes exit/enter along full-clearance uniform lanes (zero edge leak, zero overlap!)
    moved_keys = [relay_key]
    l_relay_obb = _sh_obb(l_sh)
    r_relay_obb = _sh_obb(r_sh)
    out_shapes = [
        s for s in left.slide.shapes
        if int(s.shape_id) != int(l_sh.shape_id)
        and s.left.inches + s.width.inches > 0 and s.left.inches < left.w
        and s.top.inches + s.height.inches > 0 and s.top.inches < left.h
        and (getattr(s, "has_text_frame", False) or (s.name or "").startswith("!!bar_"))
        and not getattr(s, "has_table", False)
        and not (s.name or "").startswith(("glow_", "bg_", "!!glow", "!!prism_", "!!shell_", "!!lens_"))
    ]
    in_shapes = [
        s for s in right.slide.shapes
        if int(s.shape_id) != int(r_sh.shape_id)
        and s.left.inches + s.width.inches > 0 and s.left.inches < right.w
        and s.top.inches + s.height.inches > 0 and s.top.inches < right.h
        and (getattr(s, "has_text_frame", False) or (s.name or "").startswith("!!bar_"))
        and not getattr(s, "has_table", False)
        and not (s.name or "").startswith(("glow_", "bg_", "!!glow", "!!prism_", "!!shell_", "!!lens_"))
    ]

    # Plan incoming shapes first, then plan outgoing shapes against BOTH the moving relay token
    # AND all planned incoming trajectories (leaving secondary shapes unstaged only if no lane is clear).
    l_rcx = (l_relay_obb[0] + l_relay_obb[2]) / 2.0
    l_rcy = (l_relay_obb[1] + l_relay_obb[3]) / 2.0
    r_rcx = (r_relay_obb[0] + r_relay_obb[2]) / 2.0
    r_rcy = (r_relay_obb[1] + r_relay_obb[3]) / 2.0
    relay_moves_up = r_rcy < l_rcy - 0.15

    def _lane_delta(src_stage, obbs, lane: str) -> tuple[float, float, str, int]:
        gx0, gy0, gx1, gy1 = _group_obb(obbs)
        if lane == "left":
            return -max(gx1 + 0.85, src_stage.w * 1.15), 0.0, "x", -1
        if lane == "fast_left":
            return -max(gx1 + 0.85, src_stage.w * 1.60), 0.0, "x", -1
        if lane == "right":
            return max(src_stage.w - gx0 + 0.85, src_stage.w * 1.15), 0.0, "x", 1
        if lane == "fast_right":
            return max(src_stage.w - gx0 + 0.85, src_stage.w * 1.60), 0.0, "x", 1
        if lane == "up":
            return 0.0, -(gy1 + 0.85), "y", -1
        if lane == "down":
            return 0.0, (src_stage.h - gy0 + 0.85), "y", 1
        if lane == "up_left":
            return -(gx1 + 0.85), -(src_stage.h * 0.45), "x", -1
        if lane == "up_right":
            return (src_stage.w - gx0 + 0.85), -(src_stage.h * 0.45), "x", 1
        # down_right
        return (src_stage.w - gx0 + 0.85), (src_stage.h * 0.45), "x", 1

    def _traj_clear(s0, s1, obstacles) -> bool:
        return all(_overlap_window(s0, s1, o0, o1) is None for o0, o1 in obstacles)

    in_groups: dict[str, list[Any]] = {}
    in_trajs: list[tuple[tuple[float, float, float, float], tuple[float, float, float, float]]] = []
    for sh in in_shapes:
        cx = sh.left.inches + sh.width.inches / 2.0
        cy = sh.top.inches + sh.height.inches / 2.0
        prefs = ["down", "right"] if cy >= r_relay_obb[3] - 0.05 or cx < r_rcx else ["right", "down"]
        s_obb = _sh_obb(sh)
        chosen = None
        for lane in prefs:
            dx, dy, _, _ = _lane_delta(right, [s_obb], lane)
            if _traj_clear(_sh_obb(sh, dx, dy), s_obb, [(l_relay_obb, r_relay_obb)]):
                chosen = lane
                break
        if chosen is not None:
            in_groups.setdefault(chosen, []).append(sh)

    staged_in: list[tuple[Any, float, float]] = []
    for lane, grp in in_groups.items():
        obbs = [_sh_obb(s) for s in grp]
        dx, dy, axis, d = _lane_delta(right, obbs, lane)
        dx, dy = _ensure_group_clear(left, obbs, dx, dy, axis=axis, direction=d, pad=0.45)
        for sh in grp:
            s_obb = _sh_obb(sh)
            s0 = _sh_obb(sh, dx, dy)
            if _traj_clear(s0, s_obb, [(l_relay_obb, r_relay_obb)]):
                staged_in.append((sh, dx, dy))
                in_trajs.append((s0, s_obb))

    for sh, dx, dy in staged_in:
        k = _clone_text_offstage(right, left, sh, dx, dy, identify_fn)
        if k:
            moved_keys.append(k)

    out_trajs: list[tuple[tuple[float, float, float, float], tuple[float, float, float, float]]] = []
    all_out_cands = ["left", "up", "right", "fast_left", "fast_right", "down_right", "up_left", "up_right"]
    # Keep uniform lane per preference bucket when safe; otherwise pick first crossing-free lane.
    for sh in out_shapes:
        cx = sh.left.inches + sh.width.inches / 2.0
        if sh.top.inches + sh.height.inches <= l_relay_obb[1] + 0.05:
            prefs = ["up", "left", "up_left", "up_right", "right", "fast_left", "fast_right", "down_right"]
        elif sh.top.inches >= l_relay_obb[3] - 0.05:
            prefs = ["right", "fast_right", "down_right", "left", "fast_left", "up", "up_left", "up_right"]
        elif sh.left.inches >= l_relay_obb[2] - 0.05:
            prefs = ["right", "fast_right", "up_right", "down_right", "up", "left", "fast_left", "up_left"]
        elif cx <= l_rcx or not relay_moves_up:
            prefs = ["left", "fast_left", "up_left", "up", "right", "fast_right", "up_right", "down_right"]
        else:
            prefs = all_out_cands
        s_obb = _sh_obb(sh)
        obstacles = [(l_relay_obb, r_relay_obb), *in_trajs, *out_trajs]
        chosen_dx_dy = None
        for lane in prefs:
            dx, dy, axis, d = _lane_delta(left, [s_obb], lane)
            dx, dy = _ensure_group_clear(right, [s_obb], dx, dy, axis=axis, direction=d, pad=0.45)
            s1 = _sh_obb(sh, dx, dy)
            if _traj_clear(s_obb, s1, obstacles):
                chosen_dx_dy = (dx, dy, s1)
                break
        if chosen_dx_dy is not None:
            dx, dy, s1 = chosen_dx_dy
            k = _clone_text_offstage(left, right, sh, dx, dy, identify_fn)
            if k:
                moved_keys.append(k)
                out_trajs.append((s_obb, s1))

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


def _visible_movable_non_table(shapes, stage) -> list[Any]:
    return [
        s for s in shapes
        if not getattr(s, "has_table", False)
        and (getattr(s, "has_text_frame", False) or (s.name or "").startswith("!!bar_"))
        and not (s.name or "").startswith(("glow_", "bg_", "!!glow", "!!prism_", "!!shell_", "!!lens_"))
        and s.left.inches + s.width.inches > 0 and s.left.inches < stage.w
        and s.top.inches + s.height.inches > 0 and s.top.inches < stage.h
    ]


def exec_bilateral_split_reveal(left, right, a, b, identify_fn, *, action="split_gate", prev_durations=None) -> dict[str, Any] | None:
    """Vertical-axis quadrant separation (OUT=TOP, IN=BOTTOM) with uniform bilateral horizontal parting."""
    l_items = _visible_movable_non_table(a, left)
    r_items = _visible_movable_non_table(b, right)
    if not l_items or not r_items or left.photo_shapes or right.photo_shapes:
        return None
    head = r_items[0]
    head_key = identify_fn(right, head)
    moved_keys: list[str] = []

    def _plan_bilateral(items, src, dst, sign, spread):
        # Keep the headline in view while the columns part to either side.
        # All rows on a side share a displacement to preserve their alignment.
        split = src.w / 2
        edges = _group_obb([_sh_obb(s) for s in items])
        dy = -(edges[3]+.14) if sign < 0 else src.h-edges[1]+.14
        plans = []
        for sh in items:
            x, _, x1, _ = _sh_obb(sh)
            if x < split < x1 and sh.width.inches > src.w * .55:
                dx = 0.
            else:
                dx = (-spread if (x+x1)/2 < split else spread) * src.w
            plans.append((sh, dx, dy))
        _, extra = _ensure_group_clear(dst, [_sh_obb(*row) for row in plans], 0, 0,
                                       axis="y", direction=sign, pad=.12)
        return [(sh, dx, dy+extra) for sh, dx, dy in plans]

    # On a two-column page, part the sides horizontally. Delay the opening
    # of the incoming columns only as far as collision clearance requires.
    incoming = _plan_bilateral(r_items, right, left, 1, .18 if action == "split_gate" else .66)
    outgoing = _plan_bilateral(l_items, left, right, -1, .85)
    if action == "split_gate":
        sides = {-1: [], 1: []}
        central = []
        for sh in l_items:
            x, _, x1, _ = _sh_obb(sh)
            if x < left.w/2 < x1 and sh.width.inches > left.w * .55:
                central.append(sh)
            else:
                sides[-1 if (x+x1) < left.w else 1].append(sh)
        if all(sides.values()):
            for lift in (0., .26, .48):
                trial = []
                for sign, group in sides.items():
                    x, _, x1, _ = _group_obb([_sh_obb(sh) for sh in group])
                    dx = -x1-.15 if sign < 0 else left.w-x+.15
                    dx, dy = _ensure_group_clear(right, [_sh_obb(sh) for sh in group], dx, -lift*left.h,
                                                 axis="x", direction=sign, pad=.12)
                    trial.extend((sh, dx, dy) for sh in group)
                if central:
                    trial.extend(_plan_bilateral(central, left, right, -1, 0))
                paths = [(_sh_obb(sh), _sh_obb(sh, dx, dy)) for sh, dx, dy in trial]
                paths.extend((_sh_obb(sh, dx, dy), _sh_obb(sh)) for sh, dx, dy in incoming)
                if not any(_has_trajectory_crossing([path], paths[i+1:]) for i, path in enumerate(paths)):
                    outgoing = trial
                    break
    out_plan, in_plan = outgoing, incoming
    for sh, dx, dy in out_plan:
        k = _clone_text_offstage(left, right, sh, dx, dy, identify_fn)
        if k:
            moved_keys.append(k)
    for sh, dx, dy in in_plan:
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
    """Vertical-axis quadrant separation (OUT=TOP, IN=BOTTOM) fanning 3-4 columns along diverging vectors."""
    l_items = _visible_movable_non_table(a, left)
    r_items = _visible_movable_non_table(b, right)
    if not l_items or len(r_items) < 3 or left.photo_shapes or right.photo_shapes:
        return None
    head = r_items[0]
    head_key = identify_fn(right, head)
    moved_keys: list[str] = []

    # If both layouts have a clean title band, peel the step columns in
    # reading order while the headings pass in the opposite direction.
    titles = [l_items[0], head]
    rows = l_items[1:] + r_items[1:]
    if (action == "stack_peel" and len(l_items) > 1 and
            max(s.top + s.height for s in titles) <= min(s.top for s in rows)):
        for src, dst, items, sign in ((left, right, l_items, -1), (right, left, r_items, 1)):
            for group, direction in ((items[:1], -sign), (items[1:], sign)):
                boxes = [_sh_obb(sh) for sh in group]
                x, _, x1, _ = _group_obb(boxes)
                dx = -x1-.14 if direction < 0 else src.w-x+.14
                dx, _ = _ensure_group_clear(dst, boxes, dx, 0, axis="x", direction=direction, pad=.12)
                columns = sorted({round(sh.left.inches, 1) for sh in group})
                for sh in group:
                    col = columns.index(round(sh.left.inches, 1))
                    offset = dx + col * src.w * .14 if direction > 0 and src is right else dx
                    k = _clone_text_offstage(src, dst, sh, offset, 0., identify_fn)
                    if k:
                        moved_keys.append(k)
        ms = compute_motif_duration_ms(action, travel_ratio=1., reading_weight=right.spec.reading_weight,
                                       actor_count=len(moved_keys), prev_durations=prev_durations)
        return {"action": action, "family_tag": "choreography", "key": head_key, "all_keys": moved_keys,
                "ms": ms, "timing_basis": f"ordered_counterflow:{ms}ms"}

    _, _, _, out_gy1 = _group_obb([_sh_obb(s) for s in l_items])
    dy_out_base = -(out_gy1 + .14)
    aspect_l = left.w / max(1.0, left.h)
    out_fan_dx = min(left.w * .68, abs(dy_out_base) * aspect_l)
    out_plan: list[tuple[Any, float, float]] = []
    for i_s, sh in enumerate(l_items):
        cx = sh.left.inches + sh.width.inches / 2.0
        if i_s == 0:
            dx = 0.
        elif cx < left.w * 0.45:
            dx = -out_fan_dx
        elif cx > left.w * 0.55:
            dx = out_fan_dx
        else:
            dx = out_fan_dx * 0.85
        out_plan.append((sh, dx, dy_out_base))

    _, in_gy0, _, _ = _group_obb([_sh_obb(s) for s in r_items])
    dy_in_base = right.h - in_gy0 + .14
    aspect_r = right.w / max(1.0, right.h)
    in_fan_step = max(right.w * 0.82, abs(dy_in_base) * aspect_r * 1.15)
    body = r_items[1:]
    col_buckets = sorted({round((s.left.inches + s.width.inches / 2.0) / 1.8) for s in body})
    n_cols = max(1, len(col_buckets))
    center_idx = (n_cols - 1) / 2.0
    in_plan: list[tuple[Any, float, float]] = [(head, 0., dy_in_base)]
    for sh in body:
        col_i = col_buckets.index(round((sh.left.inches + sh.width.inches / 2.0) / 1.8))
        raw_d = col_i - center_idx
        if action == "stack_peel":
            # Later columns have farther to travel before reaching the viewport.
            in_plan.append((sh, 0., dy_in_base + col_i * right.h * .23))
        else:
            in_plan.append((sh, raw_d * in_fan_step, dy_in_base))

    out_shifted = [_sh_obb(s, dx, dy) for s, dx, dy in out_plan]
    in_shifted = [_sh_obb(s, dx, dy) for s, dx, dy in in_plan]
    _, extra_dy_out = _ensure_group_clear(right, out_shifted, 0.0, 0.0, axis="y", direction=-1, pad=0.45)
    _, extra_dy_in = _ensure_group_clear(left, in_shifted, 0.0, 0.0, axis="y", direction=1, pad=0.45)

    for sh, dx, dy in out_plan:
        k = _clone_text_offstage(left, right, sh, dx, dy + extra_dy_out, identify_fn)
        if k:
            moved_keys.append(k)
    for sh, dx, dy in in_plan:
        k = _clone_text_offstage(right, left, sh, dx, dy + extra_dy_in, identify_fn)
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
    """Horizontal-axis quadrant separation (OUT=LEFT, IN=RIGHT) with subtle vertical top/bottom fan."""
    l_items = _visible_movable_non_table(a, left)
    r_items = _visible_movable_non_table(b, right)
    if not l_items or not r_items or left.photo_shapes or right.photo_shapes:
        return None
    head = r_items[0]
    head_key = identify_fn(right, head)
    moved_keys: list[str] = []

    _, _, out_gx1, _ = _group_obb([_sh_obb(s) for s in l_items])
    dx_out_base = -(out_gx1 + .10)
    out_dy_mag = 0. if left.table_shapes else left.h * .76
    out_plan: list[tuple[Any, float, float]] = []
    for sh in l_items:
        cy = sh.top.inches + sh.height.inches / 2.0
        dy = -out_dy_mag if cy < left.h * 0.45 else out_dy_mag
        out_plan.append((sh, dx_out_base, dy))

    in_gx0, _, _, _ = _group_obb([_sh_obb(s) for s in r_items])
    dx_in_base = right.w - in_gx0 + .10
    # Native tables appear independently of the Morph text. Keep the
    # incoming title on its own row throughout, including the midpoint.
    in_dy_mag = 0. if right.table_shapes else right.h * .72
    in_plan: list[tuple[Any, float, float]] = []
    for sh in r_items:
        cy = sh.top.inches + sh.height.inches / 2.0
        dy = -in_dy_mag if cy < right.h * 0.45 else in_dy_mag
        in_plan.append((sh, dx_in_base, dy))

    out_shifted = [_sh_obb(s, dx, dy) for s, dx, dy in out_plan]
    in_shifted = [_sh_obb(s, dx, dy) for s, dx, dy in in_plan]
    extra_dx_out, _ = _ensure_group_clear(right, out_shifted, 0.0, 0.0, axis="x", direction=-1, pad=0.45)
    extra_dx_in, _ = _ensure_group_clear(left, in_shifted, 0.0, 0.0, axis="x", direction=1, pad=0.45)

    for sh, dx, dy in out_plan:
        k = _clone_text_offstage(left, right, sh, dx + extra_dx_out, dy, identify_fn)
        if k:
            moved_keys.append(k)
    for sh, dx, dy in in_plan:
        k = _clone_text_offstage(right, left, sh, dx + extra_dx_in, dy, identify_fn)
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


def exec_text_parallax_glide(left, right, a, b, identify_fn, *, prev_durations=None) -> dict[str, Any] | None:
    """Pure-text layered depth parallax (OUT=LEFT, IN=RIGHT) with guaranteed zero vertical overlap between speed tiers."""
    l_items = _visible_movable_non_table(a, left)
    r_items = _visible_movable_non_table(b, right)
    if not l_items or not r_items or left.photo_shapes or right.photo_shapes:
        return None
    if len(l_items) < 2 and len(r_items) < 2:
        return None

    head = r_items[0]
    head_key = identify_fn(right, head)
    moved_keys: list[str] = []

    def _split_non_overlapping_bands(items):
        if len(items) < 2:
            return items, []
        ordered = sorted(items, key=lambda s: (s.top.inches, s.left.inches))
        best_idx = 1
        found = False
        for idx in range(1, len(ordered)):
            top_bot = max(s.top.inches + s.height.inches for s in ordered[:idx])
            bot_top = min(s.top.inches for s in ordered[idx:])
            if bot_top >= top_bot - 0.02:
                best_idx = idx
                found = True
                break
        if not found:
            return ordered, []
        return ordered[:best_idx], ordered[best_idx:]

    l_top, l_bot = _split_non_overlapping_bands(l_items)
    r_top, r_bot = _split_non_overlapping_bands(r_items)
    if not l_bot and not r_bot:
        return None

    # Where both layouts share a horizontal gutter, let the two bands
    # pass in opposite directions. A band never cuts through its neighbour.
    counter = bool(l_bot and r_bot) and (
        max(s.top.inches + s.height.inches for s in l_top + r_top)
        <= min(s.top.inches for s in l_bot + r_bot) + .001
    )
    for src, dst, top, bottom, sign in (
        (left, right, l_top, l_bot, -1), (right, left, r_top, r_bot, 1)
    ):
        for band, heading in ((top, True), (bottom, False)):
            if not band:
                continue
            direction = -sign if counter and heading else sign
            boxes = [_sh_obb(sh) for sh in band]
            x, _, x1, _ = _group_obb(boxes)
            travel = (x1 if direction < 0 else src.w - x) + .12
            if heading and bottom and not counter:
                travel *= 1.48
            dx, _ = _ensure_group_clear(dst, boxes, direction * travel, 0, axis="x",
                                        direction=direction, pad=.12)
            for sh in band:
                k = _clone_text_offstage(src, dst, sh, dx, 0, identify_fn)
                if k:
                    moved_keys.append(k)

    if head_key not in moved_keys:
        return None
    ms = compute_motif_duration_ms(
        "multi_layer_parallax",
        travel_ratio=0.70,
        reading_weight=right.spec.reading_weight,
        actor_count=len(moved_keys),
        prev_durations=prev_durations,
    )
    return {
        "action": "multi_layer_parallax",
        "family_tag": "parallax",
        "key": head_key,
        "ms": ms,
        "all_keys": [head_key, *(k for k in moved_keys if k != head_key)],
        "timing_basis": f"text_parallax_glide:{ms}ms",
    }


def exec_closing_curtain_settle(left, right, a, b, identify_fn, *, prev_durations=None) -> dict[str, Any] | None:
    """Part preceding slide cleanly into TOP while closing thesis settles from BOTTOM scaled around group center."""
    l_items = _visible_movable_non_table(a, left)
    r_items = _visible_movable_non_table(b, right)
    if not l_items or not r_items or left.photo_shapes or right.photo_shapes:
        return None
    head = r_items[0]
    head_key = identify_fn(right, head)
    moved_keys: list[str] = []

    _, _, _, out_gy1 = _group_obb([_sh_obb(s) for s in l_items])
    dy_out_base = -(out_gy1 + .14)
    aspect_l = left.w / max(1.0, left.h)
    part_dx = min(left.w * .48, abs(dy_out_base) * aspect_l * .85)
    out_plan: list[tuple[Any, float, float]] = []
    for sh in l_items:
        cx = sh.left.inches + sh.width.inches / 2.0
        dx = -part_dx if cx < left.w * 0.48 else part_dx
        out_plan.append((sh, dx, dy_out_base))

    # Scale incoming closing group around its shared group center (preserves spacing, zero overlap, zero straddle!)
    gx0, gy0, gx1, gy1 = _group_obb([_sh_obb(s) for s in r_items])
    gcx, gcy = (gx0 + gx1) / 2.0, (gy0 + gy1) / 2.0
    scale = 0.80
    scaled_top = gcy + (gy0 - gcy) * scale
    dy_in_base = right.h - scaled_top + .12

    def _scaled_obb(sh, dy_add: float):
        cx0 = sh.left.inches + sh.width.inches / 2.0
        cy0 = sh.top.inches + sh.height.inches / 2.0
        nw = sh.width.inches * scale
        nh = sh.height.inches * scale
        ncx = gcx + (cx0 - gcx) * scale
        ncy = gcy + (cy0 - gcy) * scale + dy_add
        return (ncx - nw / 2.0, ncy - nh / 2.0, ncx + nw / 2.0, ncy + nh / 2.0)

    out_shifted = [_sh_obb(s, dx, dy) for s, dx, dy in out_plan]
    in_shifted = [_scaled_obb(s, dy_in_base) for s in r_items]
    _, extra_dy_out = _ensure_group_clear(right, out_shifted, 0.0, 0.0, axis="y", direction=-1, pad=0.45)
    _, extra_dy_in = _ensure_group_clear(left, in_shifted, 0.0, 0.0, axis="y", direction=1, pad=0.45)

    for sh, dx, dy in out_plan:
        k = _clone_text_offstage(left, right, sh, dx, dy + extra_dy_out, identify_fn)
        if k:
            moved_keys.append(k)
    for sh in r_items:
        k = _clone_text_offstage(
            right, left, sh, 0.0, dy_in_base + extra_dy_in, identify_fn,
            scale=scale, scale_origin=(gcx, gcy),
        )
        if k:
            moved_keys.append(k)

    if head_key not in moved_keys:
        return None
    ms = compute_motif_duration_ms(
        "stack_collapse",
        travel_ratio=0.38,
        scale_ratio=1.16,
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

    l_pic_left = (lp.left.inches + lp.width.inches / 2.0) < left.w * 0.50
    r_pic_left = (rp.left.inches + rp.width.inches / 2.0) < right.w * 0.50
    if l_pic_left == r_pic_left:
        return None

    # Two independent columns. Both pictures meet near the upper edge
    # while their corresponding text columns pass below, in counter-motion.
    lanes = []
    for src, dst, pic, items, on_left in (
        (left, right, lp, a, l_pic_left), (right, left, rp, b, r_pic_left)
    ):
        width, height = pic.width.inches, pic.height.inches
        x = pic.left.inches + (-.36 if on_left else .36) * width
        box = _ensure_box_clear(dst, (x, -height-.12, width, height), axis="y", direction=-1, pad=.12)
        text = [s for s in _visible_movable_non_table(items, src)
                if not s.name.startswith("!!") or s.name not in dst.boxes]
        if not text:
            return None
        dy = src.h - min(s.top.inches for s in text) + .12
        _, dy = _ensure_group_clear(dst, [_sh_obb(s) for s in text], 0, dy, axis="y", direction=1, pad=.12)
        xx, yy, ww, hh = box
        paths = [(_sh_obb(pic), (xx, yy, xx+ww, yy+hh))]
        paths.extend((_sh_obb(sh), _sh_obb(sh, 0, dy)) for sh in text)
        lanes.append((src, dst, pic, box, text, dy, paths))
    if _has_trajectory_crossing(lanes[0][-1], [(end, start) for start, end in lanes[1][-1]]):
        return None
    moved_keys = [rp.name, lp.name]
    for src, dst, pic, box, text, dy, _ in lanes:
        _clone_pic_offstage(src, dst, pic, box)
        for sh in text:
            k = _clone_text_offstage(src, dst, sh, 0, dy, identify_fn)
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
    """Multi-layer depth parallax for distinct-photo or one-side photo<->text/table boundaries."""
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

    # Try two lateral lanes, then vertical lanes. Move the photo through
    # the centre where possible, with copy travelling ahead / behind it.
    # Estimate the complete motion before adding shapes to either slide.
    def plan(src, dst, shapes, axis, sign):
        lane = []
        pic = src.photo_shapes[0] if src.photo_shapes else None
        text = [s for s in _visible_movable_non_table(shapes, src)
                if not s.name.startswith("!!") or s.name not in dst.boxes]
        span = src.w if axis == "x" else src.h
        if pic is not None:
            x, y, x1, y1 = _sh_obb(pic)
            w, h = (x1 - x) * .78, (y1 - y) * .78
            px, py = (x + x1 - w) / 2, (y + y1 - h) / 2
            if axis == "x":
                px = span + .14 if sign > 0 else -w - .14
            else:
                py = span + .14 if sign > 0 else -h - .14
            box = _ensure_box_clear(dst, (px, py, w, h), axis=axis, direction=sign, pad=.12)
            xx, yy, ww, hh = box
            lane.append((pic, _sh_obb(pic), (xx, yy, xx+ww, yy+hh), box))
        if text:
            i = 0 if axis == "x" else 1
            group = [_sh_obb(s) for s in text]
            low, high = min(b[i] for b in group), max(b[i+2] for b in group)
            delta = max((span - low if sign > 0 else high) + .16, span * 1.08) * sign
            dx, dy = _ensure_group_clear(dst, group, delta if i == 0 else 0, delta if i else 0,
                                         axis=axis, direction=sign, pad=.12)
            lane.extend((sh, _sh_obb(sh), _sh_obb(sh, dx, dy), (dx, dy)) for sh in text)
        return lane

    def valid(lane, reverse=False):
        return [(end, start) if reverse else (start, end) for _, start, end, _ in lane]

    sign = -1 if direction < 0 else 1
    if l_pics:
        sign = 1 if l_pics[0].left.inches < left.w * .25 else -1
    elif r_pics:
        sign = -1 if r_pics[0].left.inches < right.w * .25 else 1
    for axis, travel in (("x", sign), ("x", -sign), ("y", -1), ("y", 1)):
        outgoing = plan(left, right, a, axis, travel)
        incoming = plan(right, left, b, axis, -travel)
        paths = valid(outgoing) + valid(incoming, True)
        if not any(_has_trajectory_crossing([path], paths[i+1:]) for i, path in enumerate(paths)):
            break
    else:
        return None

    moved_keys = []
    lead = (r_pics or l_pics)[0].name
    for src, dst, lane in ((left, right, outgoing), (right, left, incoming)):
        for sh, _, _, target in lane:
            if len(target) == 4:
                _clone_pic_offstage(src, dst, sh, target)
                moved_keys.append(sh.name)
            else:
                key = _clone_text_offstage(src, dst, sh, *target, identify_fn)
                if key:
                    moved_keys.append(key)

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
    # Preserve natural photo aspect ratio (zero IMAGE_ASPECT_DISTORTION!) and keep OUT=TOP / IN=BOTTOM
    # so outgoing and incoming photos/text never cross mid-flight!
    ap_w = rp.width.inches * 0.56
    ap_h = rp.height.inches * 0.56
    ap_x = rp.left.inches + (rp.width.inches - ap_w) / 2.0
    ap_y = right.h + 0.85
    ap_box = _ensure_box_clear(left, (ap_x, ap_y, ap_w, ap_h), axis="y", direction=1)
    _clone_pic_offstage(
        right, left, rp,
        ap_box,
        zoom=1.24,
        geometry=geometry,
    )
    moved_keys = [rp.name]

    if left.photo_shapes:
        lp = left.photo_shapes[0]
        lw_out, lh_out = lp.width.inches * 0.84, lp.height.inches * 0.84
        out_x = lp.left.inches + (lp.width.inches - lw_out) / 2.0
        out_y = -(lh_out + 0.85)
        out_box = _ensure_box_clear(right, (out_x, out_y, lw_out, lh_out), axis="y", direction=-1)
        _clone_pic_offstage(left, right, lp, out_box, zoom=1.08)
        moved_keys.append(lp.name)

    l_txt = [s for s in _visible_movable_non_table(a, left) if not s.name.startswith("!!") or s.name not in {sh.name for sh in right.slide.shapes}]
    r_txt = [s for s in _visible_movable_non_table(b, right) if not s.name.startswith("!!") or s.name not in {sh.name for sh in left.slide.shapes}]
    if l_txt:
        _, _, _, gy1 = _group_obb([_sh_obb(s) for s in l_txt])
        dy_out = -(gy1 + 0.85)
        _, ex = _ensure_group_clear(right, [_sh_obb(s, 0.0, dy_out) for s in l_txt], 0.0, 0.0, axis="y", direction=-1, pad=0.45)
        for sh in l_txt:
            k = _clone_text_offstage(left, right, sh, 0.0, dy_out + ex, identify_fn)
            if k:
                moved_keys.append(k)
    if r_txt:
        _, gy0, _, _ = _group_obb([_sh_obb(s) for s in r_txt])
        dy_in = right.h - gy0 + 0.85
        _, ex = _ensure_group_clear(left, [_sh_obb(s, 0.0, dy_in) for s in r_txt], 0.0, 0.0, axis="y", direction=1, pad=0.45)
        for sh in r_txt:
            k = _clone_text_offstage(right, left, sh, 0.0, dy_in + ex, identify_fn)
            if k:
                moved_keys.append(k)

    ms = compute_motif_duration_ms(
        action,
        travel_ratio=0.76,
        scale_ratio=max(rp.width.inches / max(0.1, ap_w), 1.4),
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
    out_other = [s for s in _visible_movable_non_table(a, left) if int(s.shape_id) != int(val_sh.shape_id)]
    in_other = [s for s in _visible_movable_non_table(b, right) if int(s.shape_id) != int(r_sh.shape_id)]
    if out_other:
        _, _, gx1, _ = _group_obb([_sh_obb(s) for s in out_other])
        dx_out = -(gx1 + 0.85)
        ex, _ = _ensure_group_clear(right, [_sh_obb(s, dx_out, 0.0) for s in out_other], 0.0, 0.0, axis="x", direction=-1, pad=0.45)
        for sh in out_other:
            k = _clone_text_offstage(left, right, sh, dx_out + ex, 0.0, identify_fn)
            if k:
                moved_keys.append(k)
    if in_other:
        _, gy0, _, _ = _group_obb([_sh_obb(s) for s in in_other])
        dy_in = right.h - gy0 + 0.85
        _, ex = _ensure_group_clear(left, [_sh_obb(s, 0.0, dy_in) for s in in_other], 0.0, 0.0, axis="y", direction=1, pad=0.45)
        for sh in in_other:
            k = _clone_text_offstage(right, left, sh, 0.0, dy_in + ex, identify_fn)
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
