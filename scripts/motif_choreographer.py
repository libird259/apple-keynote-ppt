"""Window-aware MOTIF choreographer selecting among existing catalog transitions.

Never uses randomness, never adds a 37th transition, never injects demo assets or
fake actors, and never renames already-bound shapes across adjacent boundaries.
Records every evaluated candidate (score, family, elimination reason) on the beat.
"""

from __future__ import annotations

from typing import Any

from .layout_candidates import parse_ordered_steps
from .motif_adapters import (
    CAPABILITY_MATRIX_36,
    compute_motif_duration_ms,
    exec_bento_converge,
    exec_bilateral_split_reveal,
    exec_chart_to_metric_relay,
    exec_closing_curtain_settle,
    exec_inline_metric_relay,
    exec_photo_aperture_reveal,
    exec_photo_bilateral_swap,
    exec_photo_parallax_handoff,
    exec_radial_fan_columns,
    exec_text_parallax_glide,
)


def _observed_bucket(family_tag: str) -> str:
    if family_tag in ("bilateral_split", "choreography", "closing_settle", "bilateral_photo"):
        return "convergent_or_divergent"
    if family_tag == "parallax":
        return "parallax"
    if family_tag in ("type_relay", "metric_relay", "entity_relay"):
        return "type_relay"
    if family_tag == "aperture_zoom":
        return "crop_or_scale_camera"
    if family_tag in ("act_pan_x", "deepen_scroll_y", "dual_photo_handoff", "text_photo_x", "text_photo_y"):
        return "sweep"
    return family_tag


def _score_candidate(
    tid: str,
    family_tag: str,
    base_fit: float,
    *,
    is_sweep: bool,
    history: list[str],
    used_actions: list[str],
    prev_durations: list[int],
    est_ms: int,
) -> float:
    score = base_fit
    buckets = [_observed_bucket(h) for h in history]
    cand_bucket = _observed_bucket(family_tag)
    sweep_count = sum(1 for b in buckets if b == "sweep")

    if not is_sweep:
        score += 0.24
    else:
        # Allow a single intentional calm sweep after >= 3 non-sweep edges while keeping sweeps <= 22%
        eligible_calm_sweep = (
            len(buckets) >= 3
            and all(b != "sweep" for b in buckets[-3:])
            and (sweep_count + 1) / (len(buckets) + 1) <= 0.22
        )
        if eligible_calm_sweep:
            score += 0.38
        else:
            score -= 0.48
        if buckets and buckets[-1] == "sweep":
            score -= 0.65
        if len(buckets) >= 2 and all(b == "sweep" for b in buckets[-2:]):
            score -= 1.20

    # Penalize consecutive broad observed-class monotony (prevents migrating pan monotony -> convergent monotony!)
    if not is_sweep and cand_bucket == "convergent_or_divergent":
        if len(buckets) >= 2 and all(b == "convergent_or_divergent" for b in buckets[-2:]):
            score -= 0.62
        elif buckets and buckets[-1] == "convergent_or_divergent":
            score -= 0.26
    if cand_bucket != "convergent_or_divergent" and cand_bucket != "sweep":
        if not buckets or buckets[-1] != cand_bucket:
            score += 0.24

    if used_actions and used_actions[-1] == tid:
        score -= 0.48
    elif tid in used_actions[-2:]:
        score -= 0.22

    if history and history[-1] == family_tag:
        score -= 0.32
    elif family_tag in history[-2:]:
        score -= 0.14
    else:
        score += 0.18

    # Break short repeating sequences even when adjacent IDs all differ.
    for period in (2, 3, 4):
        if len(buckets) >= period * 2 - 1:
            window = buckets[-(period * 2 - 1):] + [cand_bucket]
            if window[:period] == window[period:]:
                score -= .72
                break

    if len(prev_durations) >= 3:
        recent = prev_durations[-3:]
        if max(recent) - min(recent) <= 90 and max([*recent, est_ms]) - min([*recent, est_ms]) <= 90:
            score -= 0.28
    if prev_durations and abs(est_ms - prev_durations[-1]) >= 60:
        score += 0.08
    return round(score, 4)


def _photo_candidates(left, right, *, distinct_pair: bool) -> list[tuple[str, str, float, bool]]:
    """Return ``(transition_id, family_tag, base_fit, is_sweep)`` feasible photo candidates."""
    l_pics, r_pics = left.photo_shapes, right.photo_shapes
    cands: list[tuple[str, str, float, bool]] = []

    if distinct_pair and len(l_pics) == 1 and len(r_pics) == 1:
        lp, rp = l_pics[0], r_pics[0]
        l_on_left = (lp.left.inches + lp.width.inches / 2) < left.w * 0.50
        r_on_left = (rp.left.inches + rp.width.inches / 2) < right.w * 0.50
        if l_on_left != r_on_left:
            cands.append(("hero_to_feature", "bilateral_photo", 0.94, False))
        cands.append(("multi_layer_parallax", "parallax", 0.90, False))
        cands.append(("shape_mask_expansion", "aperture_zoom", 0.88, False))
        cands.append(("portal_zoom", "aperture_zoom", 0.84, False))
        cands.append(("continuous_horizontal_pan", "dual_photo_handoff", 0.62, True))
        return cands

    # One-side photo <-> text/table boundary
    if bool(l_pics) != bool(r_pics):
        cands.append(("multi_layer_parallax", "parallax", 0.92, False))
        if r_pics:
            cands.append(("shape_mask_expansion", "aperture_zoom", 0.90, False))
            cands.append(("portal_zoom", "aperture_zoom", 0.85, False))
        cands.append(("continuous_horizontal_pan", "text_photo_x", 0.60, True))
        cands.append(("continuous_vertical_scroll", "text_photo_y", 0.58, True))
    return cands


def select_and_execute_photo_edge(
    left,
    right,
    a,
    b,
    *,
    distinct_pair: bool,
    history: list[str],
    used_actions: list[str],
    prev_durations: list[int],
    identify_fn,
    beat,
) -> dict[str, Any] | None:
    """Rank feasible photo transitions against recent window history and execute the best safe match."""
    raw_cands = _photo_candidates(left, right, distinct_pair=distinct_pair)
    if not raw_cands:
        return None

    scored = []
    audit = []
    for tid, fam, base_fit, is_sweep in raw_cands:
        est_ms = compute_motif_duration_ms(
            tid,
            travel_ratio=0.65,
            reading_weight=right.spec.reading_weight,
            actor_count=len(a) + len(b),
            prev_durations=prev_durations,
        )
        sc = _score_candidate(
            tid, fam, base_fit,
            is_sweep=is_sweep,
            history=history,
            used_actions=used_actions,
            prev_durations=prev_durations,
            est_ms=est_ms,
        )
        scored.append((sc, tid, fam, est_ms, is_sweep))
        audit.append({
            "transition_id": tid,
            "motion_family": fam,
            "estimated_ms": est_ms,
            "score": sc,
            "auto_tier": CAPABILITY_MATRIX_36[tid]["auto_tier"],
            "selected": False,
            "elimination_reason": "",
        })

    scored.sort(key=lambda x: (-x[0], x[1]))
    audit_by_id = {row["transition_id"]: row for row in audit}

    for sc, tid, _fam, _est_ms, _is_sweep in scored:
        res = None
        if tid == "hero_to_feature":
            res = exec_photo_bilateral_swap(left, right, a, b, identify_fn, prev_durations=prev_durations)
        elif tid == "multi_layer_parallax":
            direction = -1 if len(history) % 2 == 0 else 1
            res = exec_photo_parallax_handoff(left, right, a, b, identify_fn, direction=direction, prev_durations=prev_durations)
        elif tid == "shape_mask_expansion":
            res = exec_photo_aperture_reveal(left, right, a, b, identify_fn, geometry="roundRect", prev_durations=prev_durations)
        elif tid == "portal_zoom":
            res = exec_photo_aperture_reveal(left, right, a, b, identify_fn, geometry="ellipse", prev_durations=prev_durations)
        else:
            # Sweep fallback handled by caller when None is returned with fallback hint
            audit_by_id[tid]["selected"] = True
            beat.candidates_considered = audit
            return {"fallback_sweep": tid}

        if res is not None:
            audit_by_id[tid]["selected"] = True
            for other in audit:
                if not other["selected"] and not other["elimination_reason"]:
                    other["elimination_reason"] = "lower_window_score"
            beat.candidates_considered = audit
            return res
        audit_by_id[tid]["elimination_reason"] = "geometry_or_actor_constraint"

    beat.candidates_considered = audit
    return None


def _text_candidates(left, right, a, b, *, is_closing: bool, is_grid_target: bool) -> list[tuple[str, str, float, bool]]:
    """Propose 2-4 content-appropriate non-sweep actions + safe fallback."""
    cands: list[tuple[str, str, float, bool]] = []
    rp = right.render_path
    lp = left.render_path

    if is_closing:
        cands.append(("stack_collapse", "closing_settle", 0.96, False))
        cands.append(("bento_magnetic_merge", "choreography", 0.80, False))
        cands.append(("continuous_vertical_scroll", "deepen_scroll_y", 0.56, True))
        return cands

    if rp in ("parallel_columns", "column_trio") and not parse_ordered_steps(right.content.points):
        cands.append(("radial_explode", "choreography", 0.94, False))
        cands.append(("stack_peel", "choreography", 0.88, False))
        cands.append(("multi_layer_parallax", "parallax", 0.86, False))
        cands.append(("bento_magnetic_merge", "choreography", 0.82, False))
    elif rp in ("ordered_steps", "numbered_steps", "step_grid", "parallel_columns", "column_trio"):
        cands.append(("stack_peel", "choreography", 1.22, False))
        cands.append(("multi_layer_parallax", "parallax", 0.87, False))
        cands.append(("radial_explode", "choreography", 0.85, False))
        cands.append(("bento_magnetic_merge", "choreography", 0.82, False))
    elif rp in ("contrast_pair", "split_columns", "summary_grid", "metric_compare", "table_split") or lp in ("contrast_pair", "split_columns", "table_split"):
        cands.append(("split_gate", "bilateral_split", 0.94, False))
        cands.append(("multi_layer_parallax", "parallax", 0.89, False))
        cands.append(("hero_to_feature", "bilateral_split", 0.86, False))
        cands.append(("bento_magnetic_merge", "choreography", 0.84, False))
    elif is_grid_target or left.table_shapes or right.table_shapes:
        cands.append(("bento_magnetic_merge", "choreography", 0.93, False))
        cands.append(("multi_layer_parallax", "parallax", 0.90, False))
        cands.append(("split_gate", "bilateral_split", 0.86, False))
    else:
        cands.append(("multi_layer_parallax", "parallax", 0.92, False))
        cands.append(("bento_magnetic_merge", "choreography", 0.89, False))
        cands.append(("split_gate", "bilateral_split", 0.88, False))
        cands.append(("hero_to_feature", "bilateral_split", 0.84, False))

    cands.append(("continuous_vertical_scroll", "deepen_scroll_y", 0.68, True))
    cands.append(("continuous_horizontal_pan", "act_pan_x", 0.66, True))
    return cands


def select_and_execute_text_edge(
    left,
    right,
    a,
    b,
    match,
    *,
    is_closing: bool,
    is_grid_target: bool,
    history: list[str],
    used_actions: list[str],
    prev_durations: list[int],
    identify_fn,
    beat,
    allow_inline_metric: bool = True,
) -> dict[str, Any] | None:
    """Try semantic inline/chart relays first, then score & execute best non-sweep layout choreography."""
    audit: list[dict[str, Any]] = []

    # 1. Reverse chart -> metric relay (strict value+unit+label match)
    if left.chart_bars and right.metric_shapes and match is not None and match.kind == "quantity":
        res_cm = exec_chart_to_metric_relay(left, right, a, b, match, identify_fn, prev_durations=prev_durations)
        if res_cm is not None:
            beat.candidates_considered = [{
                "transition_id": "chart_to_metric",
                "motion_family": "data_chart",
                "estimated_ms": res_cm["ms"],
                "score": 1.45,
                "auto_tier": "auto_primary",
                "selected": True,
                "elimination_reason": "",
            }]
            return res_cm

    # 2. Inline baseline quantity relay (ZERO duplicate corner badges!)
    if allow_inline_metric and match is not None and match.kind == "quantity":
        res_in = exec_inline_metric_relay(left, right, a, b, match, identify_fn, prev_durations=prev_durations)
        if res_in is not None:
            beat.candidates_considered = [{
                "transition_id": res_in["action"],
                "motion_family": res_in["family_tag"],
                "estimated_ms": res_in["ms"],
                "score": 1.48,
                "auto_tier": "auto_primary",
                "selected": True,
                "elimination_reason": "",
            }]
            return res_in

    raw_cands = _text_candidates(left, right, a, b, is_closing=is_closing, is_grid_target=is_grid_target)
    scored = []
    for tid, fam, base_fit, is_sweep in raw_cands:
        est_ms = compute_motif_duration_ms(
            tid,
            travel_ratio=0.52,
            reading_weight=right.spec.reading_weight,
            actor_count=len(a) + len(b),
            prev_durations=prev_durations,
        )
        sc = _score_candidate(
            tid, fam, base_fit,
            is_sweep=is_sweep,
            history=history,
            used_actions=used_actions,
            prev_durations=prev_durations,
            est_ms=est_ms,
        )
        scored.append((sc, tid, fam, est_ms, is_sweep))
        audit.append({
            "transition_id": tid,
            "motion_family": fam,
            "estimated_ms": est_ms,
            "score": sc,
            "auto_tier": CAPABILITY_MATRIX_36[tid]["auto_tier"],
            "selected": False,
            "elimination_reason": "",
        })

    scored.sort(key=lambda x: (-x[0], x[1]))
    audit_by_id = {row["transition_id"]: row for row in audit}

    for sc, tid, _fam, _est_ms, _is_sweep in scored:
        res = None
        if tid == "stack_collapse":
            res = exec_closing_curtain_settle(left, right, a, b, identify_fn, prev_durations=prev_durations)
        elif tid == "multi_layer_parallax":
            res = exec_text_parallax_glide(left, right, a, b, identify_fn, prev_durations=prev_durations)
        elif tid in ("radial_explode", "stack_peel"):
            res = exec_radial_fan_columns(left, right, a, b, identify_fn, action=tid, prev_durations=prev_durations)
        elif tid in ("split_gate", "hero_to_feature"):
            res = exec_bilateral_split_reveal(left, right, a, b, identify_fn, action=tid, prev_durations=prev_durations)
        elif tid in ("bento_magnetic_merge", "magnetic_assembly"):
            res = exec_bento_converge(left, right, a, b, identify_fn, action=tid, prev_durations=prev_durations)
        else:
            audit_by_id[tid]["selected"] = True
            beat.candidates_considered = audit
            return {"fallback_sweep": tid}

        if res is not None:
            audit_by_id[tid]["selected"] = True
            for other in audit:
                if not other["selected"] and not other["elimination_reason"]:
                    other["elimination_reason"] = "lower_window_score"
            beat.candidates_considered = audit
            return res
        audit_by_id[tid]["elimination_reason"] = "geometry_or_actor_constraint"

    beat.candidates_considered = audit
    return None
