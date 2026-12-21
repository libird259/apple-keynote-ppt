"""13-metric Motion Continuity Auditor with strict anti-gaming filtering (`apple-keynote-ppt` v3.3.1)."""
from __future__ import annotations

import json
import math
from collections import Counter
from pathlib import Path
from typing import Any

from pptx import Presentation

from .audit_structure import EMU, flatten_slide_shapes
from .continuity_engine import is_bridge_slide
from .crop_motion import matched_crop
from .morph_engine import inspect_transition, slide_has_video
from .movie_handoff import verify_movie_handoffs
from .relay_engine import is_decorative_actor, scene3d_rot_delta_deg
from .trajectory import trajectory_conflicts
from .transition_planner import motion_family_for

DECORATIVE_PREFIXES = ("!!glow", "!!foot", "!!num", "!!eyebrow", "!!title", "!!bg_")


def _shape_prst_geom(shape) -> str:
    try:
        from pptx.oxml.ns import qn

        el = shape._element
        prst = el.find(f".//{qn('a:prstGeom')}")
        if prst is not None:
            return prst.get("prst") or ""
    except Exception:
        pass
    return ""


def _is_on_canvas(f, sw: float, sh: float) -> bool:
    return f.obb_x1 > 0.0 and f.obb_y1 > 0.0 and f.obb_x0 < sw and f.obb_y0 < sh


def _classify_observed_motion(
    flat_a: list[Any],
    flat_b: list[Any],
    fa_map: dict[str, Any],
    fb_map: dict[str, Any],
    pair_meaningful: list[str],
    sw: float,
    sh: float,
    *,
    is_morph: bool,
    morph_option: str | None = None,
) -> dict[str, Any]:
    """Classify actual saved-OOXML visible motion independently of strict meaningful_actors.

    Never relaxes ``meaningful_actors``; instead measures entry/exit and on-canvas
    vectors separately so whole-slide sweep runs and pacing plateaus cannot hide.
    """
    vis_a = [f for f in flat_a if (f.is_text or f.is_picture) and not is_decorative_actor(f.name) and _is_on_canvas(f, sw, sh)]
    vis_b = [f for f in flat_b if (f.is_text or f.is_picture) and not is_decorative_actor(f.name) and _is_on_canvas(f, sw, sh)]
    total_area = sum(max(0.05, f.w * f.h) for f in vis_a) + sum(max(0.05, f.w * f.h) for f in vis_b)
    matched_keys = {k for k in (set(fa_map) & set(fb_map)) if not is_decorative_actor(k) and (fa_map[k].is_text or fa_map[k].is_picture)}
    matched_area = (
        sum(max(0.05, f.w * f.h) for f in vis_a if f.name in matched_keys)
        + sum(max(0.05, f.w * f.h) for f in vis_b if f.name in matched_keys)
    )
    unmatched_ratio = round(max(0.0, 1.0 - matched_area / total_area), 3) if total_area > 0 else 0.0

    if not is_morph:
        return {
            "observed_motion_class": "non_morph",
            "observed_direction": "none",
            "directional_coherence": 0.0,
            "unmatched_visible_ratio": unmatched_ratio,
        }

    vectors = []
    has_metric_or_type_relay = False
    has_explicit_camera = False
    has_pic_scale_camera = False
    speeds: list[float] = []
    scales: list[float] = []
    for k in sorted(matched_keys):
        a, b = fa_map[k], fb_map[k]
        if not (_is_on_canvas(a, sw, sh) or _is_on_canvas(b, sw, sh)):
            continue
        dx_n = (b.center[0] - a.center[0]) / max(1e-6, sw)
        dy_n = (b.center[1] - a.center[1]) / max(1e-6, sh)
        mag = math.hypot(dx_n, dy_n)
        w_ratio = max(b.w / max(0.05, a.w), a.w / max(0.05, b.w))
        h_ratio = max(b.h / max(0.05, a.h), a.h / max(0.05, b.h))
        sc_ratio = max(w_ratio, h_ratio)
        a_on, b_on = _is_on_canvas(a, sw, sh), _is_on_canvas(b, sw, sh)
        same_pic = a.is_picture and b.is_picture
        crop_mv = bool(matched_crop(a, b)) if same_pic else False
        rot3d = (scene3d_rot_delta_deg(a.shape, b.shape) >= 1.0) if same_pic else False
        geom_a, geom_b = _shape_prst_geom(a.shape), _shape_prst_geom(b.shape)
        aperture_changed = same_pic and geom_a != geom_b and bool({geom_a, geom_b} & {"ellipse", "roundRect", "oval"})

        if same_pic and (crop_mv or rot3d or aperture_changed):
            has_explicit_camera = True
        elif same_pic and a_on and b_on and sc_ratio >= 1.12:
            has_pic_scale_camera = True
        if (a.is_text and b.is_text) and a_on and b_on and (sc_ratio >= 1.22 or mag >= 0.04 or morph_option in ("byWord", "byChar")):
            if k.startswith(("!!metric_", "!!entity_", "!!value_", "!!phrase_")) or sc_ratio >= 1.22:
                has_metric_or_type_relay = True
        if mag < 0.015 and not crop_mv and not rot3d and not aperture_changed and sc_ratio < 1.08:
            continue
        weight = max(0.05, max(a.w * a.h, b.w * b.h))
        vectors.append((weight, dx_n, dy_n, mag, sc_ratio, a_on, b_on, a.is_picture and b.is_picture))
        speeds.append(mag)
        scales.append(sc_ratio)

    if not vectors:
        return {
            "observed_motion_class": "static_or_unmatched",
            "observed_direction": "none",
            "directional_coherence": 0.0,
            "unmatched_visible_ratio": unmatched_ratio,
        }

    # Weighted directional coherence R in [0, 1]
    w_sum = sum(v[0] for v in vectors)
    rx = sum(v[0] * (v[1] / max(1e-6, v[3])) for v in vectors)
    ry = sum(v[0] * (v[2] / max(1e-6, v[3])) for v in vectors)
    coherence = math.hypot(rx, ry) / max(1e-6, w_sum)

    # Dominant axis direction label
    if abs(rx) >= 1.8 * abs(ry):
        obs_dir = "right" if rx > 0 else "left"
    elif abs(ry) >= 1.8 * abs(rx):
        obs_dir = "down" if ry > 0 else "up"
    else:
        obs_dir = f"diag_{'r' if rx >= 0 else 'l'}{'d' if ry >= 0 else 'u'}"

    med_mag = sorted(speeds)[len(speeds) // 2]
    speed_spread = (max(speeds) / max(0.01, min(speeds))) if len(speeds) >= 2 else 1.0
    scale_spread = (max(scales) - min(scales)) if len(scales) >= 2 else 0.0
    has_pic_vec = any(v[7] for v in vectors)
    has_txt_vec = any(not v[7] for v in vectors)

    if has_metric_or_type_relay:
        cls = "metric_or_type_relay"
    elif has_explicit_camera:
        cls = "crop_or_scale_camera"
    elif len(vectors) >= 2 and (
        (has_pic_vec and has_txt_vec and coherence >= 0.72 and (speed_spread >= 1.28 or scale_spread >= 0.08))
        or (speed_spread >= 1.38 and coherence >= 0.72 and med_mag >= 0.35)
    ):
        cls = "layered_parallax"
    elif has_pic_scale_camera:
        cls = "crop_or_scale_camera"
    elif len(vectors) >= 2 and coherence < 0.72:
        cls = "convergent_or_divergent"
    elif coherence >= 0.82 and med_mag >= 0.55 and all(v[4] < 1.12 for v in vectors):
        cls = "whole_slide_sweep"
    elif pair_meaningful:
        cls = "local_reflow"
    elif coherence >= 0.82 and med_mag >= 0.45:
        cls = "whole_slide_sweep"
    else:
        cls = "local_reflow"

    return {
        "observed_motion_class": cls,
        "observed_direction": obs_dir,
        "directional_coherence": round(coherence, 3),
        "unmatched_visible_ratio": unmatched_ratio,
    }


def _is_decorative_or_stationary(
    fa,
    fb,
    sw: float,
    sh: float,
    *,
    morph_option: str | None = None,
) -> tuple[bool, str]:
    """Return `(True, reason)` if an actor match must be excluded from meaningful subject continuity."""
    name = fa.name
    if is_decorative_actor(name):
        return True, "chrome_or_glow"
    if not fa.is_text and not fa.is_picture and fa.w >= sw * 0.92 and fa.h >= sh * 0.85 and abs(fa.x - fb.x) < 0.25 and abs(fa.y - fb.y) < 0.25:
        return True, "full_canvas_backdrop"
    # Off-canvas on both slides = invisible staging placeholder
    a_out = fa.obb_x1 <= 0.0 or fa.obb_x0 >= sw or fa.obb_y1 <= 0.0 or fa.obb_y0 >= sh
    b_out = fb.obb_x1 <= 0.0 or fb.obb_x0 >= sw or fb.obb_y1 <= 0.0 or fb.obb_y0 >= sh
    if a_out or b_out:
        return True, "invisible_both_slides" if a_out and b_out else "exit" if b_out else "entry"
    dx = abs(fa.x - fb.x)
    dy = abs(fa.y - fb.y)
    dw = abs(fa.w - fb.w)
    dh = abs(fa.h - fb.h)
    drot = abs(fa.rotation_deg - fb.rotation_deg)
    # A picture whose bounding box and rotation are identical is only
    # stationary when its crop window is also unchanged. A crop shift
    # (camera move delivered through crop change) is a real spatial move.
    if max(dx, dy) < 0.10 and max(dw, dh) < 0.10 and drot < 1.0:
        if (fa.is_picture and fb.is_picture and scene3d_rot_delta_deg(fa.shape, fb.shape) >= 1
                and fa.shape.image.sha1 == fb.shape.image.sha1):
            return False, "camera_rotation_3d"
        if motion := matched_crop(fa, fb):
            return False, motion
        if fa.is_text and fb.is_text:
            ta = (fa.shape.text_frame.text or "").strip()
            tb = (fb.shape.text_frame.text or "").strip()
            if ta and tb and ta != tb and (morph_option in ("byWord", "byChar") or name.startswith(("!!phrase_", "!!value_"))):
                return False, "type_relay"
        return True, "stationary"
    return False, "meaningful"


def audit_continuity(
    pptx_path: str | Path,
    *,
    profile: str = "standard",  # "standard" | "showcase"
    out_json: str | Path | None = None,
    mp4_path: str | Path | None = None,
    movie_boundaries: dict[int, int] | None = None,
    _measured_timing: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Audit slide pairs. movie_boundaries maps target slide (1-based) to first render frame (0-based)."""
    if profile not in ("standard", "showcase"):
        raise ValueError(f"Unknown continuity profile: {profile}")
    p = Path(pptx_path).resolve()
    prs = Presentation(str(p))
    sw, sh = prs.slide_width / EMU, prs.slide_height / EMU

    n_phys = len(prs.slides)
    bridge_indices: set[int] = set()
    content_slides: list[int] = []
    flat_per_slide = []
    tr_per_slide = []

    for idx, sl in enumerate(prs.slides):
        snum = idx + 1
        flat_per_slide.append(flatten_slide_shapes(sl))
        tr_per_slide.append(inspect_transition(sl))
        if is_bridge_slide(sl) is not None:
            bridge_indices.add(snum)
        else:
            content_slides.append(snum)

    total_transitions = max(0, n_phys - 1)
    content_transitions = max(0, len(content_slides) - 1)

    meaningful_transitions = 0
    total_subject_matches = 0
    meaningless_bg_matches = 0
    movie_targets = {
        n for n, tr in enumerate(tr_per_slide[1:], 2)
        if not tr.has_visual_effect and slide_has_video(prs.slides[n - 2])
    }
    handoffs = verify_movie_handoffs(prs, movie_targets, movie_boundaries or {}, mp4_path)
    direct_targets = []
    review_targets = []
    collisions = 0
    total_travel_in = 0.0
    total_anim_ms = 0
    transition_kinds: Counter[str] = Counter()
    chain_tracker: dict[str, list[int]] = {}
    runs: list[tuple[str, list[int]]] = []
    per_pair: list[dict[str, Any]] = []

    for idx in range(total_transitions):
        sa_num, sb_num = idx + 1, idx + 2
        fa_map = {f.name: f for f in flat_per_slide[idx] if f.name.startswith("!!")}
        fb_map = {f.name: f for f in flat_per_slide[idx + 1] if f.name.startswith("!!")}
        tr_b = tr_per_slide[idx + 1]
        transition_kinds[tr_b.kind if tr_b.present else "hard_cut"] += 1
        if tr_b.has_visual_effect and tr_b.duration_ms:
            total_anim_ms += int(tr_b.duration_ms)
        evidence = handoffs.get(sb_num)
        entry_reason = "through_black" if tr_b.through_black else "effect"
        if not tr_b.has_visual_effect:
            direct_targets.append(sb_num)
            if tr_b.cut_intent:
                entry_reason = tr_b.cut_intent
            elif evidence:
                entry_reason = "movie_" + evidence["status"]
            else:
                entry_reason = "unplanned"
        cut_needs_review = entry_reason in ("unplanned", "movie_unverified", "movie_mismatch")
        if cut_needs_review:
            review_targets.append(sb_num)

        shared = sorted(set(fa_map) & set(fb_map))
        pair_meaningful: list[str] = []
        pair_bg: list[str] = []
        edge_only: list[str] = []
        pair_travel = 0.0
        pair_sigs: list[str] = []
        pair_dirs: list[str] = []
        for nm in shared:
            fa, fb = fa_map[nm], fb_map[nm]
            excluded, reason = _is_decorative_or_stationary(fa, fb, sw, sh, morph_option=tr_b.morph_option)
            # The split_gate background starts hidden behind two shutters.
            if nm.endswith("::inside") and all(
                nm.removesuffix("inside") + gate in fa_map for gate in ("gate0", "gate1")
            ):
                pair_bg.append(nm)
                continue
            if excluded:
                if reason in ("entry", "exit"):
                    edge_only.append(nm)
                if reason in ("chrome_or_glow", "full_canvas_backdrop", "stationary"):
                    pair_bg.append(nm)
                continue
            if not tr_b.is_morph:
                continue
            pair_meaningful.append(nm)
            ca, cb = fa.center, fb.center
            dx, dy = cb[0] - ca[0], cb[1] - ca[1]
            dw, dh = fb.w - fa.w, fb.h - fa.h
            drot = fb.rotation_deg - fa.rotation_deg
            dist = math.hypot(dx, dy)
            pair_travel += dist
            if reason != "meaningful":
                pair_sigs.append(reason)
                if reason in ("infinite_push_in",):
                    pair_dirs.append("in")
                elif reason in ("infinite_pull_out",):
                    pair_dirs.append("out")
                elif reason == "continuous_horizontal_pan":
                    pair_dirs.append("right" if fb.crop_u >= fa.crop_u else "left")
                elif reason == "continuous_vertical_scroll":
                    pair_dirs.append("down" if fb.crop_v >= fa.crop_v else "up")
                elif reason == "camera_rotation_3d":
                    pair_dirs.append("rotate_3d")
                else:
                    pair_dirs.append("neutral")
            elif abs(drot) >= 3.0:
                pair_sigs.append("rotate_orbit")
                pair_dirs.append("cw" if drot > 0 else "ccw")
            elif (dw >= 0.8 or dh >= 0.8) and (fa.w * fa.h > 0.1) and (fb.w * fb.h) / max(0.01, fa.w * fa.h) >= 1.35:
                pair_sigs.append("zoom_in")
                pair_dirs.append("in")
            elif (dw <= -0.8 or dh <= -0.8) and (fb.w * fb.h) / max(0.01, fa.w * fa.h) <= 0.75:
                pair_sigs.append("zoom_out")
                pair_dirs.append("out")
            elif abs(dx) >= 1.2 and abs(dx) >= 1.8 * abs(dy):
                pair_sigs.append("pan_horizontal")
                pair_dirs.append("right" if dx > 0 else "left")
            elif abs(dy) >= 0.9 and abs(dy) >= 1.8 * abs(dx):
                pair_sigs.append("pan_vertical")
                pair_dirs.append("down" if dy > 0 else "up")
            else:
                pair_sigs.append("hero_reposition")
                pair_dirs.append("neutral")
            if nm not in chain_tracker or chain_tracker[nm][-1] != sa_num:
                chain_tracker[nm] = [sa_num]
                runs.append((nm, chain_tracker[nm]))
            chain_tracker[nm].append(sb_num)

        actors = [n for n in shared if not is_decorative_actor(n)]
        conflicts = trajectory_conflicts(fa_map, fb_map, actors, sw, sh) if tr_b.is_morph else []
        collisions += sum(len(group["pairs"]) for group in conflicts)

        is_meaningful = tr_b.is_morph and len(pair_meaningful) > 0
        if is_meaningful:
            meaningful_transitions += 1
        total_subject_matches += len(pair_meaningful)
        meaningless_bg_matches += len(pair_bg)
        total_travel_in += pair_travel

        if not tr_b.is_morph:
            geo_pattern = f"non_morph:{tr_b.kind}"
        elif not pair_meaningful:
            geo_pattern = "entry_exit_only" if edge_only else "no_visible_handoff"
        elif sb_num in bridge_indices:
            geo_pattern = "bridge_stage"
        elif any(n.endswith("::scan_win") and fa_map[n].is_picture and fb_map[n].is_picture
                 and matched_crop(fa_map[n], fb_map[n]) and n.removesuffix("scan_win") + "base" in shared
                 for n in pair_meaningful):
            geo_pattern = "optical_scan"
        elif pair_sigs and set(pair_sigs) == {"camera_rotation_3d"}:
            geo_pattern = "camera_rotation_3d"
        elif pair_sigs and set(pair_sigs) == {"type_relay"}:
            geo_pattern = "type_relay"
        elif len(pair_meaningful) >= 4:
            # Distinguish outward spread vs inward convergence vs general reflow
            avg_span_a = sum(math.hypot(fa_map[n].center[0] - sw / 2, fa_map[n].center[1] - sh / 2) for n in pair_meaningful) / len(pair_meaningful)
            avg_span_b = sum(math.hypot(fb_map[n].center[0] - sw / 2, fb_map[n].center[1] - sh / 2) for n in pair_meaningful) / len(pair_meaningful)
            if avg_span_b - avg_span_a >= 0.8:
                geo_pattern = "radial_explode"
            elif avg_span_a - avg_span_b >= 0.8:
                geo_pattern = "magnetic_converge"
            else:
                geo_pattern = "multi_actor_reflow"
        elif len(pair_meaningful) >= 2:
            geo_pattern = f"handoff_{pair_sigs[0]}"
        else:
            geo_pattern = pair_sigs[0] if pair_sigs else "hero_reposition"

        fam = motion_family_for(geo_pattern)
        if geo_pattern == "radial_explode":
            p_dir = "outward"
        elif geo_pattern == "magnetic_converge":
            p_dir = "inward"
        elif geo_pattern == "multi_actor_reflow":
            p_dir = "reflow"
        else:
            p_dir = pair_dirs[0] if pair_dirs else "neutral"
        observed = _classify_observed_motion(
            flat_per_slide[idx],
            flat_per_slide[idx + 1],
            fa_map,
            fb_map,
            pair_meaningful,
            sw,
            sh,
            is_morph=tr_b.is_morph,
            morph_option=tr_b.morph_option,
        )
        per_pair.append(
            {
                "from": sa_num,
                "to": sb_num,
                "is_bridge": sb_num in bridge_indices,
                "transition": tr_b.kind,
                "transition_present": tr_b.present,
                "has_visual_effect": tr_b.has_visual_effect,
                "advance_ms": tr_b.adv_tm_ms,
                "entry_reason": entry_reason,
                "movie_evidence": evidence,
                "cut_needs_review": cut_needs_review,
                "motion_pattern": geo_pattern,
                "motion_family": fam,
                "motion_direction": p_dir,
                "observed_motion_class": observed["observed_motion_class"],
                "observed_direction": observed["observed_direction"],
                "directional_coherence": observed["directional_coherence"],
                "unmatched_visible_ratio": observed["unmatched_visible_ratio"],
                "trajectory_conflicts": conflicts,
                "duration_ms": tr_b.duration_ms,
                "meaningful_actors": pair_meaningful,
                "entries_or_exits": edge_only,
                "excluded_bg_or_stationary": pair_bg,
                "travel_in": round(pair_travel, 2),
            }
        )

    # Calculate longest continuous chain counted in CONTENT slides
    max_chain_len = 0
    longest_actor = None
    for aid, phys_slides in runs:
        content_len = sum(1 for s in phys_slides if s not in bridge_indices)
        if content_len > max_chain_len:
            max_chain_len = content_len
            longest_actor = aid

    # Measure distinct spatial choreography patterns using true geometric transform classes
    distinct_patterns: set[str] = {pair["motion_pattern"] for pair in per_pair if pair["meaningful_actors"]}

    most_common_pat = Counter(
        pair["motion_pattern"] for pair in per_pair
    ).most_common(1)
    repeated_ratio = (most_common_pat[0][1] / max(1, total_transitions)) if most_common_pat else 0.0

    continuity_rate = meaningful_transitions / max(1, total_transitions)
    # PowerPoint advTm is a delay on that slide. Entrance durations are separate.
    # Keep untimed talks unknown. This is scheduled dwell, including any media playback.
    holds = [tr_per_slide[n - 1].adv_tm_ms for n in content_slides]
    timed_ms = sum(ms for ms in holds if ms is not None)
    static_read_sec = timed_ms / 1000 if holds and None not in holds else None

    # A -> bridge(s) -> B represents one handoff. Require a visible match
    # on every leg. A hard cut, entry or exit alone breaks the relay.
    logical_matches = sum(
        all(pair["meaningful_actors"] for pair in per_pair[start - 1:end - 1])
        for start, end in zip(content_slides, content_slides[1:])
    )
    metrics = {
        "1_subject_continuity_rate": round(continuity_rate, 3),
        "2_meaningful_handoff_ratio": round(logical_matches / max(1, content_transitions), 3),
        "logical_handoffs": logical_matches,
        "logical_transitions": content_transitions,
        "3_max_continuity_chain_length": max_chain_len,
        "3b_longest_chain_actor": longest_actor,
        "4_repeated_animation_ratio": round(repeated_ratio, 3),
        "5_animation_type_distribution": dict(transition_kinds),
        "6_morph_subject_matches": total_subject_matches + sum(
            len(p["entries_or_exits"]) for p in per_pair if p["transition"] == "morph"
        ),
        "visible_subject_matches": total_subject_matches,
        "7_total_animation_duration_ms": total_anim_ms,
        "8_static_reading_time_sec": static_read_sec,
        "scheduled_content_hold_ms": timed_ms,
        "untimed_content_slides": [n for n, delay in zip(content_slides, holds) if delay is None],
        "9_bridge_slide_count": len(bridge_indices),
        "10_total_subject_travel_in": round(total_travel_in, 2),
        "11_unexpected_hard_cut_count": len(review_targets),
        "direct_cut_count": len(direct_targets),
        "direct_cut_targets": direct_targets,
        "review_cut_targets": review_targets,
        "matched_movie_targets": [n for n in sorted(handoffs) if handoffs[n]["status"] == "matched"],
        "unverified_movie_targets": [n for n in sorted(handoffs) if handoffs[n]["status"] == "unverified"],
        "12_trajectory_collision_count": collisions,
        "13_meaningless_bg_match_count": meaningless_bg_matches,
        "distinct_choreography_variants": len(distinct_patterns),
        "observed_motion_distribution": dict(Counter(p["observed_motion_class"] for p in per_pair)),
        "whole_slide_sweep_count": sum(1 for p in per_pair if p["observed_motion_class"] == "whole_slide_sweep"),
        "physical_slides": n_phys,
        "content_slides": len(content_slides),
    }

    showcase_checks: dict[str, Any] = {}
    passed = collisions == 0
    if profile == "showcase":
        showcase_checks = {
            "continuity_rate_ge_70pct": continuity_rate >= 0.70,
            "chain_length_ge_5": max_chain_len >= 5,
            "distinct_patterns_ge_8": len(distinct_patterns) >= 8,
            "has_multi_actor_choreography": any(len(p["meaningful_actors"]) >= 4 for p in per_pair),
            "zero_collisions": collisions == 0,
        }
        passed = all(showcase_checks.values())

    advisories = []
    streak = 0
    previous = None
    exact_runs: list[tuple[int, int]] = []
    for pair in per_pair:
        pattern = pair["motion_pattern"]
        streak = (streak + 1 if previous == pattern else 1) if pair["meaningful_actors"] else 0
        if streak == 4:
            advisories.append({"code": "REPEATED_MOTION", "from": pair["from"] - 3,
                               "to": pair["to"], "pattern": pattern})
            exact_runs.append((pair["from"] - 3, pair["to"]))
        previous = pattern
    durations = [p["duration_ms"] for p in per_pair if p["meaningful_actors"] and p["duration_ms"]]
    global_uniform = len(durations) >= 5 and max(durations) - min(durations) <= 80
    if global_uniform:
        advisories.append({"code": "UNIFORM_MORPH_TIMING", "spread_ms": max(durations) - min(durations)})

    # Local motion-family clusters & local pacing plateaus (non-blocking).
    local_advisories: list[dict[str, Any]] = []
    i = 0
    while i < len(per_pair):
        p0 = per_pair[i]
        fam = p0.get("motion_family", "none")
        if not p0["meaningful_actors"] or fam in ("none", "cut_or_fade", "reposition"):
            i += 1
            continue
        j = i + 1
        while j < len(per_pair) and per_pair[j]["meaningful_actors"] and per_pair[j].get("motion_family") == fam:
            j += 1
        if j - i >= 4:
            run = per_pair[i:j]
            pats = [r["motion_pattern"] for r in run]
            dirs = [r.get("motion_direction", "neutral") for r in run]
            actors_seen = sorted({a for r in run for a in r["meaningful_actors"]})
            dir_switches = sum(1 for a, b in zip(dirs, dirs[1:]) if a != b)
            entry = {
                "code": "LOCAL_FAMILY_CLUSTER",
                "from": run[0]["from"],
                "to": run[-1]["to"],
                "family": fam,
                "length": len(run),
                "patterns": pats,
                "directions": dirs,
                "distinct_actors": actors_seen,
                "alternating_directions": dir_switches >= len(run) - 2 and len(set(dirs)) >= 2,
                "mixed_subjects": len(actors_seen) >= 2,
            }
            local_advisories.append(entry)
            already_exact = any(
                ef >= entry["from"] and et <= entry["to"] for ef, et in exact_runs
            ) and len(set(pats)) == 1
            if not already_exact:
                advisories.append(entry)
        i = j

    # Sliding window (min 5 timed meaningful transitions with spread <= 100 ms), merged greedily
    timed_pairs = [p for p in per_pair if p["meaningful_actors"] and p["duration_ms"]]
    if len(timed_pairs) >= 5:
        best_spans: list[tuple[int, int]] = []
        idx = 0
        while idx <= len(timed_pairs) - 5:
            win_durs = [timed_pairs[k]["duration_ms"] for k in range(idx, idx + 5)]
            if timed_pairs[idx + 4]["from"] - timed_pairs[idx]["from"] == 4 and max(win_durs) - min(win_durs) <= 100:
                end = idx + 5
                while end < len(timed_pairs):
                    cand = [timed_pairs[k]["duration_ms"] for k in range(idx, end + 1)]
                    if timed_pairs[end]["from"] == timed_pairs[end - 1]["to"] and max(cand) - min(cand) <= 100:
                        end += 1
                    else:
                        break
                best_spans.append((idx, end))
                idx = end
            else:
                idx += 1
        for a_idx, b_idx in best_spans:
            span = timed_pairs[a_idx:b_idx]
            durs = [int(s["duration_ms"]) for s in span]
            entry = {
                "code": "LOCAL_PACING_FLATNESS",
                "from": span[0]["from"],
                "to": span[-1]["to"],
                "count": len(span),
                "min_ms": min(durs),
                "max_ms": max(durs),
                "spread_ms": max(durs) - min(durs),
                "durations_ms": durs,
            }
            local_advisories.append(entry)
            if not global_uniform:
                advisories.append(entry)

    # Independent visible-motion sweep & pacing-plateau checks (includes entry/exit Morph edges)
    morph_edges = [p for p in per_pair if p["transition"] == "morph"]
    sweep_edges = [p for p in morph_edges if p["observed_motion_class"] == "whole_slide_sweep"]
    i = 0
    while i < len(per_pair):
        if per_pair[i]["observed_motion_class"] != "whole_slide_sweep":
            i += 1
            continue
        j = i + 1
        while j < len(per_pair) and per_pair[j]["observed_motion_class"] == "whole_slide_sweep":
            j += 1
        run = per_pair[i:j]
        dirs = [r["observed_direction"] for r in run]
        same_dir_run = any(
            dirs[k] == dirs[k + 1] == dirs[k + 2] for k in range(len(dirs) - 2)
        )
        if len(run) >= 4 or same_dir_run:
            entry = {
                "code": "WHOLE_SLIDE_SWEEP_RUN",
                "from": run[0]["from"],
                "to": run[-1]["to"],
                "length": len(run),
                "directions": dirs,
                "same_direction_3plus": same_dir_run,
                "certainty": "deterministic",
            }
            local_advisories.append(entry)
            advisories.append(entry)
        i = j

    if len(morph_edges) >= 6 and (len(sweep_edges) / len(morph_edges)) >= 0.65:
        dom_entry = {
            "code": "SWEEP_DOMINANCE",
            "sweep_count": len(sweep_edges),
            "morph_edges": len(morph_edges),
            "sweep_ratio": round(len(sweep_edges) / len(morph_edges), 3),
            "certainty": "deterministic",
        }
        local_advisories.append(dom_entry)
        advisories.append(dom_entry)

    timed_morph = [p for p in per_pair if p["transition"] == "morph" and p["duration_ms"]]
    if len(timed_morph) >= 5:
        best_vis: list[tuple[int, int]] = []
        idx = 0
        while idx <= len(timed_morph) - 5:
            win = [int(timed_morph[k]["duration_ms"]) for k in range(idx, idx + 5)]
            if timed_morph[idx + 4]["from"] - timed_morph[idx]["from"] == 4 and max(win) - min(win) <= 100:
                end = idx + 5
                while end < len(timed_morph):
                    cand = [int(timed_morph[k]["duration_ms"]) for k in range(idx, end + 1)]
                    if timed_morph[end]["from"] == timed_morph[end - 1]["to"] and max(cand) - min(cand) <= 100:
                        end += 1
                    else:
                        break
                best_vis.append((idx, end))
                idx = end
            else:
                idx += 1
        for a_idx, b_idx in best_vis:
            span = timed_morph[a_idx:b_idx]
            durs = [int(s["duration_ms"]) for s in span]
            entry = {
                "code": "PACING_PLATEAU_VISIBLE",
                "from": span[0]["from"],
                "to": span[-1]["to"],
                "count": len(span),
                "min_ms": min(durs),
                "max_ms": max(durs),
                "spread_ms": max(durs) - min(durs),
                "durations_ms": durs,
                "certainty": "deterministic",
            }
            local_advisories.append(entry)
            advisories.append(entry)

    declared_timing_summary: dict[str, Any] = {
        "source": "pptx_transition_declarations",
        "count": len(durations),
        "min_ms": min(durations) if durations else None,
        "max_ms": max(durations) if durations else None,
        "spread_ms": (max(durations) - min(durations)) if durations else None,
        "in_1050_1150_count": sum(1 for d in durations if 1050 <= d <= 1150),
        "total_declared_ms": sum(durations),
    }
    measured_timing_summary = _measured_timing
    if _measured_timing is None and mp4_path is not None and Path(mp4_path).is_file():
        try:
            from .frame_scan import REVIEW_WIDTH, iter_frames
            from .relay_qa import _MotionTrace

            trace = _MotionTrace(measure_windows=False)
            for i, pts, rgb in iter_frames(Path(mp4_path), width=REVIEW_WIDTH):
                trace.observe(i, pts, rgb)
            measured_timing_summary = trace.timing_summary()
        except Exception as exc:
            measured_timing_summary = {"source": "unverified_video_decode_error", "error": str(exc)}

    report = {
        "advisories": advisories,
        "local_advisories": local_advisories,
        "declared_timing_summary": declared_timing_summary,
        "measured_timing_summary": measured_timing_summary,
        "pptx": str(p),
        "profile": profile,
        "passed": passed,
        "needs_visual_review": bool(review_targets),
        "render": str(Path(mp4_path).resolve()) if mp4_path else None,
        "metrics": metrics,
        "showcase_checks": showcase_checks,
        "transitions": per_pair,
        "runs": [{"actor": aid, "physical_slides": pages} for aid, pages in runs],
    }
    if out_json is not None:
        jp = Path(out_json)
        jp.parent.mkdir(parents=True, exist_ok=True)
        jp.write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
    return report
