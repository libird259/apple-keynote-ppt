"""13-metric Motion Continuity Auditor with strict anti-gaming filtering (`apple-keynote-ppt` v3.3.0)."""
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
from .relay_engine import is_decorative_actor
from .trajectory import trajectory_conflicts
from .transition_planner import motion_family_for

DECORATIVE_PREFIXES = ("!!glow", "!!foot", "!!num", "!!eyebrow", "!!title", "!!bg_")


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
        if fa.is_picture and fb.is_picture:
            a, b = (f.shape._element.find(".//{*}scene3d/{*}camera/{*}rot") for f in (fa, fb))
            if a is not None and b is not None:
                turn = 360 * 60000
                for axis in ("lat", "lon", "rev"):
                    delta = (int(a.get(axis, "0")) - int(b.get(axis, "0"))) % turn
                    if min(delta, turn - delta) >= 60000 and fa.shape.image.sha1 == fb.shape.image.sha1:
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

    declared_timing_summary: dict[str, Any] = {
        "source": "pptx_transition_declarations",
        "count": len(durations),
        "min_ms": min(durations) if durations else None,
        "max_ms": max(durations) if durations else None,
        "spread_ms": (max(durations) - min(durations)) if durations else None,
        "in_1050_1150_count": sum(1 for d in durations if 1050 <= d <= 1150),
        "total_declared_ms": sum(durations),
    }
    measured_timing_summary: dict[str, Any] | None = None
    if mp4_path is not None and Path(mp4_path).is_file():
        try:
            import numpy as np

            from .frame_scan import iter_frames

            prev_rgb = None
            last_pts = 0.0
            total_frames = 0
            active = 0
            for _, pts, rgb in iter_frames(Path(mp4_path), width=320):
                cur = rgb.astype(np.float32)
                if prev_rgb is not None and float(np.mean(np.abs(cur - prev_rgb))) > 1.2:
                    active += 1
                prev_rgb = cur
                last_pts = float(pts)
                total_frames += 1
            measured_timing_summary = {
                "source": "measured_video_frames",
                "total_frames": total_frames,
                "duration_sec": round(last_pts, 3),
                "approx_fps": round(total_frames / max(0.01, last_pts), 2) if last_pts > 0 else None,
                "active_motion_frames": active,
            }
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
