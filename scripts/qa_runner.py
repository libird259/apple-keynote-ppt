"""Unified 3-tier QA runner with bounded auto-fix loop and JSON/Markdown reporting."""
from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

if not __package__:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
    __package__ = "scripts"

from pptx import Presentation
from pptx.oxml.ns import qn

from .audit_motion import audit_motion
from .audit_structure import CHROME_PREFIXES, audit_structure, flatten_slide_shapes
from .audit_sweep import bytes_to_rgb
from .audit_visual import audit_visual
from .exceptions import PowerPointComError
from .morph_engine import P_NS, inspect_transition, read_deck_meta, set_morph, slide_has_video
from .powerpoint_com import is_powerpoint_available, run_com_pipeline
from .replica_sync import format_change_lines, sync_replicas


def apply_deterministic_autofixes(
    pptx_in: Path,
    pptx_out: Path,
    *,
    replica_changes: list[dict[str, Any]] | None = None,
) -> list[str]:
    """Apply safe deterministic OOXML fixes to a copy of `pptx_in`, returning descriptions of fixes."""
    shutil.copy2(pptx_in, pptx_out)
    prs = Presentation(str(pptx_out))
    deck_meta = read_deck_meta(prs)
    applied: list[str] = []

    # 0. Sync bound or unambiguously migratable cross-slide replicas (never touches conflicts)
    rep_changes = sync_replicas(prs)
    if rep_changes:
        if replica_changes is not None:
            replica_changes.extend(rep_changes)
        applied.extend(format_change_lines(rep_changes))

    # 1. Deduplicate direct transition & timing nodes + prune ONLY leaf dangling <p:par> nodes
    for idx, sl in enumerate(prs.slides):
        snum = idx + 1
        sld = sl._element
        tr_nodes = [
            ch
            for ch in list(sld)
            if ch.tag == f"{{{P_NS}}}transition"
            or (ch.tag.endswith("}AlternateContent") and ch.find(f".//{{{P_NS}}}transition") is not None)
        ]
        if len(tr_nodes) > 1:
            for extra in tr_nodes[1:]:
                sld.remove(extra)
            applied.append(f"Slide {snum:02d}: removed {len(tr_nodes) - 1} duplicate transition node(s)")

        timings = sld.findall(qn("p:timing"))
        if len(timings) > 1:
            for extra in timings[1:]:
                sld.remove(extra)
            applied.append(f"Slide {snum:02d}: removed {len(timings) - 1} duplicate <p:timing> node(s)")

        valid_ids = {f.shape_id for f in flatten_slide_shapes(sl)} | {int(s.shape_id) for s in sl.shapes}
        for t_el in list(sld.findall(qn("p:timing"))):
            # Only inspect leaf effect <p:par> nodes (those without nested <p:par> descendants)
            leaf_pars = [par for par in t_el.findall(f".//{{{P_NS}}}par") if par.find(f".//{{{P_NS}}}par") is None]
            for par in leaf_pars:
                bad = [
                    sp
                    for sp in par.findall(f".//{{{P_NS}}}spTgt")
                    if not (sp.get("spid") and sp.get("spid").isdigit() and int(sp.get("spid")) in valid_ids)
                ]
                if bad:
                    parent = par.getparent()
                    if parent is None:
                        continue
                    removed_ctn = par.find(f"{{{P_NS}}}cTn")
                    was_after = removed_ctn is not None and removed_ctn.get("nodeType") == "afterEffect"
                    parent.remove(par)
                    applied.append(f"Slide {snum:02d}: pruned leaf animation targeting invalid spid")
                    # Preserve auto-play trigger if we removed the leading afterEffect leaf
                    if was_after:
                        for sib in parent.findall(f"{{{P_NS}}}par"):
                            s_ctn = sib.find(f"{{{P_NS}}}cTn")
                            if s_ctn is not None and s_ctn.get("nodeType") == "withEffect":
                                s_ctn.set("nodeType", "afterEffect")
                                break
            # Only remove <p:timing> if zero valid <p:spTgt> remain anywhere inside it
            remaining_valid = [
                sp
                for sp in t_el.findall(f".//{{{P_NS}}}spTgt")
                if sp.get("spid") and sp.get("spid").isdigit() and int(sp.get("spid")) in valid_ids
            ]
            if not remaining_valid:
                sld.remove(t_el)

        # 2. Deduplicate !! names on the same slide
        seen: Counter[str] = Counter()
        for sh in sl.shapes:
            if sh.name.startswith("!!"):
                seen[sh.name] += 1
                if seen[sh.name] > 1:
                    old = sh.name
                    sh.name = f"{old}_dup{seen[old]}"
                    applied.append(f"Slide {snum:02d}: renamed duplicate '{old}' -> '{sh.name}'")

    # 3. Fix missing <p159:morph> & differing !!title ghosting across consecutive slides
    for idx in range(len(prs.slides) - 1):
        sa, sb = prs.slides[idx], prs.slides[idx + 1]
        ma = {s.name: s for s in sa.shapes if s.name.startswith("!!")}
        mb = {s.name: s for s in sb.shapes if s.name.startswith("!!")}
        heroes = [n for n in (set(ma) & set(mb)) if not n.startswith(CHROME_PREFIXES)]
        tr_b = inspect_transition(sb)
        if heroes and not tr_b.present and not tr_b.cut_intent and not deck_meta.get("reduced_motion", False) and not slide_has_video(sa):
            set_morph(sb, dur=950, mode="replace")
            applied.append(f"Slide {idx + 2:02d}: added missing <p159:morph> transition")
            tr_b = inspect_transition(sb)

        if tr_b.is_morph and "!!title" in ma and "!!title" in mb:
            ta = (ma["!!title"].text_frame.text or "").strip() if getattr(ma["!!title"], "has_text_frame", False) else ""
            tb = (mb["!!title"].text_frame.text or "").strip() if getattr(mb["!!title"], "has_text_frame", False) else ""
            if ta and tb and ta != tb:
                mb["!!title"].name = f"title_s{idx + 2:02d}"
                applied.append(f"Slide {idx + 2:02d}: renamed differing '!!title' -> '{mb['!!title'].name}' to eliminate CJK ghosting")

    prs.save(str(pptx_out))
    return applied


def _specialists(t3, sweep_requested, slideshow, slides):
    """Summarize existing evidence, keeping detailed results under their original keys."""
    checks = {}

    def record(name, status, reason):
        checks[name] = {"status": status, "reason": reason}

    relay = t3.get("relay_qa")
    mixed = t3.get("mixed_deck_motion")
    if relay:
        reason = f"{relay['detected_motion_windows']}/{relay['expected_transitions']} motion windows"
        missing = relay["unverified_checks"]
        state = "PASS" if relay["passed"] else ("PARTIAL" if missing else "NEEDS_VISUAL_REVIEW")
        record("relay", state, ", ".join([reason, *missing]))
    elif mixed and mixed.get("is_mixed"):
        record(
            "relay",
            "PARTIAL",
            f"mixed deck ({mixed['morph_boundaries']} Morph / {mixed['fade_boundaries']} Fade); per-boundary motion checked individually, not an all-Morph deck",
        )
    else:
        record("relay", "SKIPPED", "Requires decoded video of an all-Morph deck without movies or bridges")

    turns = [t["strata_qa"] for t in t3.get("timeline", []) if t.get("strata_qa")]
    if turns:
        failed = sorted({key for t in turns for key in t["failed_checks"]})
        missing = sorted({key for t in turns for key in t.get("unverified_checks", [])})
        reason = f"{len(turns)} spatial windows, flagged {failed}, unverified {missing}"
        record("strata", "PARTIAL" if missing else ("NEEDS_VISUAL_REVIEW" if failed else "PASS"), reason)
    else:
        record("strata", "SKIPPED", "No measurable spatial transition window")

    sweep = t3.get("sweep_qa")
    if sweep and sweep["continuous"] is not None:
        msg = f"Repeated positions {sweep['repeated_positions']}, reversals {sweep['reversals']}"
        record("sweep", "PASS" if sweep["continuous"] else "NEEDS_VISUAL_REVIEW", msg)
    elif sweep_requested:
        record("sweep", "PARTIAL", (sweep or {}).get("reason", "No decoded video"))
    else:
        record("sweep", "SKIPPED", "No playhead color requested")

    if slideshow is not None:
        if not slideshow:
            record("slideshow", "PARTIAL", "No PowerPoint navigation evidence")
        else:
            ok = (slideshow.get("forward_visited") == list(range(1, slides + 1))
                  and slideshow.get("reverse_ok") and slideshow.get("goto_ok") and not slideshow.get("errors"))
            record("slideshow", "PASS" if ok else "FAIL", "Forward, reverse and GoToSlide navigation")
    return checks


def _skipped(tier, reason):
    return dict(tier=tier, skipped=True, passed=False, verification_level="unverified",
                errors=0, warnings=0, findings=[], reason=reason)


def _format_markdown_report(rep: dict[str, Any]) -> str:
    t1 = rep["tier1"]
    t2 = rep["tier2"]
    t3 = rep["tier3"]
    t2_note = t2.get("reason", f"{t2.get('png_count', 0)} PNGs")
    t3_note = t3.get("reason", f"{t3.get('frames', 0)} frames @ {t3.get('fps', 0)} fps")
    lines = [
        "# Apple Keynote PPT — 3-Tier Quality Audit Report",
        "",
        f"- **Input PPTX**: `{rep['input_pptx']}`",
        f"- **Audited PPTX**: `{rep['audited_pptx']}`",
        f"- **Timestamp (UTC)**: `{rep['timestamp_utc']}`",
        f"- **Overall Status**: `{rep.get('status', 'FAIL')}` (Structure: `{'PASS' if rep.get('structure_passed') else 'FAIL'}` · Full Verification: `{'PASS' if rep.get('full_verification_passed') else 'NO'}`)",
        f"- **Auto-Fix Rounds Applied**: `{rep['autofix_rounds']}`",
        "",
        "## Summary by Tier",
        "",
        "| Tier | Scope | Status | Errors | Warnings | Notes |",
        "|---|---|---|---|---|---|",
        f"| Tier 1 | Structure & OOXML | {'PASS' if t1['passed'] else 'FAIL'} | {t1['errors']} | {t1['warnings']} | {t1.get('slides', 0)} slides |",
        f"| Tier 2 | Static Visual (PNG) | {'SKIPPED' if t2.get('skipped') else ('PASS' if t2['passed'] else 'FAIL')} | {t2['errors']} | {t2['warnings']} | {t2_note} |",
        f"| Tier 3 | Dynamic Motion (MP4) | {'SKIPPED' if t3.get('skipped') else ('PASS' if t3['passed'] else 'FAIL')} | {t3['errors']} | {t3['warnings']} | {t3_note} |",
        "",
    ]

    mix = t1.get("transition_mix")
    if mix:
        lines.extend([
            f"Primary transitions across {mix['boundaries']} boundaries · "
            f"Morph {mix['morph_count']} · Fade {len(mix['fade_targets'])} · "
            f"Longest fade run {mix['longest_fade_run']}. Compatibility fallbacks excluded.",
            "",
        ])
    lines.extend(["## Specialist checks", "", "| Check | Status | Evidence |", "|---|---|---|"])
    for name, item in rep["checks"].items():
        lines.append(f"| {name} | {item['status']} | {item['reason']} |")
    lines.append("")

    coverage = rep.get("qa_coverage")
    if coverage:
        tier_levels = coverage.get("tiers", {})
        layout = coverage.get("layout_evidence") or {}
        alignment = coverage.get("video_alignment") or {}
        lines.extend([
            "## Verification coverage",
            "",
            f"- Saved layout evidence — complete {layout.get('complete')}, changed pages {layout.get('changed_slides')}, missing pages {layout.get('missing_slides')}, diversity {layout.get('rendered_layout_diversity_score')}.",
            f"- Video holds — matched pages {alignment.get('matched', [])}, unmatched pages {alignment.get('unmatched', [])}, scheduled duration consistent {coverage.get('duration_consistent')}.",
            f"- PNG files supplied {coverage['png_count']} / {coverage['expected_png_count']} required. Movie boundaries awaiting a match {coverage['unmatched_movie_targets']}.",
            f"- Composition mode: `{coverage.get('composition_mode', 'unknown')}` (bespoke manual builds are not automatic-capability evidence)",
            f"- Tier 1 evidence: `{tier_levels.get('tier1', 'structural_xml')}` · Tier 2 evidence: `{tier_levels.get('tier2', 'unverified')}` · Tier 3 evidence: `{tier_levels.get('tier3', 'unverified')}`",
            f"- Continuity audit ran: `{'yes' if coverage.get('continuity_audit') else 'no'}` · Rendered PNG frames: `{'yes' if coverage.get('rendered_png_frames') else 'no'}` · Rendered MP4 video: `{'yes' if coverage.get('rendered_mp4_video') else 'no'}` · Human visual review: `{'yes' if coverage.get('human_visual_review') else 'no'}`",
            "",
        ])

    if "continuity" in rep:
        continuity = rep["continuity"]
        stats = continuity["metrics"]
        lines.extend([
            "## Direct slide entries",
            "",
            f"Direct entries {stats['direct_cut_count']} · To review {stats['11_unexpected_hard_cut_count']}",
            "",
        ])
        if continuity.get("advisories"):
            lines.extend([
                "## Motion Rhythm & Sweep Advisories",
                "",
                f"- Observed motion classes: `{stats.get('observed_motion_distribution', {})}` · Whole-slide sweeps: `{stats.get('whole_slide_sweep_count', 0)}`",
            ])
            for adv in continuity["advisories"]:
                code = adv.get("code", "")
                span = f"S{adv['from']:02d}→S{adv['to']:02d}" if ("from" in adv and "to" in adv) else "Deck"
                cert = adv.get("certainty", "heuristic")
                lines.append(f"- `{code}` ({cert}, {span}): `{adv}`")
            lines.append("")
        failed = [key for key, ok in continuity["showcase_checks"].items() if not ok]
        if failed:
            lines.extend(["## Failed showcase checks", "", *(f"- {name}" for name in failed), ""])
        for edge in continuity["transitions"]:
            if not edge["has_visual_effect"] or edge["entry_reason"] == "through_black":
                detail = (edge["movie_evidence"] or {}).get("reason", "")
                lines.append(f"- {edge['from']} → {edge['to']} · {edge['entry_reason']} {detail}".rstrip())
        lines.append("")
    elif t1.get("direct_entries"):
        lines.extend(["## Direct slide entries", ""])
        for entry in t1["direct_entries"]:
            reason = entry["intent"] or ("movie_unverified" if entry["after_video"] else "unplanned")
            lines.append(f"- {entry['to'] - 1} → {entry['to']} · {reason}")
        lines.append("")

    if rep["autofixes_applied"]:
        lines.append("## Deterministic Auto-Fixes Applied")
        lines.append("")
        for fx in rep["autofixes_applied"]:
            lines.append(f"- {fx}")
        lines.append("")

    for label, tier_res in (("Tier 1 Findings", t1), ("Tier 2 Findings", t2), ("Tier 3 Findings", t3)):
        findings = tier_res.get("findings", [])
        lines.append(f"## {label} ({len(findings)})")
        lines.append("")
        if not findings:
            lines.append("- None")
        else:
            for f in findings:
                s_tag = f"Slide {f['slide']:02d}" if f.get("slide") else "Deck"
                lines.append(f"- **[{f['severity'].upper()}]** `{f['code']}` ({f['certainty']}, {s_tag}): {f['message']}")
        lines.append("")

    return "\n".join(lines)


def _validate_sweep(sweep_color, sweep_window, mp4_path, export_com):
    if sweep_color is not None:
        bytes_to_rgb(sweep_color)
        if not (mp4_path or export_com):
            raise ValueError("Sweep analysis requires --mp4 or --export-com")
    if sweep_window is not None and (not sweep_color or len(sweep_window) != 2
                                     or not all(isinstance(i, int) for i in sweep_window)
                                     or not 0 <= sweep_window[0] < sweep_window[1]):
        raise ValueError("Sweep window requires a color and 0 <= start < stop")


def run_qa(
    pptx_path: str | Path,
    *,
    out_dir: str | Path | None = None,
    png_dir: str | Path | None = None,
    mp4_path: str | Path | None = None,
    auto_fix: bool = False,
    max_fix_rounds: int = 3,
    export_com: bool = False,
    use_timings: bool = True,
    verify_slideshow: bool = False,
    export_clips: bool = False,
    visual_reviewed: bool = False,
    continuity_profile: str | None = None,
    movie_boundaries: dict[int, int] | None = None,
    sweep_color: str | None = None,
    sweep_window: tuple[int, int] | None = None,
) -> dict[str, Any]:
    """Run Tier 1 -> optional bounded auto-fix -> optional COM export -> Tier 2 -> Tier 3 QA."""
    _validate_sweep(sweep_color, sweep_window, mp4_path, export_com)
    src = Path(pptx_path).resolve()
    odir = Path(out_dir).resolve() if out_dir else (src.parent / f"{src.stem}_qa")
    odir.mkdir(parents=True, exist_ok=True)

    current_pptx = src
    fixes_log: list[str] = []
    replica_changes_log: list[dict[str, Any]] = []
    rounds = 0

    t1 = audit_structure(current_pptx)
    if auto_fix and max_fix_rounds > 0 and t1.get("slides"):
        while rounds < max_fix_rounds:
            has_fixable = any(f.get("autofixable") for f in t1.get("findings", []))
            if not has_fixable:
                break
            rounds += 1
            fixed_copy = odir / f"{src.stem}_fixed_r{rounds}.pptx"
            round_rep_changes: list[dict[str, Any]] = []
            applied = apply_deterministic_autofixes(current_pptx, fixed_copy, replica_changes=round_rep_changes)
            if not applied:
                break
            fixes_log.extend(applied)
            replica_changes_log.extend(round_rep_changes)
            current_pptx = fixed_copy
            t1 = audit_structure(current_pptx)

    if replica_changes_log:
        (odir / "replica_sync_changes.json").write_text(
            json.dumps(
                {
                    "input_pptx": str(src),
                    "output_pptx": str(current_pptx),
                    "changes_count": len(replica_changes_log),
                    "changes": replica_changes_log,
                },
                indent=2,
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )

    eff_png_dir = Path(png_dir).resolve() if png_dir else None
    eff_mp4_path = Path(mp4_path).resolve() if mp4_path else None

    com_report: dict[str, Any] | None = None
    readable = t1.get("slides", 0) > 0
    # Evidence exported before a repair cannot establish the state of the repaired file.
    if fixes_log:
        eff_png_dir = eff_mp4_path = None
    if readable and export_com and is_powerpoint_available():
        com_png_dir = eff_png_dir or (odir / f"{current_pptx.stem}_png" if fixes_log else odir / "slides_png")
        com_mp4 = eff_mp4_path or (odir / f"{current_pptx.stem}.mp4")
        try:
            com_report = run_com_pipeline(
                current_pptx, export_png_dir=com_png_dir, export_mp4_path=com_mp4,
                use_timings=use_timings, verify_slideshow=verify_slideshow,
            )
            eff_png_dir, eff_mp4_path = com_png_dir, com_mp4
        except (PowerPointComError, subprocess.SubprocessError, OSError) as exc:
            com_report = {"ok": False, "errors": [str(exc)]}
            eff_png_dir = eff_mp4_path = None

    reason = None
    if not readable:
        reason = "Cannot read presentation"
    elif com_report and not com_report["ok"]:
        reason = "PowerPoint export failed"
    elif fixes_log and not com_report:
        reason = "Re-export PNG and MP4 from the repaired copy"
    if reason:
        t2, t3 = _skipped(2, reason), _skipped(3, reason)
    else:
        t2 = audit_visual(current_pptx, png_dir=eff_png_dir, out_dir=odir)
        t3 = audit_motion(current_pptx, mp4_path=eff_mp4_path, out_dir=odir, export_clips=export_clips,
                          png_files=t2.get("png_files"), sweep_color=sweep_color, sweep_window=sweep_window)
    ss = (com_report or {}).get("slideshow_verification") or {}
    checks = _specialists(t3, sweep_color is not None, ss if verify_slideshow else None, t1["slides"])
    states = {c["status"] for c in checks.values()}

    # Human sign-off cannot replace a missing or incomplete evidence tier.
    png_complete = t2.get("verification_level") == "rendered_png_frames" and t2.get("png_count") == t1["slides"]
    video_decoded = t3.get("verification_level") == "rendered_mp4_video" and t3.get("frames", 0) >= 4
    alignment = t3.get("video_alignment")
    video_consistent = t3.get("duration_consistent", True) and not (alignment and alignment["unmatched"])
    t1_ok = bool(t1["passed"])
    t2_skip = bool(t2.get("skipped"))
    t3_skip = bool(t3.get("skipped"))

    has_error = (not t1_ok) or (not t2_skip and not t2["passed"]) or (not t3_skip and not t3["passed"])
    needs_review = any(
        f.get("certainty") == "needs_visual_review"
        for tier in (t1, t2, t3)
        for f in tier.get("findings", [])
    )

    has_error |= "FAIL" in states or bool(com_report and not com_report["ok"])
    needs_review |= "NEEDS_VISUAL_REVIEW" in states
    continuity = None
    if readable and (continuity_profile is not None or movie_boundaries):
        from .transition_audit import audit_continuity

        continuity = audit_continuity(
            current_pptx, profile=continuity_profile or "standard", out_json=odir / "continuity_audit.json",
            mp4_path=eff_mp4_path if video_decoded else None, movie_boundaries=movie_boundaries,
            _measured_timing=t3.get("measured_timing_summary"),
        )
        has_error |= not continuity["passed"]
        needs_review |= continuity["needs_visual_review"]
    else:
        # The default QA route must not silently approve a timer-only cut either.
        needs_review |= any(not edge["intent"] for edge in t1.get("direct_entries", []))
    # A reviewer can resolve heuristic flags but cannot supply absent movie evidence.
    matched = set(continuity["metrics"]["matched_movie_targets"]) if continuity else set()
    pending_movies = [
        entry["to"] for entry in t1.get("direct_entries", [])
        if entry["after_video"] and not entry["intent"] and entry["to"] not in matched
    ]
    relay = t3.get("relay_qa") or {}
    unresolved_motion = (relay.get("jump_frame_indices") or relay.get("black_frames")
                         or (t3.get("sweep_qa") or {}).get("continuous") is False)
    bindings = t1.get("replica_sync") or {}
    pending_bindings = bindings.get("conflict_count", 0) + bindings.get("stale_count", 0)
    if has_error:
        status = "FAIL"
    elif t2_skip or t3_skip or not png_complete or not video_decoded or "PARTIAL" in states:
        status = "PARTIAL" if t1_ok else "SKIPPED"
    elif pending_bindings or not video_consistent or pending_movies or unresolved_motion or (needs_review and not visual_reviewed):
        status = "NEEDS_VISUAL_REVIEW"
    else:
        status = "PASS"

    structure_passed = t1_ok
    full_verification_passed = (status == "PASS")
    overall_passed = full_verification_passed
    # Machine-readable coverage summary: which evidence classes were actually produced,
    # so downstream consumers cannot mistake structural PASS for full verification.
    qa_coverage = {
        "composition_mode": t1.get("composition_mode", "unknown"),
        "tiers": {
            "tier1": t1.get("verification_level", "structural_xml"),
            "tier2": t2.get("verification_level", "unverified"),
            "tier3": t3.get("verification_level", "unverified"),
        },
        "continuity_audit": continuity is not None,
        "rendered_png_frames": not t2_skip and png_complete,
        "png_count": t2.get("png_count", 0),
        "expected_png_count": t1["slides"],
        "rendered_mp4_video": not t3_skip and video_decoded,
        "unmatched_movie_targets": pending_movies,
        "human_visual_review": bool(visual_reviewed),
        "layout_evidence": t1.get("layout_evidence"),
        "video_alignment": alignment,
        "scheduled_duration_sec": t3.get("scheduled_duration_sec"),
        "duration_consistent": t3.get("duration_consistent") if t3.get("scheduled_duration_sec") is not None else None,
    }
    report: dict[str, Any] = {
        "input_pptx": str(src),
        "audited_pptx": str(current_pptx),
        "timestamp_utc": datetime.now(timezone.utc).isoformat(),
        "autofix_rounds": rounds,
        "autofixes_applied": fixes_log,
        "status": status,
        "structure_passed": structure_passed,
        "full_verification_passed": full_verification_passed,
        "passed": overall_passed,
        "qa_coverage": qa_coverage,
        "checks": checks,
        "tier1": t1,
        "tier2": t2,
        "tier3": t3,
    }
    if com_report is not None:
        report["com_report"] = com_report
    if continuity is not None:
        report["continuity"] = continuity

    (odir / "qa_report.json").write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
    (odir / "qa_report.md").write_text(_format_markdown_report(report), encoding="utf-8")
    return report


def main() -> None:
    ap = argparse.ArgumentParser(description="Run 3-tier Apple Keynote PPT QA.")
    ap.add_argument("--check-env", action="store_true", help="Probe optional tools without starting them")
    ap.add_argument("--sweep-color", help="Measure a vertical playhead in rendered video (RRGGBB)")
    ap.add_argument("--sweep-window", nargs=2, type=int, metavar=("START", "STOP"),
                    help="Frame window, zero-based, exclusive stop")
    ap.add_argument("--verify-slideshow", action="store_true", help="Check live navigation with --export-com")
    ap.add_argument("pptx", nargs="?", type=Path, help="Input .pptx deck path")
    ap.add_argument("--out-dir", type=Path, default=None, help="Directory for reports, contact sheets, and strips")
    ap.add_argument("--png-dir", type=Path, default=None, help="Existing slide PNG export directory")
    ap.add_argument("--mp4", type=Path, default=None, help="Existing rendered MP4 preview video")
    ap.add_argument("--continuity-profile", choices=("standard", "showcase"), help="Audit physical slide boundaries")
    ap.add_argument("--movie-boundary", action="append", nargs=2, type=int, metavar=("SLIDE", "FRAME"),
                    help="Incoming slide (1-based) and its first decoded MP4 frame (0-based). Repeat per handoff.")
    ap.add_argument("--auto-fix", action="store_true", help="Apply bounded deterministic auto-fixes to a copy")
    ap.add_argument("--max-fix-rounds", type=int, default=3, help="Max auto-fix iterations")
    ap.add_argument("--export-com", action="store_true", help="Export PNG & MP4 via Windows PowerPoint COM before Tier 2/3")
    args = ap.parse_args()
    if args.check_env:
        if len(sys.argv) != 2:
            ap.error("--check-env is standalone")
        from importlib.util import find_spec

        from .blender_renderer import detect_blender

        print(json.dumps(dict(powerpoint_com=is_powerpoint_available(), blender=bool(detect_blender()),
                              pyav=find_spec("av") is not None, ffmpeg=bool(shutil.which("ffmpeg")),
                              ffprobe=bool(shutil.which("ffprobe")))))
        return
    if not args.pptx:
        ap.error("Provide a PPTX or use --check-env")
    if args.verify_slideshow and not args.export_com:
        ap.error("--verify-slideshow requires --export-com")
    try:
        _validate_sweep(args.sweep_color, args.sweep_window, args.mp4, args.export_com)
    except ValueError as exc:
        ap.error(str(exc))
    boundaries = dict(args.movie_boundary or [])
    if len(boundaries) != len(args.movie_boundary or []):
        ap.error("Only one frame index may be supplied per movie boundary")

    rep = run_qa(
        args.pptx,
        out_dir=args.out_dir,
        png_dir=args.png_dir,
        mp4_path=args.mp4,
        continuity_profile=args.continuity_profile,
        movie_boundaries=boundaries,
        auto_fix=args.auto_fix,
        max_fix_rounds=args.max_fix_rounds,
        export_com=args.export_com,
        verify_slideshow=args.verify_slideshow,
        sweep_color=args.sweep_color,
        sweep_window=tuple(args.sweep_window) if args.sweep_window else None,
    )
    t2_s = "skip" if rep["tier2"].get("skipped") else f"err={rep['tier2']['errors']}"
    t3_s = "skip" if rep["tier3"].get("skipped") else f"err={rep['tier3']['errors']}"
    print(
        f"[QA] {rep['status']} | "
        f"T1(err={rep['tier1']['errors']}, warn={rep['tier1']['warnings']}) | "
        f"T2({t2_s}) | "
        f"T3({t3_s})"
    )
    failed = not rep["structure_passed"] or rep["status"] == "FAIL"
    if args.auto_fix:
        bindings = rep["tier1"].get("replica_sync") or {}
        pending = bindings.get("conflict_count", 0) + bindings.get("stale_count", 0)
        if rep["autofixes_applied"]:
            print(f"Updated copy: {rep['audited_pptx']}")
        else:
            print("No changes applied. No updated copy selected.")
        if pending:
            print(f"Review required for {pending} unresolved replica issue(s). See qa_report.md before presenting.")
            sys.exit(1 if failed else 2)
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
