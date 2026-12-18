"""Stage P4 Proof Pack, Side-by-Side 1x/0.5x Comparisons, PTS Audits & 8x6 QA Calibration."""
from __future__ import annotations

import json
import shutil
import sys
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parent.parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

import av
import numpy as np
from PIL import Image, ImageDraw, ImageFont
from pptx.util import Inches

from examples.motion_showcase.build_motion_showcase import _render_chart_card
from examples.relay.run_p1_calibration import make_crosshair_grid
from scripts import (
    DeckBuilder,
    apply_type_relay,
    audit_continuity,
    check_actor_identity,
    measure_optical_scan_drift,
    verify_saved_relay_pptx,
)
from scripts.frame_scan import iter_frames
from scripts.morph_engine import set_morph
from scripts.motion_timeline import EasingCurve, MotionTimeline, TimelineAction, TimelineStage, TimingRelation
from scripts.relay_qa import (
    build_editable_media_inventory,
    check_duplicate_metric_residue,
    check_live_deck_click_discipline,
    measure_all_transitions_pts,
)
from scripts.strata_qa import audit_spatial_transition


def _font(pt: int):
    for fp in ("C:/Windows/Fonts/segoeui.ttf", "C:/Windows/Fonts/msyh.ttc"):
        if Path(fp).is_file():
            try:
                return ImageFont.truetype(fp, pt)
            except Exception:
                pass
    return ImageFont.load_default()


def _write_mp4_from_frames(frames: list[np.ndarray], out_mp4: Path, *, fps: int = 60) -> Path:
    out_mp4.parent.mkdir(parents=True, exist_ok=True)
    h, w = frames[0].shape[:2]
    with av.open(str(out_mp4), mode="w") as container:
        stream = container.add_stream("libx264", rate=fps)
        stream.width = w
        stream.height = h
        stream.pix_fmt = "yuv420p"
        stream.options = {"crf": "18", "preset": "veryfast"}
        for arr in frames:
            vf = av.VideoFrame.from_ndarray(arr, format="rgb24")
            for pkt in stream.encode(vf):
                container.mux(pkt)
        for pkt in stream.encode(None):
            container.mux(pkt)
    return out_mp4


def _build_side_by_side_comparison(
    left_mp4: Path,
    right_mp4: Path,
    out_1x: Path,
    out_05x: Path,
    *,
    left_label: str,
    right_label: str,
    left_pts_range: tuple[float, float] = (18.0, 32.0),
    right_pts_range: tuple[float, float] = (0.0, 14.0),
) -> None:
    """Assemble clean PIL+PyAV 1920x1080 side-by-side 1x and 0.5x comparison videos without ffmpeg drawtext."""
    def samples(path, interval):
        first, last = interval
        prev = None
        n = 0
        for _, pts, rgb in iter_frames(path, width=960):
            if pts < first:
                prev = rgb
                continue
            while first + n / 60 < min(pts, last):
                yield prev if prev is not None else rgb
                n += 1
            if pts >= last:
                return
            prev = rgb
        if prev is not None and first + n / 60 <= min(pts, last):
            yield prev

    # Preserve each source's elapsed time. Hold the shorter film on its
    # last frame. The second stream uses the same samples at half the rate.
    from itertools import zip_longest

    out_1x.parent.mkdir(parents=True, exist_ok=True)
    out_05x.parent.mkdir(parents=True, exist_ok=True)
    title = Image.new("RGB", (1920, 1080), (10, 12, 18))
    d = ImageDraw.Draw(title)
    d.text((20, 238), left_label, fill=(255, 168, 120), font=_font(24))
    d.text((972, 238), right_label, fill=(110, 225, 255), font=_font(24))
    d.text((20, 60), "v3.2.1 Baseline vs. v3.3.0 RELAY | Slides 12-17", fill=(235, 240, 250), font=_font(30))
    with av.open(str(out_1x), mode="w") as normal, av.open(str(out_05x), mode="w") as slow:
        streams = [(target, target.add_stream("libx264", rate=rate)) for target, rate in ((normal, 60), (slow, 30))]
        for _, stream in streams:
            stream.width, stream.height, stream.pix_fmt = 1920, 1080, "yuv420p"
            stream.options = {"crf": "18", "preset": "veryfast"}
        left, right = samples(left_mp4, left_pts_range), samples(right_mp4, right_pts_range)
        count = 0
        for pair in zip_longest(left, right):
            if count == 0 and any(im is None for im in pair):
                raise ValueError("No frames in comparison interval")
            for x, im in zip((12, 964), pair):
                if im is not None:
                    title.paste(Image.fromarray(im).resize((944, 531), Image.Resampling.BILINEAR), (x, 280))
            frame = np.asarray(title)
            for target, stream in streams:
                for packet in stream.encode(av.VideoFrame.from_ndarray(frame, format="rgb24")):
                    target.mux(packet)
            count += 1
        if not count:
            raise ValueError("Empty comparison")
        for target, stream in streams:
            for packet in stream.encode(None):
                target.mux(packet)


def _save_transition_strips_and_worst_crop(
    pts_report: dict[str, Any],
    mp4_path: Path,
    strips_dir: Path,
    prefix: str,
) -> list[dict[str, Any]]:
    strips_dir.mkdir(parents=True, exist_ok=True)
    saved: list[dict[str, Any]] = []
    measured = [w for w in pts_report["transitions"] if w["status"] == "measured"]
    if not measured:
        return saved
    pcts = [0.0, 0.10, 0.25, 0.50, 0.75, 0.90, 1.0]
    wanted = {round(w["start_frame"] + p * (w["end_frame"] - w["start_frame"])) for w in measured for p in pcts}
    wanted.update(w["peak_frame"] for w in measured)
    frames = {i: rgb for i, _, rgb in iter_frames(mp4_path, width=960, wanted=wanted)}
    for w in measured:
        f0, f1 = w["start_frame"], w["end_frame"]
        tw, th = 320, 180
        strip = Image.new("RGB", (tw * 7, th + 38), (12, 14, 20))
        d = ImageDraw.Draw(strip)
        f = _font(14)
        d.text((10, 8), f"{prefix} S{w['from_slide']:02d}->S{w['to_slide']:02d} ({w['measured_duration_ms']}ms)", fill=(235, 240, 250), font=f)
        for idx, p in enumerate(pcts):
            fi = round(f0 + p * (f1 - f0))
            strip.paste(Image.fromarray(frames[fi]).resize((tw, th), Image.Resampling.BILINEAR), (idx * tw, 36))
            d.text((idx * tw + 8, 42), f"{int(p*100)}% (f{fi})", fill=(255, 224, 90), font=f)
        sp = strips_dir / f"{prefix}_s{w['from_slide']:02d}_to_s{w['to_slide']:02d}_strip.png"
        strip.save(sp)

        # Peak inter-frame change is a review cue, not necessarily a defect.
        f50 = round(f0 + 0.5 * (f1 - f0))
        peak = strips_dir / f"{prefix}_s{w['to_slide']:02d}_peak.png"
        Image.fromarray(frames[w["peak_frame"]]).save(peak)
        h, ww = frames[f50].shape[:2]
        crop = Image.fromarray(frames[f50][h // 6 : (5 * h) // 6, ww // 6 : (5 * ww) // 6])
        cp = strips_dir / f"{prefix}_s{w['from_slide']:02d}_to_s{w['to_slide']:02d}_mid_crop.png"
        crop.save(cp)
        saved.append({"transition": f"{w['from_slide']}->{w['to_slide']}", "strip": str(sp), "mid_crop": str(cp), "peak": str(peak)})
    return saved


def run_8_neg_6_pos_calibration(review_root: Path) -> dict[str, Any]:
    """Run all 8 negative samples (must FAIL) & 6 positive samples (must PASS) using existing thresholds."""
    tmp_cal = review_root / "reports" / "_calib_tmp"
    tmp_cal.mkdir(parents=True, exist_ok=True)
    neg: dict[str, Any] = {}
    pos: dict[str, Any] = {}

    # Base synthetic test images
    flat_img = Image.new("RGB", (640, 360), (14, 18, 28))
    d = ImageDraw.Draw(flat_img)
    d.rounded_rectangle([140, 70, 500, 290], radius=24, fill=(32, 44, 72), outline=(90, 200, 250), width=3)
    d.text((210, 160), "AEROCORE UI", fill=(245, 248, 255), font=_font(32))
    shift_img = Image.new("RGB", (640, 360), (14, 18, 28))
    d2 = ImageDraw.Draw(shift_img)
    d2.rounded_rectangle([240, 70, 580, 290], radius=24, fill=(38, 60, 96), outline=(168, 148, 255), width=3)
    d2.text((290, 160), "METRICS 21.4", fill=(245, 248, 255), font=_font(32))

    # --- 8 NEGATIVES ---
    # N1: Whole-slide hard cut
    hc_frames = [np.asarray(flat_img)] * 6 + [np.asarray(shift_img)] * 6
    hc_res = audit_spatial_transition(hc_frames, expected_3d=False, decode_width=320)
    neg["neg_1_hard_cut"] = {"passed": hc_res["passed"], "failed_checks": hc_res["failed_checks"]}

    # N2: Crossfade ghosting
    cf_frames = []
    a0, a1 = np.asarray(flat_img, dtype=np.float32), np.asarray(shift_img, dtype=np.float32)
    for k in range(15):
        al = k / 14.0
        cf_frames.append(np.clip((1 - al) * a0 + al * a1, 0, 255).astype(np.uint8))
    cf_res = audit_spatial_transition(cf_frames, expected_3d=False, decode_width=320)
    neg["neg_2_crossfade_ghosting"] = {"passed": cf_res["passed"], "failed_checks": cf_res["failed_checks"]}

    # N3: Optical Scan > 2px interior drift (synthesize window sliding while crosshair lags 6px!)
    bright_p, dim_p, crosshairs = make_crosshair_grid(tmp_cal / "grid_b.png", tmp_cal / "grid_d.png")
    with Image.open(bright_p) as ib, Image.open(dim_p) as idim:
        b_arr = np.asarray(ib.convert("RGB"))
        d_arr = np.asarray(idim.convert("RGB"))
    drift_frames = []
    for k in range(25):
        wx = int(560 + (k / 24.0) * 600)
        wy = 540
        yy, xx = np.ogrid[:1080, :1920]
        mask = (xx - wx) ** 2 + (yy - wy) ** 2 <= 259 ** 2
        shifted_bright = np.roll(b_arr, shift=(6, 0), axis=(1, 0))
        fr = d_arr.copy()
        fr[mask] = shifted_bright[mask]
        drift_frames.append(fr)
    drift_mp4 = _write_mp4_from_frames(drift_frames, tmp_cal / "neg3_drift.mp4", fps=30)
    drift_res = measure_optical_scan_drift(drift_mp4, bright_p, crosshairs, dim_base_image=dim_p, window_radius_px=259.0, margin_px=28.0)
    neg["neg_3_optical_scan_drift"] = {"passed": drift_res["passed_2px"], "max_drift_px": drift_res["max_drift_px"]}

    # N4: Decorative-only Morph (no foreground hero!)
    dk_dec = DeckBuilder(cache_dir=tmp_cal)
    for i in range(2):
        sl = dk_dec.new_slide()
        dk_dec.glow(sl, 3 + i * 5, 3, 3, "5AC8FA", slot=1)
        if i:
            set_morph(sl, dur=700)
    dec_chk = check_actor_identity(dk_dec.prs.slides[0], dk_dec.prs.slides[1], "!!glow1")
    dec_pptx = tmp_cal / "neg4_deco.pptx"
    dk_dec.save(dec_pptx)
    dec_cont = audit_continuity(dec_pptx)
    neg["neg_4_decorative_only"] = {
        "identity_verified": dec_chk["verified"],
        "reason": dec_chk["fallback_reason"],
        "continuity_rate": dec_cont["metrics"]["1_subject_continuity_rate"],
        "passed": dec_chk["verified"] or dec_cont["metrics"]["1_subject_continuity_rate"] > 0.0,
    }

    # N5: Baked duplicate metric residue on chart PNG
    baked_chart = _render_chart_card(tmp_cal / "neg5_baked_chart.png", omit_bar_indices=())
    res5 = check_duplicate_metric_residue(baked_chart)
    neg["neg_5_duplicate_metric_residue"] = {"passed": res5["passed"], "ink_ratio": res5["ink_ratio"]}

    # N6: Single-frame jump
    jump_mp4 = _write_mp4_from_frames(
        [np.asarray(flat_img)] * 8 + [np.asarray(shift_img)] + [np.asarray(flat_img)] * 8,
        tmp_cal / "neg6_jump.mp4",
        fps=30,
    )
    dk_jump = DeckBuilder(cache_dir=tmp_cal)
    dk_jump.new_slide()
    dk_jump.new_slide()
    set_morph(dk_jump.prs.slides[1], dur=500)
    jp_pptx = tmp_cal / "neg6.pptx"
    dk_jump.save(jp_pptx)
    pts6 = measure_all_transitions_pts(jp_pptx, jump_mp4, decode_width=320)
    neg["neg_6_single_frame_jump"] = {"passed": not bool(pts6["single_frame_jumps"]), "hard_cuts": pts6["hard_cut_targets"], "jumps": pts6["single_frame_jumps"]}

    # N7: Local pacing monotony masked by long ending
    dk_plat = DeckBuilder(cache_dir=tmp_cal)
    flat_png = tmp_cal / "neg7_card.png"
    flat_img.save(flat_png)
    for i, dur in enumerate((None, 1050, 1070, 1040, 1080, 1060, 1050, 2400)):
        sl = dk_plat.new_slide()
        p = sl.shapes.add_picture(str(flat_png), Inches(1 + i * 0.7), Inches(1.5), Inches(3.0), Inches(1.8))
        p.name = "!!card"
        if dur:
            set_morph(sl, dur=dur)
    plat_pptx = tmp_cal / "neg7_plateau.pptx"
    dk_plat.save(plat_pptx)
    plat_aud = audit_continuity(plat_pptx)
    has_flat = any(a["code"] == "LOCAL_PACING_FLATNESS" for a in plat_aud["advisories"])
    neg["neg_7_local_pacing_with_long_tail"] = {"passed": not has_flat, "advisories": [a["code"] for a in plat_aud["advisories"]]}

    # N8: Extra on_click animation in live deck
    dk_clk = DeckBuilder(cache_dir=tmp_cal)
    sl_clk = dk_clk.new_slide()
    sh_clk = dk_clk.rect(sl_clk, 2, 2, 3, 1.5, fill="223344", name="!!card")
    tl = MotionTimeline(slide_index=1)
    tl.add_action(TimelineAction(shape_id=sh_clk.shape_id, stage=TimelineStage.CONTENT_ENTRANCE, relation=TimingRelation.AFTER_PREVIOUS, duration=400, easing=EasingCurve.DECELERATED_GLIDE, trigger="on_click"))
    tl.apply_to_slide(sl_clk)
    clk_pptx = tmp_cal / "neg8_extra_click.pptx"
    dk_clk.save(clk_pptx)
    clk_res = check_live_deck_click_discipline(clk_pptx)
    neg["neg_8_extra_click_live"] = {"passed": clk_res["passed"], "extra_click_slides": clk_res["extra_click_effect_slides"]}

    # --- 6 POSITIVES ---
    # P1 is a deterministic synthetic control. Native playback is checked separately.
    from scripts.strata_stage import SpatialStage

    stage = SpatialStage(flat_img, [{"box": [0.21, 0.18, 0.59, 0.64], "role": "main_canvas", "height": 135}],
                         width=640, choreography="pure_rotation")
    turn = [np.asarray(stage.composite(t), dtype=np.uint8) for t in np.linspace(0.08, 0.48, 28)]
    p1_res = audit_spatial_transition(turn, reference_bg=stage.background, expected_3d=True)
    pos["pos_1_stable_rotation"] = {
        "passed": p1_res["passed"], "failed": p1_res["failed_checks"], "source": "synthetic_pure_rotation",
    }

    # P2: Controlled micro-motion (scale_cue=0.98->1.00 A/B verified)
    ab_json = review_root / "proof" / "experiments" / "p2_experiments_verdict.json"
    if ab_json.is_file():
        ab = json.loads(ab_json.read_text(encoding="utf-8"))["scale_cue_ab"]["scale_098"]
        pos["pos_2_controlled_micro_motion"] = {"passed": bool(ab["exact_100pct_settle"]), "width_diff_px": ab["width_diff_px"]}
    else:
        pos["pos_2_controlled_micro_motion"] = {"passed": False, "unverified": "p2_experiments_verdict.json_missing"}

    # P3: Normal reading dwell (20-slide recorded edition)
    rec_pptx = review_root / "candidate" / "aerocore_s1_relay_recorded.pptx"
    rec_aud = audit_continuity(rec_pptx, profile="showcase")
    pos["pos_3_reading_dwell_recorded"] = {
        "passed": bool(rec_aud["passed"] and not rec_aud["advisories"] and rec_aud["metrics"]["8_static_reading_time_sec"] >= 30.0),
        "reading_sec": rec_aud["metrics"]["8_static_reading_time_sec"],
        "advisories": rec_aud["advisories"],
    }

    # P4: Clean reverse navigation (6-slide & 20-slide live PowerPoint VerifySlideShow)
    live6_ss = json.loads((review_root / "candidate" / "relay_demos_summary.json").read_text(encoding="utf-8")).get("slideshow_checks", {})
    six_ss = live6_ss.get("six_slide_live", {})
    pos["pos_4_reverse_navigation"] = {
        "passed": bool(six_ss.get("reverse_ok") and six_ss.get("goto_ok") and not six_ss.get("errors")),
        "slideshow": six_ss,
    }

    # P5: Editable Type Relay + clean chart (zero residue)
    dk_tr = DeckBuilder(cache_dir=tmp_cal)
    sa, sb = dk_tr.new_slide(), dk_tr.new_slide()
    dk_tr.text(sa, 1, 2, 8, 1.2, "29.8 dBA", size=44, name="!!metric")
    dk_tr.text(sb, 1, 2, 8, 1.2, "21.4 dBA", size=44, name="!!metric")
    tr_res = apply_type_relay(sa, sb, preferred_option="byChar", dur_ms=800)
    clean_chart = _render_chart_card(tmp_cal / "pos5_clean_chart.png", omit_bar_indices=(2,))
    res5_clean = check_duplicate_metric_residue(clean_chart)
    pos["pos_5_editable_type_relay_and_clean_chart"] = {
        "passed": bool(tr_res["selected_option"] == "byWord" and res5_clean["passed"]),
        "type_relay": tr_res["selected_option"],
        "chart_ink_ratio": res5_clean["ink_ratio"],
    }

    # P6: Verified Optical Scan (real PowerPoint 16.0 Build 20625 ellipse <= 2px drift)
    p1_cal = json.loads((review_root / "reports" / "p1_calibration_results.json").read_text(encoding="utf-8"))
    el_drift = p1_cal["optical_scan_ellipse"]["drift"]
    pos["pos_6_verified_optical_scan"] = {
        "passed": bool(el_drift["passed_2px"]),
        "mean_drift_px": el_drift["mean_drift_px"],
        "max_drift_px": el_drift["max_drift_px"],
    }

    return {
        "negative_samples": neg,
        "positive_samples": pos,
        "all_negatives_failed": all(not v["passed"] for v in neg.values()),
        "all_positives_passed": all(v["passed"] for v in pos.values()),
    }


def main(*, skip_video_compare: bool = False) -> None:
    review_root = REPO_ROOT / "build" / "330-review"
    cand = review_root / "candidate"
    proof = review_root / "proof"
    reports = review_root / "reports"

    reports.mkdir(parents=True, exist_ok=True)
    pts_reports = {}
    mode_log = {}
    inventories = {}
    click_discipline = {}
    strips_index = {}

    targets = [
        ("baseline_20_live", review_root / "baseline" / "aerocore_s1_live.pptx", review_root / "baseline" / "aerocore_s1_live_ppt.mp4"),
        ("candidate_6slide_live", cand / "aerocore_s1_6slide_relay_live.pptx", proof / "aerocore_s1_6slide_relay_live_ppt.mp4"),
        ("candidate_20_live", cand / "aerocore_s1_relay_live.pptx", proof / "aerocore_s1_relay_live_ppt.mp4"),
        ("candidate_20_recorded", cand / "aerocore_s1_relay_recorded.pptx", proof / "aerocore_s1_relay_recorded_ppt.mp4"),
        ("software_demo", cand / "software_relay_demo.pptx", proof / "software_relay_demo_ppt.mp4"),
    ]
    for label, pptx_p, mp4_p in targets:
        if label == "baseline_20_live" and not pptx_p.is_file():
            continue
        actual = verify_saved_relay_pptx(pptx_p)
        mode_log[pptx_p.stem] = {
            "transitions": actual["transitions"],
            "timers": sum(sl["adv_tm_ms"] is not None for sl in actual["slides"]),
            "videos": sum(sl["has_video"] for sl in actual["slides"]),
        }
        if mp4_p.is_file():
            rep = measure_all_transitions_pts(pptx_p, mp4_p, decode_width=480)
            pts_reports[label] = rep
            strips_index[label] = _save_transition_strips_and_worst_crop(rep, mp4_p, proof / "strips", label)
        inventories[label] = build_editable_media_inventory(pptx_p)
        if "live" in label or label == "software_demo":
            click_discipline[label] = check_live_deck_click_discipline(pptx_p)

    # Copy unannotated 1x render cleanly
    six_mp4 = proof / "aerocore_s1_6slide_relay_live_ppt.mp4"
    if six_mp4.is_file():
        shutil.copy2(six_mp4, proof / "aerocore_s1_6slide_unannotated_1x.mp4")

    # Side-by-side 1x & 0.5x Baseline (beats 12->17) vs Candidate 6-slide RELAY
    base_mp4 = review_root / "baseline" / "aerocore_s1_live_ppt.mp4"
    if (not skip_video_compare and pts_reports.get("baseline_20_live", {}).get("covers_last_transition")
            and pts_reports.get("candidate_6slide_live", {}).get("covers_last_transition")):
        base_12_17 = [w for w in pts_reports["baseline_20_live"]["transitions"] if w["from_slide"] in (12, 16)]
        b_start = max(0.0, base_12_17[0]["start_pts_sec"] - pts_reports["candidate_6slide_live"]["transitions"][0]["start_pts_sec"]) if base_12_17 else 18.0
        b_end = (base_12_17[-1]["end_pts_sec"] + 1.5) if len(base_12_17) >= 2 else 36.0
        _build_side_by_side_comparison(
            base_mp4,
            six_mp4,
            proof / "compare_baseline_vs_candidate_12_17_1x.mp4",
            proof / "compare_baseline_vs_candidate_12_17_0.5x.mp4",
            left_label="Baseline v3.2.1 (Slides 12->17)",
            right_label="v3.3.0 RELAY (Beats 12->17)",
            left_pts_range=(b_start, b_end),
            right_pts_range=(0.0, 20.0),
        )

    calib = run_8_neg_6_pos_calibration(review_root)

    (reports / "per_transition_pts_report.json").write_text(json.dumps(pts_reports, indent=2, ensure_ascii=False), encoding="utf-8")
    (reports / "editable_media_inventory.json").write_text(json.dumps(inventories, indent=2, ensure_ascii=False), encoding="utf-8")
    (reports / "live_click_discipline.json").write_text(json.dumps(click_discipline, indent=2, ensure_ascii=False), encoding="utf-8")
    (reports / "relay_qa_calibration.json").write_text(json.dumps(calib, indent=2, ensure_ascii=False), encoding="utf-8")
    (reports / "strips_index.json").write_text(json.dumps(strips_index, indent=2, ensure_ascii=False), encoding="utf-8")
    (reports / "mode_and_fallback_log.json").write_text(json.dumps(mode_log, indent=2, ensure_ascii=False), encoding="utf-8")

    summary = {
        "pts_passed": {k: {"passed": v["passed"], "covers_last": v["covers_last_transition"], "windows": v["detected_motion_windows"], "expected": v["expected_transitions"], "black_frames": len(v["black_frames"])} for k, v in pts_reports.items()},
        "click_discipline_passed": {k: v["passed"] for k, v in click_discipline.items()},
        "calibration_neg_all_fail": calib["all_negatives_failed"],
        "calibration_pos_all_pass": calib["all_positives_passed"],
    }
    print(json.dumps(summary, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    import argparse

    ap = argparse.ArgumentParser()
    ap.add_argument("--skip-video-compare", action="store_true")
    args = ap.parse_args()
    main(skip_video_compare=args.skip_video_compare)
