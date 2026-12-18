"""RELAY v3.3.0 Motion QA: per-transition PTS analysis, click discipline, metric residue & 8x6 calibration."""
from __future__ import annotations

import zipfile
from pathlib import Path
from typing import Any

import numpy as np
from PIL import Image
from pptx import Presentation

from .audit_structure import flatten_slide_shapes
from .continuity_engine import is_bridge_slide
from .frame_scan import double_edges, iter_frames
from .morph_engine import P_NS, inspect_transition, slide_has_video


def _motion_islands(mads: list[float], *, mad_thresh: float = 0.45, merge_gap: int = 8) -> list[tuple[int, int]]:
    """Segment decoded MAD curve into contiguous active transition intervals `(t0_frame, t1_frame)`."""
    active_idxs = [i for i, m in enumerate(mads) if m > mad_thresh]
    if not active_idxs:
        return []
    islands: list[tuple[int, int]] = []
    start = active_idxs[0]
    end = active_idxs[0] + 1
    for idx in active_idxs[1:]:
        if idx - end <= merge_gap:
            end = idx + 1
        else:
            islands.append((start, end))
            start = idx
            end = idx + 1
    islands.append((start, end))
    return islands


def measure_all_transitions_pts(
    pptx_path: str | Path,
    mp4_path: str | Path,
    *,
    decode_width: int = 480,
) -> dict[str, Any]:
    """Measure every transition window using actual decoded PTS and frame-to-frame MAD, including the final slide."""
    prs = Presentation(str(pptx_path))
    transitions_meta = [inspect_transition(s) for s in prs.slides]
    expected_count = max(0, len(prs.slides) - 1)

    pts_list: list[float] = []
    frames: list[np.ndarray] = []
    lumas: list[float] = []
    true_black_flags: list[bool] = []
    for _, pts, rgb in iter_frames(Path(mp4_path), width=decode_width):
        pts_list.append(float(pts))
        frames.append(rgb)
        mean_lu = float(rgb.mean())
        p99_lu = float(np.percentile(rgb, 99.0))
        lumas.append(mean_lu)
        true_black_flags.append(bool(mean_lu < 4.0 and p99_lu < 18.0))

    mads: list[float] = []
    for a, b in zip(frames, frames[1:]):
        mads.append(float(np.mean(np.abs(b.astype(np.float32) - a.astype(np.float32)))))

    # Also catch isolated single-frame hard-cut spikes >= 8.0 even if surrounding motion is 0
    raw_islands = _motion_islands(mads, mad_thresh=0.45, merge_gap=8)
    islands: list[tuple[int, int]] = []
    for a, b in raw_islands:
        seg = mads[a:b]
        active_cnt = sum(1 for v in seg if v > 0.45)
        peak = max(seg) if seg else 0.0
        if active_cnt >= 3 or peak >= 8.0:
            islands.append((a, min(len(frames) - 1, b)))

    # If PowerPoint pause frames happen to split or miss none-transitions, report honestly
    window_reports: list[dict[str, Any]] = []
    for idx in range(expected_count):
        tr = transitions_meta[idx + 1]
        if idx < len(islands):
            f0, f1 = islands[idx]
            seg_mads = mads[f0:f1]
            pts0 = pts_list[f0]
            pts1 = pts_list[f1]
            dur_ms = round((pts1 - pts0) * 1000.0, 1)
            peak_mad = round(max(seg_mads) if seg_mads else 0.0, 3)
            mean_mad = round(sum(seg_mads) / max(1, len(seg_mads)), 3)
            active_f = sum(1 for v in seg_mads if v > 0.45)
            f_mid = (f0 + f1) // 2
            de_mid = round(double_edges(frames[f0], frames[f_mid], frames[f1]), 4) if f1 > f0 + 2 else 0.0
            post_pop = round(mads[f1], 3) if f1 < len(mads) else 0.0
            min_luma = round(min(lumas[f0 : f1 + 1]), 2)
            hard_cut = bool(active_f <= 3 and peak_mad >= 8.0 and tr.cut_intent != "static")
            single_frame_jump = bool(post_pop > 18.0 and peak_mad > 18.0 and active_f <= 2)
            window_reports.append(
                {
                    "from_slide": idx + 1,
                    "to_slide": idx + 2,
                    "status": "measured",
                    "declared_kind": tr.kind,
                    "declared_duration_ms": tr.duration_ms,
                    "start_frame": f0,
                    "end_frame": f1,
                    "start_pts_sec": round(pts0, 3),
                    "end_pts_sec": round(pts1, 3),
                    "measured_duration_ms": dur_ms,
                    "active_motion_frames": active_f,
                    "peak_mad": peak_mad,
                    "mean_mad": mean_mad,
                    "double_contour_mid": de_mid,
                    "post_transition_pop_mad": post_pop,
                    "min_luma": min_luma,
                    "hard_cut_suspect": hard_cut,
                    "single_frame_jump": single_frame_jump,
                }
            )
        else:
            window_reports.append(
                {
                    "from_slide": idx + 1,
                    "to_slide": idx + 2,
                    "status": "unverified_window_missing",
                    "declared_kind": tr.kind,
                    "declared_duration_ms": tr.duration_ms,
                }
            )

    last_cov = bool(window_reports and window_reports[-1]["status"] == "measured")
    unverified: list[str] = []
    if len(islands) != expected_count:
        unverified.append(f"motion_window_count_mismatch(found={len(islands)}, expected={expected_count})")
    if not last_cov:
        unverified.append("final_transition_window_unverified")

    black_frames = [i for i, flag in enumerate(true_black_flags) if flag]
    hard_cuts = [w["to_slide"] for w in window_reports if w.get("hard_cut_suspect")]
    jumps = [w["to_slide"] for w in window_reports if w.get("single_frame_jump")]
    return {
        "pptx": str(Path(pptx_path).resolve()),
        "mp4": str(Path(mp4_path).resolve()),
        "total_frames": len(frames),
        "total_duration_sec": round(pts_list[-1] - pts_list[0], 3) if len(pts_list) >= 2 else 0.0,
        "expected_transitions": expected_count,
        "detected_motion_windows": len(islands),
        "covers_last_transition": last_cov,
        "black_frames": black_frames,
        "hard_cut_targets": hard_cuts,
        "single_frame_jumps": jumps,
        "unverified_checks": unverified,
        "passed": bool(last_cov and not black_frames and not hard_cuts and not jumps),
        "transitions": window_reports,
        "manual_review": [
            "manual review: Verify smoothness and zero subtle edge shimmer at 25%/50%/75% keyframe strips.",
            "manual review: Confirm Chinese/English micro-labels remain legible on interactive click pacing.",
        ],
    }


def check_live_deck_click_discipline(pptx_path: str | Path) -> dict[str, Any]:
    """Verify a live deck requires exactly 1 click per logical slide: 0 bridges, 0 timers, 0 video, 0 extra clicks."""
    prs = Presentation(str(pptx_path))
    bridges: list[int] = []
    timers: list[int] = []
    videos: list[int] = []
    extra_clicks: list[int] = []
    unplanned_cuts: list[int] = []

    for idx, slide in enumerate(prs.slides, 1):
        if is_bridge_slide(slide) is not None:
            bridges.append(idx)
        tr = inspect_transition(slide)
        if tr.adv_tm_ms is not None:
            timers.append(idx)
        if slide_has_video(slide):
            videos.append(idx)
        if idx > 1 and not tr.has_visual_effect and tr.cut_intent != "static":
            unplanned_cuts.append(idx)
        timing = slide._element.find(f"{{{P_NS}}}timing")
        if timing is not None:
            clicks = [c for c in timing.iter(f"{{{P_NS}}}cTn") if c.get("nodeType") == "clickEffect"]
            if clicks:
                extra_clicks.append(idx)

    passed = not (bridges or timers or videos or extra_clicks or unplanned_cuts)
    return {
        "pptx": str(Path(pptx_path).resolve()),
        "slide_count": len(prs.slides),
        "bridge_slides": bridges,
        "timed_auto_advance_slides": timers,
        "embedded_video_slides": videos,
        "extra_click_effect_slides": extra_clicks,
        "unplanned_hard_cut_slides": unplanned_cuts,
        "passed": passed,
    }


def check_duplicate_metric_residue(
    chart_image: str | Path | Image.Image,
    tip_roi_norm: tuple[float, float, float, float] = (0.37, 0.72, 0.28, 0.18),
    *,
    ink_threshold: float = 55.0,
    max_ink_ratio: float = 0.025,
) -> dict[str, Any]:
    """Detect whether numeric label ink was accidentally baked into a chart PNG inside `tip_roi_norm`."""
    im = (
        chart_image.convert("RGB")
        if isinstance(chart_image, Image.Image)
        else Image.open(chart_image).convert("RGB")
    )
    arr = np.asarray(im, dtype=np.float32)
    h, w = arr.shape[:2]
    rx, ry, rw, rh = tip_roi_norm
    x0 = max(0, int(rx * w))
    y0 = max(0, int(ry * h))
    x1 = min(w, max(x0 + 4, int((rx + rw) * w)))
    y1 = min(h, max(y0 + 4, int((ry + rh) * h)))
    patch = arr[y0:y1, x0:x1]
    luma = patch.mean(axis=2)
    bg_luma = float(np.median(luma))
    ink_mask = (luma - bg_luma) > ink_threshold
    ink_ratio = float(np.mean(ink_mask))
    return {
        "roi_px": (x0, y0, x1, y1),
        "bg_luma": round(bg_luma, 2),
        "ink_ratio": round(ink_ratio, 4),
        "max_ink_ratio": max_ink_ratio,
        "duplicate_residue_detected": ink_ratio > max_ink_ratio,
        "passed": ink_ratio <= max_ink_ratio,
    }


def build_editable_media_inventory(pptx_path: str | Path) -> dict[str, Any]:
    """Inventory editable text shapes, shapes count, unique media sha1s, ZIP media size & videos."""
    p = Path(pptx_path).resolve()
    prs = Presentation(str(p))
    editable_texts: list[dict[str, Any]] = []
    picture_sha1s: set[str] = set()
    total_shapes = 0
    total_pics = 0
    video_slides: list[int] = []

    for idx, slide in enumerate(prs.slides, 1):
        flat = flatten_slide_shapes(slide)
        total_shapes += len(flat)
        if slide_has_video(slide):
            video_slides.append(idx)
        for f in flat:
            if f.is_text:
                editable_texts.append({"slide": idx, "name": f.name, "text": f.shape.text_frame.text.strip()})
            if f.is_picture:
                total_pics += 1
                try:
                    picture_sha1s.add(str(f.shape.image.sha1))
                except Exception:
                    pass

    media_files: list[dict[str, Any]] = []
    with zipfile.ZipFile(p) as zf:
        for info in zf.infolist():
            if info.filename.startswith("ppt/media/"):
                media_files.append({"name": info.filename, "bytes": info.file_size})

    return {
        "pptx": str(p),
        "slide_count": len(prs.slides),
        "total_shapes": total_shapes,
        "editable_text_count": len(editable_texts),
        "picture_shape_count": total_pics,
        "unique_picture_sha1_count": len(picture_sha1s),
        "zip_media_count": len(media_files),
        "zip_media_bytes": sum(m["bytes"] for m in media_files),
        "video_slides": video_slides,
        "media_files": media_files,
        "editable_texts": editable_texts,
    }
