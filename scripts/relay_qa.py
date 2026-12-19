"""RELAY v3.3.0 Motion QA: per-transition PTS analysis, click discipline, metric residue & 8x6 calibration."""
from __future__ import annotations

import zipfile
from collections import deque
from pathlib import Path
from typing import Any

import numpy as np
from PIL import Image
from pptx import Presentation

from .audit_structure import flatten_slide_shapes
from .continuity_engine import is_bridge_slide
from .frame_scan import REVIEW_WIDTH, double_edges, iter_frames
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
    decode_width: int = REVIEW_WIDTH,
) -> dict[str, Any]:
    """Measure every transition window using actual decoded PTS and frame-to-frame MAD, including the final slide."""
    prs = Presentation(str(pptx_path))
    transitions_meta = [inspect_transition(s) for s in prs.slides]
    trace = _MotionTrace()
    for i, pts, rgb in iter_frames(Path(mp4_path), width=decode_width):
        trace.observe(i, pts, rgb)
    windows = trace.windows()
    wanted = {i for a, b in windows for i in (a, (a + b) // 2, b)}
    frames = {i: rgb for i, _, rgb in iter_frames(Path(mp4_path), width=decode_width, wanted=wanted)} if wanted else {}
    return _window_report(pptx_path, mp4_path, transitions_meta, trace, windows, frames)


class _MotionTrace:
    """Collect the same RGB evidence in the standalone and Tier 3 decoders."""

    def __init__(self, measure_windows=True):
        self.measure_windows = measure_windows
        self.pts_list: list[float] = []
        self.mads: list[float] = []
        self.activity: list[float] = []
        self.lumas: list[float] = []
        self.black_frames: list[int] = []
        self.jump_frames: list[int] = []
        # Track a rolling triple for spikes, and downsampled history for slow turns.
        self.older = self.previous = None
        self.recent: deque[tuple[float, np.ndarray]] = deque(maxlen=30)

    def observe(self, i, pts, rgb):
        self.pts_list.append(float(pts))
        current = rgb.astype(np.int16)
        if self.previous is not None:
            diff = np.abs(current - self.previous)
            mad = float(diff.mean())
            self.mads.append(mad)
        if not self.measure_windows:
            self.previous = current
            return
        mean_lu = float(rgb.mean())
        self.lumas.append(mean_lu)
        if mean_lu < 4.0 and np.percentile(rgb, 99.0) < 18.0:
            self.black_frames.append(i)
        if self.previous is not None:
            # A small, slowly turning object can be invisible in a slide-wide
            # average. Pool local evidence without changing cut/jump thresholds.
            th, tw = diff.shape[0] // 3, diff.shape[1] // 3
            score = mad
            if th and tw and 0.10 <= mad <= 0.45:
                tiles = diff[:th * 3, :tw * 3].reshape(3, th, 3, tw, 3)
                score = max(mad, float(tiles.mean(axis=(1, 3, 4)).max()) / 3)
            # Low-contrast camera turns can accumulate substantial movement
            # over 100 ms even when no individual frame is conspicuous.
            while self.recent and pts - self.recent[0][0] > 0.11:
                self.recent.popleft()
            if self.recent and pts - self.recent[0][0] >= 0.075 and 0.12 <= mad <= 0.45:
                sustained = float(np.abs(current[::2, ::2] - self.recent[0][1]).mean())
                score = max(score, sustained / 1.6)
            self.activity.append(score)
            if self.older is not None and min(self.mads[-2:]) >= 8.0:
                if np.abs(current - self.older).mean() < 0.3 * min(self.mads[-2:]):
                    self.jump_frames.append(i - 1)
        self.recent.append((pts, current[::2, ::2].copy()))
        self.older, self.previous = self.previous, current

    def timing_summary(self):
        frames = len(self.pts_list)
        last = self.pts_list[-1] if frames else 0.0
        return {
            "source": "measured_video_frames",
            "total_frames": frames,
            "duration_sec": round(last, 3),
            "approx_fps": round(frames / max(.01, last), 2) if last > 0 else None,
            "active_motion_frames": sum(mad > 1.2 for mad in self.mads),
        }

    def windows(self):
        activity, pts_list, mads = self.activity, self.pts_list, self.mads
        # Group short decelerations inside the same gesture by elapsed time.
        raw_islands: list[tuple[int, int]] = []
        for start, stop in _motion_islands(activity, merge_gap=0):
            if raw_islands and pts_list[start] - pts_list[raw_islands[-1][1]] <= 0.32:
                raw_islands[-1] = (raw_islands[-1][0], stop)
            else:
                raw_islands.append((start, stop))
        islands: list[tuple[int, int]] = []
        for a, b in raw_islands:
            seg = mads[a:b]
            active_cnt = sum(1 for v in activity[a:b] if v > 0.45)
            peak = max(seg) if seg else 0.0
            if active_cnt >= 3 or peak >= 8.0:
                islands.append((a, min(len(pts_list) - 1, b)))
        return islands


def _window_report(pptx_path, mp4_path, transitions_meta, trace, islands, frames):
    expected_count = max(0, len(transitions_meta) - 1)
    pts_list, mads, lumas = trace.pts_list, trace.mads, trace.lumas
    activity, black_frames, jump_frames = trace.activity, trace.black_frames, trace.jump_frames
    aligned = len(islands) == expected_count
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
            active_f = sum(1 for v in activity[f0:f1] if v > 0.45)
            f_mid = (f0 + f1) // 2
            de_mid = round(double_edges(frames[f0], frames[f_mid], frames[f1]), 4) if f1 > f0 + 2 else 0.0
            post_pop = round(mads[f1], 3) if f1 < len(mads) else 0.0
            min_luma = round(min(lumas[f0 : f1 + 1]), 2)
            dominant = active_f <= 3 or peak_mad > 0.65 * sum(seg_mads)
            hard_cut = bool(dominant and peak_mad >= 8.0 and tr.cut_intent != "static")
            single_frame_jump = any(f0 < i < f1 for i in jump_frames)
            window_reports.append(
                {
                    "from_slide": idx + 1,
                    "to_slide": idx + 2,
                    "status": "measured" if aligned else "unverified_window_assignment",
                    "declared_kind": tr.kind,
                    "declared_duration_ms": tr.duration_ms,
                    "start_frame": f0,
                    "end_frame": f1,
                    "start_pts_sec": round(pts0, 3),
                    "end_pts_sec": round(pts1, 3),
                    "measured_duration_ms": dur_ms,
                    "active_motion_frames": active_f,
                    "peak_mad": peak_mad,
                    "peak_frame": f0 + int(np.argmax(seg_mads)) + 1,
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

    if not all(np.isfinite(pts_list)) or any(b <= a for a, b in zip(pts_list, pts_list[1:])):
        unverified.append("invalid_presentation_timestamps")
    hard_cuts = [w["to_slide"] for w in window_reports if w.get("hard_cut_suspect")]
    jumps = [w["to_slide"] for w in window_reports if w.get("single_frame_jump")]
    return {
        "pptx": str(Path(pptx_path).resolve()),
        "mp4": str(Path(mp4_path).resolve()),
        "total_frames": len(pts_list),
        "total_duration_sec": round(pts_list[-1] - pts_list[0], 3) if len(pts_list) >= 2 else 0.0,
        "expected_transitions": expected_count,
        "detected_motion_windows": len(islands),
        "covers_last_transition": last_cov,
        "black_frames": black_frames,
        "hard_cut_targets": hard_cuts,
        "single_frame_jumps": jumps,
        "jump_frame_indices": jump_frames,
        "unverified_checks": unverified,
        "passed": bool(not unverified and not black_frames and not hard_cuts and not jump_frames),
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
    disabled_click: list[int] = []
    videos: list[int] = []
    extra_clicks: list[int] = []
    unplanned_cuts: list[int] = []

    for idx, slide in enumerate(prs.slides, 1):
        if is_bridge_slide(slide) is not None:
            bridges.append(idx)
        tr = inspect_transition(slide)
        if tr.adv_tm_ms is not None:
            timers.append(idx)
        if tr.adv_click is False:
            disabled_click.append(idx)
        if slide_has_video(slide):
            videos.append(idx)
        if idx > 1 and not tr.has_visual_effect and tr.cut_intent != "static":
            unplanned_cuts.append(idx)
        timing = slide._element.find(f"{{{P_NS}}}timing")
        if timing is not None:
            clicks = [c for c in timing.iter(f"{{{P_NS}}}cTn") if c.get("nodeType") == "clickEffect"]
            if clicks:
                extra_clicks.append(idx)

    passed = not (bridges or timers or disabled_click or videos or extra_clicks or unplanned_cuts)
    return {
        "pptx": str(Path(pptx_path).resolve()),
        "slide_count": len(prs.slides),
        "bridge_slides": bridges,
        "timed_auto_advance_slides": timers,
        "disabled_advance_slides": disabled_click,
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
