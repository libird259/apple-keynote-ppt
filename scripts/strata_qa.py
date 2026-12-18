"""STRATA KINETIC Motion QA: 10-check spatial transition auditor (crossfade, ghosting, perspective, registration)."""
from __future__ import annotations

from pathlib import Path
from typing import Any

import numpy as np
from PIL import Image

from .frame_scan import double_edges, iter_frames


def _estimate_bg_color(frame: np.ndarray) -> np.ndarray:
    a = frame.astype(np.float32)
    h, w = a.shape[:2]
    b = max(4, min(h, w) // 36)
    corners = np.concatenate(
        [
            a[:b, :b].reshape(-1, 3),
            a[:b, -b:].reshape(-1, 3),
            a[-b:, :b].reshape(-1, 3),
            a[-b:, -b:].reshape(-1, 3),
        ],
        axis=0,
    )
    return np.median(corners, axis=0)


def _foreground_mask(frame: np.ndarray, bg_ref: np.ndarray | None = None, thresh: float = 20.0) -> np.ndarray:
    if bg_ref is not None and bg_ref.shape == frame.shape:
        diff = np.max(np.abs(frame.astype(np.float32) - bg_ref.astype(np.float32)), axis=2)
    else:
        bg = _estimate_bg_color(frame)
        diff = np.max(np.abs(frame.astype(np.float32) - bg[None, None, :]), axis=2)
    return diff > thresh


def _fg_bbox(mask: np.ndarray) -> tuple[int, int, int, int] | None:
    ys, xs = np.nonzero(mask)
    if xs.size < 64:
        return None
    return int(xs.min()), int(ys.min()), int(xs.max()) + 1, int(ys.max()) + 1


def _perspective_metrics(mask: np.ndarray) -> dict[str, float | None]:
    bbox = _fg_bbox(mask)
    if bbox is None:
        return {"left_h": None, "right_h": None, "ratio_lr": None, "asym": None, "width": 0.0}
    x0, _, x1, _ = bbox
    w = max(1, x1 - x0)
    lb = mask[:, x0 + int(w * 0.04) : max(x0 + int(w * 0.04) + 1, x0 + int(w * 0.14))]
    rb = mask[:, min(x1 - 1, x1 - int(w * 0.14)) : max(min(x1 - 1, x1 - int(w * 0.14)) + 1, x1 - int(w * 0.04))]
    ly = np.nonzero(lb)[0]
    ry = np.nonzero(rb)[0]
    if ly.size < 6 or ry.size < 6:
        return {"left_h": None, "right_h": None, "ratio_lr": None, "asym": None, "width": float(w)}
    lh = float(ly.max() - ly.min() + 1)
    rh = float(ry.max() - ry.min() + 1)
    return {
        "left_h": round(lh, 2),
        "right_h": round(rh, 2),
        "ratio_lr": round(lh / max(1.0, rh), 4),
        "asym": round(max(lh, rh) / max(1.0, min(lh, rh)), 4),
        "width": float(w),
    }


def _edge_map(rgb: np.ndarray) -> np.ndarray:
    g = rgb.astype(np.float32).mean(axis=2)
    gx = np.abs(np.diff(g, axis=1, append=g[:, -1:]))
    gy = np.abs(np.diff(g, axis=0, append=g[-1:, :]))
    return np.maximum(gx, gy)


def _edge_energy(rgb: np.ndarray) -> float:
    e = _edge_map(rgb)
    return float(e.mean())


def _resize_crop(frame: np.ndarray, bbox: tuple[int, int, int, int], size_wh: tuple[int, int]) -> np.ndarray:
    x0, y0, x1, y1 = bbox
    crop = Image.fromarray(frame[y0:y1, x0:x1], mode="RGB")
    return np.asarray(crop.resize(size_wh, Image.Resampling.BILINEAR), dtype=np.float32)


def _registered_ghost_metrics(
    f0: np.ndarray,
    f50: np.ndarray,
    f100: np.ndarray,
    bg_ref: np.ndarray | None = None,
) -> dict[str, float]:
    """Compare f50 foreground against bbox-registered f0/f100 superposition to catch moving crossfades."""
    b0 = _fg_bbox(_foreground_mask(f0, bg_ref))
    b50 = _fg_bbox(_foreground_mask(f50, bg_ref))
    b100 = _fg_bbox(_foreground_mask(f100, bg_ref))
    if not b0 or not b50 or not b100 or b50[2] - b50[0] < 8 or b50[3] - b50[1] < 8:
        return {"reg_double_edges": 0.0, "reg_mix_ratio": 1.0, "reg_endpoint_diff": 0.0, "mid_sharpness_ratio": 1.0}

    w50 = max(8, b50[2] - b50[0])
    h50 = max(8, b50[3] - b50[1])
    c0 = _resize_crop(f0, b0, (w50, h50))
    c50 = f50[b50[1] : b50[3], b50[0] : b50[2]].astype(np.float32)
    c100 = _resize_crop(f100, b100, (w50, h50))

    # Registered double-edge retention inside the moving foreground box
    reg_de = double_edges(c0.astype(np.uint8), c50.astype(np.uint8), c100.astype(np.uint8))

    # Best linear superposition err vs single-endpoint err
    best_mix_err = float("inf")
    for alpha in (0.35, 0.45, 0.50, 0.55, 0.65):
        mix = alpha * c0 + (1.0 - alpha) * c100
        err = float(np.mean(np.abs(c50 - mix)))
        if err < best_mix_err:
            best_mix_err = err
    single_err = min(float(np.mean(np.abs(c50 - c0))), float(np.mean(np.abs(c50 - c100))))
    end_diff = float(np.mean(np.abs(c0 - c100)))
    # Advantage is high when endpoints differ substantially yet a 50/50 blend matches f50 tightly
    mix_vs_endpoint_ratio = best_mix_err / max(1.0, end_diff)

    sh0 = _edge_energy(c0)
    sh50 = _edge_energy(c50)
    sh100 = _edge_energy(c100)
    mid_sharp_ratio = sh50 / max(1e-4, min(sh0, sh100))

    return {
        "reg_double_edges": round(float(reg_de), 4),
        "reg_mix_err": round(best_mix_err, 3),
        "reg_single_err": round(single_err, 3),
        "reg_endpoint_diff": round(end_diff, 3),
        "reg_mix_ratio": round(mix_vs_endpoint_ratio, 4),
        "mid_sharpness_ratio": round(float(mid_sharp_ratio), 4),
    }


def _find_windows(frames: list[np.ndarray], thresh: float = 0.22) -> tuple[list[tuple[int, int, int]], np.ndarray]:
    lumas = [f.astype(np.float32).mean(axis=2) for f in frames]
    mads = np.zeros(len(frames), dtype=np.float32)
    for i in range(1, len(frames)):
        mads[i] = float(np.mean(np.abs(lumas[i] - lumas[i - 1])))
    active = mads > thresh
    bridged = active.copy()
    for i in range(1, len(bridged) - 2):
        if bridged[i - 1] and (bridged[i + 1] or bridged[i + 2]):
            bridged[i] = True
    windows: list[tuple[int, int, int]] = []
    i = 0
    n = len(frames)
    while i < n:
        if not bridged[i]:
            i += 1
            continue
        j = i
        while j < n and bridged[j]:
            j += 1
        if j - i >= 2:
            t0 = max(0, i - 1)
            t1 = min(n - 1, j)
            windows.append((t0, t1, int(active[i:j].sum())))
        i = j
    return windows, mads


def audit_spatial_transition(
    video_or_frames: str | Path | list[np.ndarray],
    *,
    reference_flat: Image.Image | np.ndarray | None = None,
    reference_bg: Image.Image | np.ndarray | None = None,
    start_ref: Image.Image | np.ndarray | None = None,
    end_ref: Image.Image | np.ndarray | None = None,
    expected_3d: bool = True,
    window: tuple[int, int] | None = None,
    decode_width: int = 640,
) -> dict[str, Any]:
    """Run all 10 STRATA KINETIC motion checks across 0/10/25/50/75/90/100% progress."""
    offset = 0
    if window is not None:
        offset, last = window
        if offset < 0 or last <= offset:
            raise ValueError("Expected an inclusive frame range with 0 <= start < end")
    if isinstance(video_or_frames, (str, Path)):
        frames = [rgb for _, _, rgb in iter_frames(Path(video_or_frames), width=decode_width, wanted=range(offset, last + 1) if window else None)]
    else:
        frames = [np.asarray(f, dtype=np.uint8) for f in (video_or_frames[offset:last + 1] if window else video_or_frames)]

    if len(frames) < 2 or (window and len(frames) != last - offset + 1):
        return {
            "passed": False,
            "failed_checks": ["hard_cut_detection"],
            "checks": {"hard_cut_detection": False}, "metrics": {},
            "reason": "Too few frames to evaluate transition",
            "manual_review": ["Verify playback length and timing."],
        }

    h, w = frames[0].shape[:2]

    def _fit_ref(ref_obj):
        if ref_obj is None:
            return None
        im = ref_obj if isinstance(ref_obj, Image.Image) else Image.fromarray(np.asarray(ref_obj, dtype=np.uint8))
        return np.asarray(im.convert("RGB").resize((w, h), Image.Resampling.LANCZOS), dtype=np.uint8)

    ref_flat_arr = _fit_ref(reference_flat)
    ref_bg_arr = _fit_ref(reference_bg)
    start_arr = _fit_ref(start_ref)
    end_arr = _fit_ref(end_ref)

    windows, mads = _find_windows(frames)
    if window is not None:
        t0, t1 = 0, len(frames) - 1
        act_cnt = int((mads[t0 + 1 : t1 + 1] > 0.22).sum())
    elif windows:
        t0, t1, act_cnt = windows[0]
    else:
        t0, t1 = 0, len(frames) - 1
        act_cnt = int((mads > 0.22).sum())

    pcts = [0.00, 0.10, 0.25, 0.50, 0.75, 0.90, 1.00]
    sample_idx = [max(t0, min(t1, int(round(t0 + p * (t1 - t0))))) for p in pcts]
    s_frames = [frames[idx] for idx in sample_idx]
    f0, f10, f25, f50, f75, f90, f100 = s_frames

    # 1. Black-frame detection across all frames
    lumas = np.array([f.mean() for f in frames], dtype=np.float32)
    stds = np.array([f.std() for f in frames], dtype=np.float32)
    black_frames = [offset + int(i) for i in np.flatnonzero((lumas < 8.0) & (stds < 8.0))]

    # 2. Hard-cut detection
    win_mads = mads[t0 + 1 : t1 + 1] if t1 > t0 else np.array([0.0], dtype=np.float32)
    total_mad_sum = float(win_mads.sum())
    max_step_mad = float(win_mads.max()) if win_mads.size else 0.0
    total_change = float(np.mean(np.abs(f100.astype(np.float32) - f0.astype(np.float32))))
    hard_cut_ratio = max_step_mad / max(1e-4, total_mad_sum)
    hard_cut = bool((expected_3d and act_cnt == 0) or (total_change > 2.5 and (act_cnt < 4 or hard_cut_ratio > 0.65)))

    # 3. Duplicate edge detection (static + registered + edge-splitting ghost metric)
    dc_25 = double_edges(f0, f25, f100)
    dc_50 = double_edges(f0, f50, f100)
    dc_75 = double_edges(f0, f75, f100)
    dc_max = max(dc_25, dc_50, dc_75)
    reg_25 = _registered_ghost_metrics(f0, f25, f100, ref_bg_arr)
    reg_50 = _registered_ghost_metrics(f0, f50, f100, ref_bg_arr)
    reg_75 = _registered_ghost_metrics(f0, f75, f100, ref_bg_arr)
    reg_de_max = max(reg_25["reg_double_edges"], reg_50["reg_double_edges"], reg_75["reg_double_edges"])

    # Edge-splitting detection: crossfade splits sharp edges into two weaker ghost edges
    e0, e50, e100 = _edge_map(f0), _edge_map(f50), _edge_map(f100)
    p99_0 = float(np.percentile(e0, 99))
    p99_50 = float(np.percentile(e50, 99))
    p99_100 = float(np.percentile(e100, 99))
    p99_ratio = p99_50 / max(1.0, min(p99_0, p99_100))
    strong_thresh = max(25.0, 0.45 * p99_0)
    strong_0 = float((e0 > strong_thresh).mean())
    strong_50 = float((e50 > strong_thresh).mean())
    strong_100 = float((e100 > strong_thresh).mean())
    strong_ratio = strong_50 / max(1e-5, min(strong_0, strong_100))
    mid_0 = float(((e0 > 12.0) & (e0 <= strong_thresh)).mean())
    mid_50 = float(((e50 > 12.0) & (e50 <= strong_thresh)).mean())
    mid_100 = float(((e100 > 12.0) & (e100 <= strong_thresh)).mean())
    mid_edge_inflation = mid_50 / max(1e-5, max(mid_0, mid_100))
    edge_split_ghost = bool(
        p99_ratio < 0.90
        and mid_edge_inflation > 1.18
        and (strong_ratio < 0.85 or reg_50["reg_mix_ratio"] < 0.48)
    )

    # 4. Crossfade detection (static linear blend OR moving-box bitmap-swap crossfade)
    static_blend_err = float(np.mean(np.abs(f50.astype(np.float32) - 0.5 * (f0.astype(np.float32) + f100.astype(np.float32)))))
    static_crossfade = bool(total_change > 6.0 and static_blend_err < 2.2)
    moving_crossfade = bool(
        edge_split_ghost
        or (
            reg_50["reg_endpoint_diff"] > 8.0
            and (
                # A low residual alone can also mean an eased turn near its
                # endpoint. Require mixing to improve the single-pose fit.
                (reg_50["reg_mix_ratio"] < 0.45 and reg_50["reg_mix_err"] < reg_50["reg_single_err"])
                or reg_50["reg_double_edges"] >= 0.28
            )
        )
    )
    crossfade_detected = static_crossfade or moving_crossfade

    # 5. Ghosting detection (bimodal stroke / contour doubling + contrast dip)
    ghosting_detected = bool(
        edge_split_ghost
        or dc_max >= 0.45
        or reg_de_max >= 0.28
        or (reg_50["mid_sharpness_ratio"] < 0.78 and reg_50["reg_endpoint_diff"] > 7.5)
    )

    # 6. Corner trajectory continuity & foreground geometry across 0..100%
    masks = [_foreground_mask(f, ref_bg_arr) for f in s_frames]
    bboxes = [_fg_bbox(m) for m in masks]
    persps = [_perspective_metrics(m) for m in masks]
    areas = [int(m.sum()) for m in masks]
    min_end_area = max(1, min(areas[0], areas[-1]))
    mid_collapse = min(areas[1:-1]) < 0.25 * min_end_area

    corner_jump = False
    if all(b is not None for b in bboxes):
        centers = np.array([[(b[0] + b[2]) * 0.5, (b[1] + b[3]) * 0.5] for b in bboxes], dtype=np.float32)
        steps = np.linalg.norm(np.diff(centers, axis=0), axis=1)
        total_path = float(steps.sum())
        if total_path > 12.0 and float(steps.max()) / total_path > 0.72:
            corner_jump = True
    trajectory_ok = (not hard_cut) and (not mid_collapse) and (not corner_jump)

    # 7. Perspective consistency (relative keystone ratio change vs f0 catches 2D squash)
    r0 = persps[0]["ratio_lr"]
    rel_keystones = [abs(p["ratio_lr"] / r0 - 1.0) for p in persps[1:] if p["ratio_lr"] is not None and r0]
    max_rel_keystone = max(rel_keystones) if rel_keystones else 0.0
    asyms = [p["asym"] for p in persps if p["asym"] is not None]
    max_asym = max(asyms) if asyms else 1.0
    widths = [p["width"] for p in persps]
    width_span_change = (max(widths) - min(widths)) / max(1.0, max(widths))
    perspective_ok = True
    if expected_3d and (width_span_change >= 0.035 or total_change >= 3.0):
        # True 3D rotation induces a measurable near/far edge ratio shift relative to f0
        perspective_ok = max_rel_keystone >= 0.04

    # 8. Layer registration (check flat reference alignment & interior seam cracks)
    registration_ok = True
    reg_details: dict[str, Any] = {}
    if ref_flat_arr is not None:
        mae_start = float(np.mean(np.abs(f0.astype(np.float32) - ref_flat_arr.astype(np.float32))))
        reg_details["flat_start_mae"] = round(mae_start, 3)
        if mae_start > 6.5:
            registration_ok = False
        # Detect exposed dark gaps inside the UI bounding box on f0 / f100 if flat
        fb0 = _fg_bbox(_foreground_mask(ref_flat_arr, ref_bg_arr))
        if fb0 is not None:
            x0, y0, x1, y1 = fb0
            pad_x, pad_y = max(2, (x1 - x0) // 25), max(2, (y1 - y0) // 25)
            ix0, iy0, ix1, iy1 = x0 + pad_x, y0 + pad_y, x1 - pad_x, y1 - pad_y
            interior_diff = np.abs(f0[iy0:iy1, ix0:ix1].astype(np.float32) - ref_flat_arr[iy0:iy1, ix0:ix1].astype(np.float32))
            if float((interior_diff.mean(axis=2) > 28).mean()) > 0.035:
                registration_ok = False
                reg_details["interior_seam_mismatch"] = True

    # 9. Unexpected opacity change (95th-percentile of foreground-masked pixels ignores shadows & bg triangles)
    fg_p95 = [float(np.percentile(f[m].mean(axis=1), 95)) if m.sum() > 50 else 0.0 for f, m in zip(s_frames, masks)]
    end_fg_luma = max(1.0, min(fg_p95[0], fg_p95[-1]))
    mid_luma_ratio = min(fg_p95[1:-1]) / end_fg_luma
    opacity_ok = mid_luma_ratio >= 0.72

    # 10. Start/end frame matching
    start_end_ok = True
    if start_arr is not None:
        s_err = float(np.mean(np.abs(f0.astype(np.float32) - start_arr.astype(np.float32))))
        reg_details["start_match_mae"] = round(s_err, 3)
        if s_err > 6.5:
            start_end_ok = False
    if end_arr is not None:
        e_err = float(np.mean(np.abs(f100.astype(np.float32) - end_arr.astype(np.float32))))
        reg_details["end_match_mae"] = round(e_err, 3)
        if e_err > 6.5:
            start_end_ok = False

    checks = {
        "crossfade_detection": not crossfade_detected,
        "ghosting_detection": not ghosting_detected,
        "duplicate_edge_detection": (dc_max < 0.45 and reg_de_max < 0.28),
        "hard_cut_detection": not hard_cut,
        "corner_trajectory_continuity": trajectory_ok,
        "perspective_consistency": perspective_ok,
        "layer_registration": registration_ok,
        "unexpected_opacity_change": opacity_ok,
        "black_frame_detection": len(black_frames) == 0,
        "start_end_frame_matching": start_end_ok,
    }
    skipped = []
    if ref_flat_arr is None:
        skipped.append("layer_registration")
    if start_arr is None or end_arr is None:
        skipped.append("start_end_frame_matching")
    for name in skipped:
        if checks[name]:
            checks[name] = None
    failed = [k for k, ok in checks.items() if ok is False]

    # Zoomed frame-by-frame audit on anomalous intervals
    anomalous_frames: list[dict[str, Any]] = []
    if failed and t1 > t0:
        for fi in range(t0, t1 + 1):
            anomalous_frames.append(
                {
                    "frame": offset + fi,
                    "mad": round(float(mads[fi]), 3),
                    "luma": round(float(lumas[fi]), 2),
                }
            )

    manual_review = [
        "manual review: Inspect micro-typographic readability of Chinese/Latin labels during 25%-75% tilt.",
        "manual review: Verify directional light sheen and shadow softness feel restrained and physical.",
        "manual review: Confirm live click-to-click cadence and return-to-flat settle in desktop PowerPoint SlideShow.",
    ]

    return {
        "passed": len(failed) == 0,
        "failed_checks": failed,
        "checks": checks,
        "unverified_checks": skipped,
        "window": [offset + t0, offset + t1],
        "active_motion_frames": act_cnt,
        "sample_frames": {f"{int(p*100)}%": offset + idx for p, idx in zip(pcts, sample_idx)},
        "metrics": {
            "total_change_mae": round(total_change, 3),
            "static_blend_err_50": round(static_blend_err, 3),
            "double_contour_max": round(dc_max, 4),
            "reg_50": reg_50,
            "reg_de_max": round(reg_de_max, 4),
            "hard_cut_ratio": round(hard_cut_ratio, 4),
            "p99_edge_ratio": round(p99_ratio, 4),
            "strong_edge_ratio": round(strong_ratio, 4),
            "mid_edge_inflation": round(mid_edge_inflation, 4),
            "max_perspective_asym": round(max_asym, 4),
            "max_rel_keystone": round(max_rel_keystone, 4),
            "mid_luma_ratio": round(mid_luma_ratio, 4),
            "black_frames": black_frames,
            **reg_details,
        },
        "anomalous_interval_frames": anomalous_frames[:30],
        "manual_review": manual_review,
    }
