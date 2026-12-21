"""Tier 3 Dynamic Video Motion Auditor (PyAV / FFmpeg frame extraction & transition analysis)."""
from __future__ import annotations

import json
import math
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

if not __package__:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
    __package__ = "scripts"

import numpy as np
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation

from .audit_structure import AuditFinding, flatten_slide_shapes
from .audit_sweep import _marker_x, bytes_to_rgb
from .audit_sweep import analyze as analyze_sweep
from .continuity_engine import is_bridge_slide
from .crop_motion import matched_crop
from .frame_scan import REVIEW_WIDTH, double_edges, iter_frames, local_double_contour, scan
from .morph_engine import P_NS, inspect_transition, slide_has_video
from .relay_engine import scene3d_rot_delta_deg
from .relay_qa import _MotionTrace, _window_report
from .strata_native import read_strata_meta
from .strata_qa import audit_spatial_transition
from .video_alignment import compare_poses, sample_holds, visible_area


def workspace_loss(first, last, samples):
    """Return the worst loss of normally lit workspace pixels during a handoff."""
    a,b=first.astype(np.int16),last.astype(np.int16)
    # Include regions which change hue but remain illuminated on both sides.
    baseline=np.minimum(a.max(axis=2),b.max(axis=2))
    mask=baseline>78
    if mask.mean()<.025:
        return None
    losses=[float((frame.max(axis=2)[mask]<baseline[mask]*.47).mean()) for frame in samples]
    return round(max(losses),4)


def _screen_roi(left, right, slide_size, frame_shape):
    """Return pixel ROI (x0, y0, x1, y1) for a stationary screen or shared prism strip."""
    tiles = {s.name: s for s in left if s.name.startswith("!!prism_")}
    shared_tile = next((s for s in right if s.name in tiles), None)
    if shared_tile is None:
        return None
    target = None
    screens = [[s for s in page if s.name.endswith("::screen")] for page in (left, right)]
    if all(len(page) == 1 for page in screens):
        a, b = (page[0] for page in screens)
        if (a.x, a.y, a.w, a.h) == (b.x, b.y, b.w, b.h):
            target = a
    elif len(screens[0]) == 0 and len(screens[1]) == 0:
        a, b = tiles[shared_tile.name], shared_tile
        if (a.x, a.y, a.w, a.h) == (b.x, b.y, b.w, b.h) and matched_crop(a, b):
            target = a
    if target is None:
        return None
    h, w = frame_shape[:2]
    sx, sy = w / slide_size[0], h / slide_size[1]
    x0, y0 = max(0, round(target.x * sx)), max(0, round(target.y * sy))
    x1, y1 = min(w, round((target.x + target.w) * sx)), min(h, round((target.y + target.h) * sy))
    if min(x1 - x0, y1 - y0) < 12:
        return None
    return (x0, y0, x1, y1)


def _screen_loss(left, right, slide_size, first, last, samples):
    """Measure only a stationary screen. Page text can mask a phone going black."""
    bounds = _screen_roi(left, right, slide_size, first.shape)
    if bounds is None:
        return None
    x0, y0, x1, y1 = bounds
    roi = np.s_[y0:y1, x0:x1]
    return workspace_loss(first[roi], last[roi], [frame[roi] for frame in samples])


def slider_progress(frames, indices, left, right, slide_size):
    """Check a moving fill boundary, not just a change in brightness or a crossfade."""
    old = {s.name:s for s in left if s.name.startswith("!!level_slider_")}
    dst = next((s for s in right if s.name in old),None)
    if dst is None:
        return None
    src = old[dst.name]
    if abs(src.x-dst.x)>.02 or abs(src.y-dst.y)>.02:
        return None
    h,w = frames[indices[0]].shape[:2]
    sw,sh = slide_size
    x0,x1 = sorted(round((s.x+s.w)*w/sw) for s in (src,dst))
    y = round((src.y+src.h*.5)*h/sh)
    if x1-x0<14 or x0<0 or x1>w or not 1<=y<h-1:
        return None

    def strip(i):
        region=frames[i][y-1:y+2,x0+2:x1-2].astype(np.float32).mean(axis=0)
        return region if dst.w>src.w else region[::-1]

    a,b=strip(indices[0]),strip(indices[-1])
    delta=b-a
    energy=(delta*delta).sum(axis=1)
    if np.median(energy)<900:
        return None
    points=[]
    for i in indices[1:-1]:
        ratios=np.clip(((strip(i)-a)*delta).sum(axis=1)/np.maximum(1,energy),0,1)
        # Compare each position to a traveling step. A uniform dissolve cannot fit.
        fit=np.r_[0,np.cumsum(1-ratios)]+np.r_[np.cumsum(ratios[::-1])[::-1],0]
        fraction=float(fit.argmin()/len(ratios))
        if .09<fraction<.91 and fit.min()/len(ratios)<.17:
            points.append([int(i),round(fraction,3)])
    values=[p[1] for p in points]
    moving=(len(values)>=3 and values[-1]-values[0]>.24
            and all(q>=p-.09 for p,q in zip(values,values[1:])))
    return dict(actor=dst.name, moving=moving, samples=points)


def track_prism(frames, indices, left, right, slide_size):
    """Search the saved path at arbitrary easing. Measure the subject itself, ignoring surrounding UI."""
    prior = {s.name: s for s in left if s.is_picture and s.name.startswith("!!prism_")}
    target = next((s for s in right if s.is_picture and s.name in prior), None)
    if target is None:
        return None
    height, width = frames[indices[0]].shape[:2]
    sw, sh = slide_size
    scale = np.array([width / sw, height / sh] * 2)
    def box(s):
        return np.array([s.x, s.y, s.w, s.h]) * scale

    a, b = box(prior[target.name]), box(target)
    if min(*a[2:], *b[2:]) < 12:
        return None
    path = np.linspace(a, b, 81)
    offsets = np.linspace(.12, .88, 21)
    def sample(frame, boxes):
        x, y, w, h = boxes.T[:, :, None]
        xs = np.clip((x + w * offsets).astype(int), 0, width-1)
        ys = np.clip((y + h * offsets).astype(int), 0, height-1)
        return frame[ys[:, :, None], xs[:, None, :]].astype(np.float32)

    first = sample(frames[indices[0]], path[:1])
    last = sample(frames[indices[-1]], path[-1:])
    if np.abs(first-last).mean() > 18:
        return dict(actor=target.name, review=True, reason="endpoint_mismatch")
    results = []
    for idx in indices[1:-1]:
        errors = np.abs(sample(frames[idx], path) - (first+last)*.5).mean(axis=(1,2,3))
        results.append(dict(frame=int(idx), position=int(errors.argmin())/80, rgb_mae=round(float(errors.min()),2)))
    peak = max(r["rgb_mae"] for r in results)
    return dict(actor=target.name, samples=results, peak_rgb_mae=peak, review=peak>20)


def _load_font(size: int = 14):
    for fp in (
        "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/segoeui.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ):
        if Path(fp).is_file():
            try:
                return ImageFont.truetype(fp, size)
            except Exception:
                pass
    return ImageFont.load_default()


def decode_video_frames(mp4_path: Path, target_width: int = 640) -> tuple[list[np.ndarray], float]:
    """Compatibility API for callers requesting the complete video."""
    frames, times = [], []
    for _, t, image in iter_frames(mp4_path, target_width):
        times.append(t)
        frames.append(image)
    return frames, (len(times)-1)/times[-1] if times and times[-1]>0 else 30.


def _save_transition_strip(
    frames: dict[int, np.ndarray],
    indices: list[tuple[str, int]],
    out_path: Path,
    title_text: str,
) -> str:
    """Save a 1-row or 2x5 contact sheet of transition keyframes (supports 10-frame inspection)."""
    tw, th = 260, 146
    pad_top, pad_bot = 30, 22
    cols = 5 if len(indices) > 6 else max(1, len(indices))
    rows = (len(indices) + cols - 1) // cols
    canvas = Image.new("RGB", (tw * cols, pad_top + rows * (th + pad_bot)), (14, 15, 19))
    draw = ImageDraw.Draw(canvas)
    font = _load_font(12)
    draw.text((8, 6), title_text, fill=(235, 238, 245), font=font)
    for i, (label, idx) in enumerate(indices):
        r, c = divmod(i, cols)
        x0 = c * tw
        y0 = pad_top + r * (th + pad_bot)
        clamped = idx
        tile = Image.fromarray(frames[clamped], mode="RGB").resize((tw, th), Image.Resampling.LANCZOS)
        canvas.paste(tile, (x0, y0))
        draw.text((x0 + 8, y0 + th + 3), f"{label} (f{clamped})", fill=(185, 195, 210), font=font)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(out_path)
    return str(out_path)


def _export_clip_ffmpeg(mp4_path: Path, start_sec: float, end_sec: float, out_clip: Path) -> str | None:
    ff = shutil.which("ffmpeg")
    if not ff:
        return None
    dur = max(0.35, end_sec - start_sec)
    out_clip.parent.mkdir(parents=True, exist_ok=True)
    proc = subprocess.run(
        [
            ff,
            "-y",
            "-v",
            "error",
            "-ss",
            f"{max(0.0, start_sec):.3f}",
            "-i",
            str(mp4_path),
            "-t",
            f"{dur:.3f}",
            "-c:v",
            "libx264",
            "-pix_fmt",
            "yuv420p",
            "-movflags",
            "+faststart",
            str(out_clip),
        ],
        capture_output=True,
        check=False,
    )
    return str(out_clip) if proc.returncode == 0 and out_clip.is_file() else None


def _estimate_slide_durations_sec(prs: Presentation, total_sec: float, default_dwell: float = 2.4) -> list[float]:
    """Estimate actual slide playback durations using PPTX advTm & transition durations normalized to total_sec."""
    raw: list[float] = []
    unknown = []
    for idx, sl in enumerate(prs.slides):
        tr = inspect_transition(sl)
        tr_el = sl._element.find(f".//{{{P_NS}}}transition")
        adv_ms: int | None = None
        if tr_el is not None and tr_el.get("advTm") is not None:
            try:
                adv_ms = int(tr_el.get("advTm", "0"))
            except ValueError:
                adv_ms = None
        if adv_ms is not None and adv_ms >= 0:
            dwell = adv_ms / 1000.0
        elif is_bridge_slide(sl):
            dwell = 0.08
        else:
            unknown.append(idx)
            dwell = 0.
        tr_sec = (tr.duration_ms or (900 if idx > 0 and tr.kind not in ("unknown", "none") and tr.present else 0)) / 1000.0
        raw.append(dwell + tr_sec)
    # Preserve declared timings, including autoplay clips and short bridges.
    # Infer only the dwell that PowerPoint supplied at export time.
    if unknown:
        dwell = (total_sec - sum(raw)) / len(unknown)
        if dwell > 0:
            return [d+dwell if i in unknown else d for i, d in enumerate(raw)]
        for i in unknown:
            raw[i] += default_dwell
    raw_sum = sum(raw) or 1.0
    scale = max(0.2, total_sec / raw_sum)
    return [d * scale for d in raw]


def _sustained_frames(mask, minimum):
    """Keep only contiguous runs. Isolated dark frames do not add up to an outage."""
    edges = np.flatnonzero(np.diff(np.r_[False, mask, False]))
    spans = [np.arange(lo, hi) for lo, hi in zip(edges[::2], edges[1::2]) if hi-lo >= minimum]
    return np.concatenate(spans) if spans else np.array([], dtype=int)


def _split_bridge_windows(windows, bridge_flags, tr_infos, fps, mads):
    """Separate adjacent Morph passes at a motion minimum near the bridge hold."""
    for k in range(len(windows) - 1):
        start, end = windows[k]
        following, finish = windows[k + 1]
        if not bridge_flags[k + 1] or following >= end:
            continue
        duration = (tr_infos[k + 1].duration_ms or 380) / 1000
        expected = start + round(duration * fps)
        radius = max(2, round(duration * fps * .3))
        lo = max(following, start + 2, expected - radius)
        hi = min(end, finish - 2, expected + radius)
        if hi < lo:
            continue
        cut = min(range(lo, hi+1), key=lambda i: (mads[i], abs(i-expected)))
        windows[k] = (start, cut)
        windows[k+1] = (cut+1, finish)
    return windows


def audit_motion(
    pptx_path: str | Path,
    mp4_path: str | Path | None = None,
    out_dir: str | Path | None = None,
    export_clips: bool = False,
    png_files: list[str] | None = None,
    *,
    sweep_color: str | None = None,
    sweep_window: tuple[int, int] | None = None,
) -> dict[str, Any]:
    """Run Tier 3 dynamic MP4 video analysis and extract 10-frame transition inspection strips."""
    p = Path(pptx_path).resolve()
    prs = Presentation(str(p))

    if mp4_path is None:
        return {
            "pptx": str(p),
            "tier": 3,
            "verification_level": "unverified",
            "skipped": True,
            "reason": "No rendered MP4 video provided.",
            "errors": 0,
            "warnings": 0,
            "passed": True,
            "transition_strips": [],
            "findings": [],
        }

    mp4 = Path(mp4_path).resolve()
    if not mp4.is_file() or mp4.stat().st_size == 0:
        return {
            "pptx": str(p),
            "tier": 3,
            "verification_level": "unverified",
            "skipped": False,
            "errors": 1,
            "warnings": 0,
            "passed": False,
            "transition_strips": [],
            "findings": [AuditFinding(3, "MP4_MISSING", "error", "deterministic", None, f"MP4 missing or empty: {mp4}").to_dict()],
        }

    tr_infos = [inspect_transition(sl) for sl in prs.slides]
    bridge_flags = [is_bridge_slide(sl) is not None for sl in prs.slides]
    movie_flags = [slide_has_video(sl) for sl in prs.slides]
    # Motion islands are meaningful only when each adjacent pair has a native
    # moving transition. Movies and bridge slides have independent timelines.
    check_relay = (
        len(tr_infos) > 1 and all(t.is_morph for t in tr_infos[1:])
        and not any(bridge_flags) and not any(movie_flags)
    )
    is_mixed_deck = (
        len(tr_infos) > 1
        and any(t.is_morph for t in tr_infos[1:])
        and not all(t.is_morph for t in tr_infos[1:])
        and not any(bridge_flags) and not any(movie_flags)
    )
    trace = _MotionTrace(measure_windows=(check_relay or is_mixed_deck))
    marker = bytes_to_rgb(sweep_color) if sweep_color else None
    positions = []
    width = 0

    def observe(i, ts, rgb):
        nonlocal width
        width = rgb.shape[1]
        trace.observe(i, ts, rgb)
        if marker is not None:
            positions.append(_marker_x(rgb, marker))

    def decode_failure(exc):
        return {
            "pptx": str(p), "tier": 3, "verification_level": "unverified", "skipped": False,
            "errors": 1, "warnings": 0, "passed": False, "transition_strips": [],
            "findings": [AuditFinding(3, "MP4_DECODE_FAILED", "error", "deterministic", None, str(exc)).to_dict()],
        }

    try:
        pts, lumas, stds, mads, dropouts = scan(mp4, width=REVIEW_WIDTH, observe=observe)
        if len(pts) >= 4 and (not np.isfinite(pts).all() or pts[-1] <= 0 or np.any(np.diff(pts) <= 0)):
            raise ValueError("Expected finite video timestamps in display order")
    except (OSError, RuntimeError, ValueError, IndexError, subprocess.SubprocessError) as exc:
        return decode_failure(exc)
    n_frames = len(pts)
    if n_frames < 4:
        return {
            "pptx": str(p),
            "tier": 3,
            "verification_level": "unverified",
            "skipped": False,
            "errors": 1,
            "warnings": 0,
            "passed": False,
            "transition_strips": [],
            "findings": [AuditFinding(3, "MP4_TOO_SHORT", "error", "deterministic", None, f"Video has only {n_frames} frames.").to_dict()],
        }

    fps = (n_frames-1)/pts[-1]
    def at(t):
        return min(n_frames-1, max(0, int(np.searchsorted(pts, t))))
    def stamp(i):
        return round(float(pts[i]), 4)

    findings: list[AuditFinding] = []
    n_slides = len(prs.slides)
    slide_shapes = [flatten_slide_shapes(sl) for sl in prs.slides]
    # Brief-generated native turns may lack deck-wide STRATA metadata.
    # Scope each comparison to the pair so unrelated slides stay out of spatial QA.
    declared_spatial = read_strata_meta(prs)["render_mode"] != "unknown"
    pictures = [{f.name: f.shape for f in shapes if f.is_picture} for shapes in slide_shapes]
    spatial = [
        tr.is_morph and (declared_spatial or any(
            name.startswith("!!strata") or scene3d_rot_delta_deg(a[name], b[name]) >= 1
            for name in a.keys() & b.keys()
        ))
        for a, b, tr in zip(pictures, pictures[1:], tr_infos[1:])
    ]

    # Check transition durations sanity in PPTX
    for idx, tr in enumerate(tr_infos):
        if tr.present and tr.duration_ms is not None:
            if tr.duration_ms < 250 or tr.duration_ms > 2500:
                findings.append(
                    AuditFinding(
                        3,
                        "UNUSUAL_TRANSITION_DURATION",
                        "warning",
                        "deterministic",
                        idx + 1,
                        f"Slide {idx + 1:02d} transition duration {tr.duration_ms} ms is outside recommended [250, 2500] ms.",
                    )
                )

    # Identify active transition windows using real PPTX transition/advTm timeline + local MAD peak
    strips: list[str] = []
    clips: list[str] = []
    timeline_entries: list[dict[str, Any]] = []
    review_timestamps: list[float] = []
    out_path_dir = Path(out_dir).resolve() if out_dir is not None else None
    strips_dir = (out_path_dir / "motion_strips") if out_path_dir is not None else None
    clips_dir = (out_path_dir / "motion_clips") if (out_path_dir is not None and export_clips) else None
    n_transitions = max(0, n_slides - 1)

    timed_audio = [
        info.adv_tm_ms is not None and sl._element.find(f".//{{{P_NS}}}audio") is not None
        for sl, info in zip(prs.slides, tr_infos)
    ]
    total_sec = float(pts[-1] + np.median(np.diff(pts)))
    scheduled = None
    duration_ok = True
    if tr_infos and all(tr.adv_tm_ms is not None for tr in tr_infos):
        scheduled = sum(tr.adv_tm_ms + (tr.duration_ms or 0) for tr in tr_infos) / 1000
        tolerance = max(0.35, scheduled * .035, 2 / fps)
        duration_ok = scheduled <= 0 or abs(scheduled - total_sec) <= tolerance
        if not duration_ok:
            findings.append(AuditFinding(3, "MP4_TIMING_MISMATCH", "warning", "needs_visual_review", None,
                f"Video is {total_sec:.2f}s for a scheduled {scheduled:.2f}s. Check the export and playback settings."))
    slide_durs = _estimate_slide_durations_sec(prs, total_sec)
    cum_ends: list[float] = []
    acc = 0.0
    for d in slide_durs:
        acc += d
        cum_ends.append(acc)

    # Locate real transition windows around predicted slide boundaries using actual durations
    boundary_windows: list[tuple[int, int]] = []
    if n_transitions > 0:
        for k in range(n_transitions):
            tr_next = tr_infos[k + 1]
            tr_sec = (tr_next.duration_ms or 900) / 1000.0
            approx_center_sec = cum_ends[k]
            approx_center = at(approx_center_sec)
            half_search = max(4, int(round(max(tr_sec * 1.4, 0.9) * fps)))
            search_lo = max(1, approx_center - half_search)
            search_hi = min(n_frames - 2, approx_center + half_search)
            # Bound each search by the quiet midpoint between adjacent
            # transitions. Exclude motion inside an automatic movie slide.
            if k > 0 and not bridge_flags[k]:
                prev_end = cum_ends[k-1] + (tr_infos[k].duration_ms or 0)/1000
                search_lo = max(search_lo, at((prev_end + approx_center_sec)/2))
            if k+1 < n_transitions and not bridge_flags[k+1]:
                search_hi = min(search_hi, at((min(approx_center_sec+tr_sec, cum_ends[k+1]) + cum_ends[k+1])/2))
            # Otherwise an earlier playback cursor can dominate a quiet transition.
            if movie_flags[k] or movie_flags[k+1] or timed_audio[k] or timed_audio[k+1]:
                search_lo = max(search_lo, approx_center - round(fps*.15))
                search_hi = min(search_hi, approx_center + round(fps*(.18+(tr_next.duration_ms or 0)/1000)))
            win_mads = mads[search_lo : search_hi + 1]
            if win_mads.size > 0 and float(win_mads.max()) > 0.35:
                active = np.where(win_mads > max(0.25, float(win_mads.max()) * 0.14))[0]
                t_start = max(0, search_lo + int(active[0]) - 1)
                t_end = min(n_frames - 1, max(t_start + 4, search_lo + int(active[-1])))
            else:
                half_def = max(4, int(round(0.45 * fps)))
                t_start = max(0, approx_center - half_def)
                t_end = min(n_frames - 1, approx_center + half_def)
            boundary_windows.append((t_start, t_end))

    _split_bridge_windows(boundary_windows, bridge_flags, tr_infos, fps, mads)

    # Global unexpected black-frame & blank-frame check
    # A normal crossfade does not authorize black frames elsewhere in a video.
    # Exempt only the local through-black window. The temporal window is estimated.
    check = np.ones(n_frames, dtype=bool)
    for tr, (start, end) in zip(tr_infos[1:], boundary_windows):
        if tr.through_black:
            check[start:end+1] = False
    # Preserve bright text or small products on black. Contrast is measured
    # within each frame so a dark theme alone cannot hide a real dropout.
    black_runs = _sustained_frames(check & (lumas < 8.0) & (stds < 8.0), max(2, math.ceil(fps * .15)))
    if black_runs.size:
        findings.append(
            AuditFinding(
                3,
                "UNEXPECTED_BLACK_FRAMES",
                "warning",
                "deterministic",
                None,
                f"Detected {int(black_runs.size)} sustained low-contrast black frames outside a through-black fade.",
                details={"first_frame": int(black_runs[0]), "count": int(black_runs.size)},
            )
        )

    flat_frames = _sustained_frames(check & (stds < 1.5), max(3, math.ceil(fps * .2)))
    if flat_frames.size:
        # Exempt decks whose slides are intentionally blank
        non_empty_slides = sum(1 for fs in slide_shapes if len(fs) > 0)
        if non_empty_slides == n_slides:
            findings.append(
                AuditFinding(
                    3,
                    "UNEXPECTED_BLANK_FRAMES",
                    "warning",
                    "heuristic",
                    None,
                    f"Detected {int(flat_frames.size)} flat/uniform frames (std < 1.5) in non-blank presentation.",
                )
            )

    # Analyze each transition window with 10 keyframes (0%, 10%, 25%, 40%, 50%, 60%, 75%, 90%, 100%, t_text)
    pct_points = [
        ("t00", 0.00),
        ("t10", 0.10),
        ("t25", 0.25),
        ("t40", 0.40),
        ("t50", 0.50),
        ("t60", 0.60),
        ("t75", 0.75),
        ("t90", 0.90),
        ("t100", 1.00),
    ]
    # Second pass converts only the sample frames. All other pixels are released during the scan.
    poses = sample_holds(cum_ends, tr_infos, bridge_flags, movie_flags, at) if png_files else {}
    wanted = {0}
    relay_windows = trace.windows() if check_relay else []
    for a, b in relay_windows[:n_transitions]:
        wanted.update((a, (a + b) // 2, b))
    for indices in poses.values():
        wanted.update(indices)
    keyframes = []
    for k, (t0,t1) in enumerate(boundary_windows):
        keys = [(label, at(pts[t0]+frac*(pts[t1]-pts[t0]))) for label,frac in pct_points]
        keys.append(("t_text", t1 if bridge_flags[k+1] else at(pts[t1]+.6)))
        keyframes.append(keys)
        if any(s.name.startswith("!!level_slider_") for s in slide_shapes[k]):
            wanted.update(range(t0,t1+1,max(1,(t1-t0)//22)))
        if spatial[k]:
            wanted.update(range(t0, t1 + 1))
        wanted.update((t0, t1))
        wanted.update(idx for _,idx in keys)
    for i, _, _ in dropouts:
        if check[i]:
            wanted.update((i-1,i,i+1))
    try:
        frames = {i: image for i, _, image in iter_frames(mp4, REVIEW_WIDTH, wanted)}
        if wanted.difference(frames):
            raise ValueError("Missing requested review frames during second decode")
    except (OSError, RuntimeError, ValueError, IndexError, subprocess.SubprocessError) as exc:
        return decode_failure(exc)
    relay = None
    if check_relay:
        relay = _window_report(p, mp4, tr_infos, trace, relay_windows, frames)
        if not relay["passed"]:
            findings.append(AuditFinding(
                3, "RELAY_MOTION_REVIEW", "warning", "needs_visual_review", None,
                f"Measured {len(relay_windows)}/{n_transitions} motion windows. "
                f"Hard cut targets {relay['hard_cut_targets']}, single-frame jumps {trace.jump_frames[:10]}, "
                f"black frames {trace.black_frames[:10]}. Check the saved transition timings.",
            ))
            review_timestamps.extend(stamp(i) for i in trace.jump_frames)
    sweep = None
    if sweep_color is not None:
        start, stop = sweep_window or (0, None)
        try:
            sweep = analyze_sweep(positions, width, start=start, stop=stop)
        except ValueError as exc:
            sweep = {"continuous": None, "reason": str(exc)}
        if not sweep["continuous"]:
            findings.append(AuditFinding(
                3, "SWEEP_MOTION_REVIEW", "warning", "needs_visual_review", None,
                sweep.get("reason", "Sweep marker stopped or reversed."), details=sweep,
            ))
    alignment = compare_poses(png_files, poses, frames) if poses else None
    if alignment and alignment["unmatched"]:
        findings.append(AuditFinding(3, "MP4_POSE_MISMATCH", "warning", "needs_visual_review", None,
            f'Static exports not found at expected holds on slides {alignment["unmatched"]}. Check file pairing and timing.'))
    for i,box,grid in dropouts:
        if not check[i]:
            continue
        ts = stamp(i)
        review_timestamps.append(ts)
        detail = {"timestamp_sec":ts, "frame":i, "bbox":box,"grid":grid}
        if strips_dir:
            detail["strip"] = _save_transition_strip(frames,[("before",i-1),("suspect",i),("after",i+1)],
                strips_dir/f"dropout_{i}.png", f"Frame {i} at {ts}s")
            crop = frames[i][int(box[1]*frames[i].shape[0]/grid[1]):math.ceil(box[3]*frames[i].shape[0]/grid[1]),
                             int(box[0]*frames[i].shape[1]/grid[0]):math.ceil(box[2]*frames[i].shape[1]/grid[0])]
            target = strips_dir/f"dropout_{i}_detail.png"
            Image.fromarray(crop).save(target)
            detail["crop"] = str(target)
            if export_clips:
                detail["clip"] = _export_clip_ffmpeg(mp4,max(0,ts-.5),min(total_sec,ts+.5),clips_dir/f"dropout_{i}.mp4")
        findings.append(AuditFinding(3,"SINGLE_FRAME_DROPOUT","warning","needs_visual_review",None,
                        f"Local detail disappears for one frame at {ts}s.",details=detail))
    for k, (t0, t1) in enumerate(boundary_windows):
        s_from, s_to = k + 1, k + 2
        span = max(1, t1 - t0)
        kf_pairs = keyframes[k]
        t_text = kf_pairs[-1][1]
        t25 = kf_pairs[2][1]
        t50 = kf_pairs[4][1]
        t75 = kf_pairs[6][1]
        t90 = kf_pairs[7][1]
        tr_b = tr_infos[k + 1]

        if strips_dir is not None:
            sp = _save_transition_strip(
                frames,
                kf_pairs,
                strips_dir / f"transition_S{s_from:02d}_S{s_to:02d}.png",
                f"Transition S{s_from:02d} -> S{s_to:02d} ({tr_b.kind}, {tr_b.duration_ms or 0}ms, bridge={bridge_flags[k + 1]})",
            )
            strips.append(sp)

        clip_path: str | None = None
        if clips_dir is not None:
            clip_s = max(0.0, stamp(t0) - 0.15)
            clip_e = min(total_sec, stamp(t_text) + 0.15)
            clip_path = _export_clip_ffmpeg(mp4, clip_s, clip_e, clips_dir / f"transition_S{s_from:02d}_S{s_to:02d}.mp4")
            if clip_path:
                clips.append(clip_path)

        ghost = 0.
        # A dissolve between crops of the same image may duplicate its outlines.
        if tr_b.kind == "fade" and not tr_b.through_black:
            prior = {s.name: s for s in slide_shapes[k] if s.is_picture and s.name.startswith("!!")}
            shifted = [s.name for s in slide_shapes[k+1] if s.name in prior and matched_crop(prior[s.name], s)]
            if shifted:
                review_timestamps.append(stamp(t50))
                findings.append(AuditFinding(3, "CROP_DISSOLVE_RISK", "warning", "needs_visual_review", s_to,
                    "A dissolve overlaps two views of the same artwork. Inspect the midpoint for doubling.",
                    shapes=shifted, details={"timestamp_sec": stamp(t50)}))
        if tr_b.is_morph and span >= 6:
            ghost, sample = max((double_edges(frames[t0],frames[j],frames[t1]),j) for j in (t25,t50,t75))
            if ghost >= .53:
                review_timestamps.append(stamp(sample))
                findings.append(AuditFinding(3,"DOUBLE_CONTOUR_SUSPECTED","warning","needs_visual_review",s_to,
                    f"Both endpoint contours remain visible near {stamp(sample)}s. Check the moving subject.",
                    details={"frame":sample, "timestamp_sec":stamp(sample),"retained_fraction":round(ghost,3)}))
        slider = None
        workspace_drop = None
        prism_track = None
        screen_ghost = None
        if tr_b.is_morph and span >= 6:
            # Detected motion windows can start or end mid-ease. Use decoded, settled holds as references.
            start = poses[s_from][0] if poses.get(s_from) else t0
            end = poses[s_to][0] if poses.get(s_to) else t1
            slide_sz = (prs.slide_width.inches, prs.slide_height.inches)
            if any(s.name.startswith("!!level_slider_") for s in slide_shapes[k]):
                slider=slider_progress(frames,[start,*range(t0,t1+1,max(1,(t1-t0)//22)),end],
                                       slide_shapes[k],slide_shapes[k+1],slide_sz)
            lenses = {s.name for s in slide_shapes[k] if s.name.startswith("!!lens_")}
            samples = [frames[j] for j in (t25, t50, t75)]
            if any(s.name in lenses for s in slide_shapes[k+1]):
                workspace_drop = workspace_loss(frames[start], frames[end], samples)
            else:
                workspace_drop = _screen_loss(slide_shapes[k], slide_shapes[k+1],
                    slide_sz, frames[start], frames[end], samples)
            if workspace_drop is not None and workspace_drop > .46:
                review_timestamps.append(stamp(t50))
                findings.append(AuditFinding(3,"PRISM_WORKSPACE_LOSS","warning","needs_visual_review",s_to,
                    "The workspace darkened during the handoff. Inspect the backdrop match.",
                    details={"lost_fraction":workspace_drop}))
            s_roi = _screen_roi(slide_shapes[k], slide_shapes[k+1], slide_sz, frames[start].shape)
            if s_roi is not None:
                best_ghost = None
                for j in (t25, t50, t75):
                    g = local_double_contour(frames[start], frames[j], frames[end], roi=s_roi)
                    g["frame"] = int(j)
                    g["timestamp_sec"] = stamp(j)
                    if best_ghost is None or g["max_band"] > best_ghost["max_band"]:
                        best_ghost = g
                screen_ghost = best_ghost
                if screen_ghost["flagged"]:
                    review_timestamps.append(screen_ghost["timestamp_sec"])
                    findings.append(AuditFinding(3,"SCREEN_DOUBLE_CONTOUR_SUSPECTED","warning","needs_visual_review",s_to,
                        f"S{s_from:02d}->S{s_to:02d}: Local double contours detected inside screen ROI near {screen_ghost['timestamp_sec']}s (max_band={screen_ghost['max_band']}).",
                        details=screen_ghost))
            # Only run box-translation tracker when the shared !!prism_* picture moves its box
            left_p = {s.name: s for s in slide_shapes[k] if s.is_picture and s.name.startswith("!!prism_")}
            right_p = next((s for s in slide_shapes[k+1] if s.is_picture and s.name in left_p), None)
            is_scroll_crop = (
                right_p is not None
                and (left_p[right_p.name].x, left_p[right_p.name].y, left_p[right_p.name].w, left_p[right_p.name].h)
                == (right_p.x, right_p.y, right_p.w, right_p.h)
                and matched_crop(left_p[right_p.name], right_p)
            )
            if not is_scroll_crop:
                prism_track = track_prism(frames, (start,t25,t50,t75,end), slide_shapes[k], slide_shapes[k+1], slide_sz)
                if prism_track and prism_track["review"]:
                    review_timestamps.append(stamp(t50))
                    findings.append(AuditFinding(3,"PRISM_SUBJECT_DRIFT","warning","needs_visual_review",s_to,
                        "PRISM image differs along its path. Check for a double image or UI leaking into the moving tile.",
                        details=prism_track))
        # Morph effectiveness check: verify continuous intermediate motion vs linear crossfade fallback
        mid_slice = mads[max(t0 + 1, t25) : min(n_frames, t75 + 1)]
        mid_motion = float(mid_slice.mean()) if mid_slice.size > 0 else 0.0
        total_change = float(np.mean(np.abs(frames[t1].astype(np.float32) - frames[t0].astype(np.float32))))
        blend_err = float(
            np.mean(
                np.abs(
                    frames[t50].astype(np.float32)
                    - 0.5 * (frames[t0].astype(np.float32) + frames[t1].astype(np.float32))
                )
            )
        )
        if tr_b.is_morph and total_change > 4.0 and mid_motion < 0.08 and not (slider and slider["moving"]):
            review_timestamps.append(stamp(t50))
            findings.append(
                AuditFinding(
                    3,
                    "MORPH_STATIC_OR_HARD_CUT",
                    "warning",
                    "heuristic",
                    s_to,
                    f"S{s_from:02d}->S{s_to:02d}: Morph transition shows high net change ({total_change:.1f}) but negligible mid-transition motion ({mid_motion:.2f}); verify Morph playback.",
                )
            )
        elif tr_b.is_morph and total_change > 8.0 and blend_err < 1.8:
            review_timestamps.append(stamp(t50))
            findings.append(
                AuditFinding(
                    3,
                    "MORPH_POSSIBLE_CROSSFADE_FALLBACK",
                    "info",
                    "needs_visual_review",
                    s_to,
                    f"S{s_from:02d}->S{s_to:02d}: Mid-frame closely matches 50% linear blend (err={blend_err:.2f}); verify subject spatially moved rather than fading.",
                    details={"blend_err": round(blend_err, 2), "timestamp_sec": stamp(t50)},
                )
            )

        micro_shift = float(np.mean(np.abs(frames[t1].astype(np.float32) - frames[t90].astype(np.float32))))
        # Separate smooth tail deceleration (FINAL_POSITION_MICRO_SHIFT) from isolated single-frame jumps
        t80_idx = at(pts[t0] + 0.80 * (pts[t1] - pts[t0]))
        tail_lo = max(1, t80_idx)
        tail_hi = min(n_frames - 1, t1 + 4)
        tail_mad_trace = [round(float(mads[fi]), 3) for fi in range(tail_lo, tail_hi)] if tail_hi > tail_lo else []
        tail_pts_trace = [stamp(fi) for fi in range(tail_lo, tail_hi)] if tail_hi > tail_lo else []
        jump_set = set(trace.jump_frames)
        win_jump_frames = sorted(fi for fi in range(t0 + 1, min(n_frames - 1, t1 + 2)) if fi in jump_set)
        # Also detect an isolated single-frame spike vs surrounding quiet frames
        for fi in range(max(1, t0 + 1), min(n_frames - 2, t1 + 2)):
            cur_m = float(mads[fi])
            nbr_m = [float(mads[j]) for j in (fi - 2, fi - 1, fi + 1, fi + 2) if 0 <= j < len(mads) and j != fi]
            if nbr_m and cur_m >= 8.0 and cur_m >= 3.0 * max(1.0, float(np.median(nbr_m))):
                if fi not in win_jump_frames:
                    win_jump_frames.append(fi)
        win_jump_frames.sort()
        tail_smooth = (not win_jump_frames)
        if win_jump_frames and not (movie_flags[k + 1] and not tr_b.duration_ms):
            review_timestamps.append(stamp(win_jump_frames[0]))
            findings.append(
                AuditFinding(
                    3,
                    "SINGLE_FRAME_JUMP_DETECTED",
                    "warning",
                    "needs_visual_review",
                    s_to,
                    f"S{s_from:02d}->S{s_to:02d}: isolated single-frame jump/spike at frame(s) {win_jump_frames[:5]} (peak MAD={max(float(mads[fi]) for fi in win_jump_frames):.1f}).",
                    details={"jump_frames": win_jump_frames[:8], "tail_mad_trace": tail_mad_trace, "tail_pts_trace": tail_pts_trace},
                )
            )
        if span >= 6 and micro_shift > 12.0 and not (movie_flags[k+1] and not tr_b.duration_ms):
            review_timestamps.append(stamp(t1))
            findings.append(
                AuditFinding(
                    3,
                    "FINAL_POSITION_MICRO_SHIFT",
                    "warning",
                    "heuristic",
                    s_to,
                    f"S{s_from:02d}->S{s_to:02d}: Large frame delta in final 10% (mad={micro_shift:.1f}, smooth_decel={tail_smooth}); check for snap/pop at transition end.",
                    details={"timestamp_sec": stamp(t1), "smooth_deceleration": tail_smooth, "tail_mad_trace": tail_mad_trace},
                )
            )

        mid_area = visible_area(frames[t50])
        if tr_b.is_morph and mid_area < .009 and min(visible_area(frames[t0]), visible_area(frames[t1])) > mid_area * 3:
            findings.append(AuditFinding(3, "SPARSE_MORPH_MIDPOINT", "info", "needs_visual_review", s_to,
                f"Little foreground remains at {stamp(t50)}s. Check the handoff scale against both endpoints."))
            review_timestamps.append(stamp(t50))

        strata_res = None
        if spatial[k] and span < 2:
            strata_res = {"passed": False, "failed_checks": [], "unverified_checks": ["short_spatial_window"]}
        elif spatial[k]:
            refs = {}
            if png_files and len(png_files) == n_slides:
                for key, path in zip(("start_ref", "end_ref"), png_files[k:k + 2]):
                    with Image.open(path) as ref:
                        refs[key] = ref.convert("RGB")
            strata_res = audit_spatial_transition(
                [frames[i] for i in range(t0, t1 + 1)], window=(0, t1 - t0), expected_3d=True, **refs
            )
            strata_res["frame_origin"] = t0
            if not strata_res["checks"].get("crossfade_detection", True) or not strata_res["checks"].get("ghosting_detection", True):
                review_timestamps.append(stamp(t50))
                findings.append(
                    AuditFinding(
                        3,
                        "CROSSFADE_GHOSTING_DETECTED",
                        "warning",
                        "needs_visual_review",
                        s_to,
                        f"S{s_from:02d}->S{s_to:02d}: STRATA QA detected crossfade or interior ghosting.",
                        details=strata_res["metrics"],
                    )
                )
            if not strata_res["checks"].get("hard_cut_detection", True):
                findings.append(
                    AuditFinding(
                        3,
                        "HARD_CUT_DETECTED",
                        "warning",
                        "heuristic",
                        s_to,
                        f"S{s_from:02d}->S{s_to:02d}: STRATA QA detected hard cut / insufficient motion frames.",
                        details=strata_res["metrics"],
                    )
                )
            if not strata_res["checks"].get("perspective_consistency", True):
                findings.append(
                    AuditFinding(
                        3,
                        "PSEUDO_3D_SCALE_ONLY",
                        "warning",
                        "heuristic",
                        s_to,
                        f"S{s_from:02d}->S{s_to:02d}: STRATA QA detected 2D scale/squash without 3D keystone foreshortening.",
                        details=strata_res["metrics"],
                    )
                )

        timeline_entries.append(
            {
                "from_slide": s_from,
                "to_slide": s_to,
                "is_bridge_target": bridge_flags[k + 1],
                "is_movie_target": movie_flags[k + 1],
                "transition_kind": tr_b.kind,
                "declared_duration_ms": tr_b.duration_ms,
                "start_frame": t0,
                "end_frame": t1,
                "start_sec": stamp(t0),
                "end_sec": stamp(t1),
                "duration_sec": round(stamp(t1)-stamp(t0), 4),
                "keyframes": {lbl: {"frame": fidx, "sec": stamp(fidx)} for lbl, fidx in kf_pairs},
                "slider_progress": slider,
                "workspace_loss": workspace_drop,
                "screen_double_contour": screen_ghost,
                "prism_track": prism_track,
                "double_contour_fraction": round(ghost, 3),
                "mid_motion_mad": round(mid_motion, 3),
                "midpoint_foreground_fraction": round(mid_area, 5),
                "net_change_mad": round(total_change, 3),
                "blend_similarity_err": round(blend_err, 3),
                "tail_shift_mad": round(micro_shift, 3),
                "tail_deceleration_smooth": tail_smooth,
                "tail_mad_trace": tail_mad_trace,
                "tail_pts_trace": tail_pts_trace,
                "single_frame_jump_frames": win_jump_frames,
                "strata_qa": strata_res,
                "strip": strips[-1] if strips else None,
                "clip": clip_path,
            }
        )

        # End-of-transition jump / flicker check
        if t1 + 2 < n_frames:
            post_mad = float(mads[t1 + 1])
            pre_mad = float(mads[t1])
            if post_mad > 18.0 and pre_mad < 2.5:
                findings.append(
                    AuditFinding(
                        3,
                        "END_OF_TRANSITION_JUMP",
                        "warning",
                        "heuristic",
                        s_to,
                        f"S{s_from:02d}->S{s_to:02d}: sharp post-transition visual pop (MAD={post_mad:.1f}) at frame {t1 + 1}.",
                    )
                )

        # Title ROI dual-presence ghosting check (separates structural risk from real pixel proof!)
        h_px, w_px = frames[0].shape[:2]
        roi_y0, roi_y1 = int(h_px * 0.06), int(h_px * 0.34)
        roi_x0, roi_x1 = int(w_px * 0.05), int(w_px * 0.90)
        f_start = frames[t0][roi_y0:roi_y1, roi_x0:roi_x1].astype(np.float32)
        f_mid = frames[t50][roi_y0:roi_y1, roi_x0:roi_x1].astype(np.float32)
        f_end = frames[t1][roi_y0:roi_y1, roi_x0:roi_x1].astype(np.float32)
        fa_map = {f.name: f for f in slide_shapes[k]}
        fb_map = {f.name: f for f in slide_shapes[k + 1]}
        if tr_b.is_morph and "!!title" in fa_map and "!!title" in fb_map:
            ta = (fa_map["!!title"].shape.text_frame.text or "").strip()
            tb = (fb_map["!!title"].shape.text_frame.text or "").strip()
            if ta and tb and ta != tb:
                std_s = float(f_start.std())
                std_e = float(f_end.std())
                mad_se = float(np.mean(np.abs(f_end - f_start)))
                # Edge density in title ROI to detect overlapping dual strokes at mid-transition
                def _edge_energy(img: np.ndarray) -> float:
                    gray = img.mean(axis=-1)
                    gx = np.abs(gray[:, 1:] - gray[:, :-1]).mean()
                    gy = np.abs(gray[1:, :] - gray[:-1, :]).mean()
                    return float(gx + gy)

                edge_s = _edge_energy(f_start)
                edge_m = _edge_energy(f_mid)
                edge_e = _edge_energy(f_end)
                diff_mid_vs_blend = float(np.mean(np.abs(f_mid - 0.5 * (f_start + f_end))))

                has_text_pixels = std_s > 6.0 and std_e > 6.0 and mad_se > 2.0
                dual_stroke_spike = edge_m > 1.12 * max(edge_s, edge_e) and diff_mid_vs_blend < mad_se * 0.55
                if has_text_pixels and dual_stroke_spike:
                    findings.append(
                        AuditFinding(
                            3,
                            "TITLE_GHOSTING_CONFIRMED",
                            "error",
                            "deterministic",
                            s_to,
                            f"S{s_from:02d}->S{s_to:02d}: confirmed title stroke ghosting (edge spike {edge_m:.2f} vs {max(edge_s, edge_e):.2f}, blend delta={diff_mid_vs_blend:.1f}).",
                            shapes=["!!title"],
                            autofixable=True,
                        )
                    )
                elif has_text_pixels:
                    findings.append(
                        AuditFinding(
                            3,
                            "TITLE_GHOSTING_SUSPECTED",
                            "warning",
                            "needs_visual_review",
                            s_to,
                            f"S{s_from:02d}->S{s_to:02d}: differing titles share '!!title' with active ROI changes (mad={mad_se:.1f}); inspect transition strip visually.",
                            shapes=["!!title"],
                            autofixable=True,
                        )
                    )
                else:
                    findings.append(
                        AuditFinding(
                            3,
                            "TITLE_GHOSTING_RISK",
                            "warning",
                            "heuristic",
                            s_to,
                            f"S{s_from:02d}->S{s_to:02d}: structural '!!title' mismatch in PPTX, but video ROI lacks pixel variation (std={std_s:.1f}/{std_e:.1f}); cannot confirm visually.",
                            shapes=["!!title"],
                            autofixable=True,
                        )
                    )

        # Always surface strip for agent visual review when high motion occurs
        peak_mad = float(mads[t0 : t1 + 1].max()) if t1 >= t0 else 0.0
        if peak_mad > 3.0 and strips_dir is not None:
            findings.append(
                AuditFinding(
                    3,
                    "TRANSITION_VISUAL_REVIEW",
                    "info",
                    "needs_visual_review",
                    s_to,
                    f"S{s_from:02d}->S{s_to:02d}: inspect strip for subtle collisions, pop-ins, or CJK text legibility.",
                    details={"strip": strips[-1], "peak_mad": round(peak_mad, 2)},
                )
            )

    if out_path_dir is not None:
        (out_path_dir / "motion_timeline.json").write_text(
            json.dumps(
                {
                    "pptx": str(p),
                    "mp4": str(mp4),
                    "fps": round(fps, 3),
                    "duration_sec": round(total_sec, 3),
                    "review_timestamps_sec": sorted(set(review_timestamps)),
                    "transitions": timeline_entries,
                },
                indent=2,
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )

    errors = sum(1 for f in findings if f.severity == "error")
    warnings = sum(1 for f in findings if f.severity == "warning")
    return {
        "pptx": str(p),
        "mp4": str(mp4),
        "tier": 3,
        "verification_level": "rendered_mp4_video",
        "scheduled_duration_sec": scheduled,
        "duration_consistent": duration_ok,
        "video_alignment": alignment,
        "relay_qa": relay,
        "mixed_deck_motion": (
            {
                "is_mixed": True,
                "morph_boundaries": sum(1 for t in tr_infos[1:] if t.is_morph),
                "fade_boundaries": sum(1 for t in tr_infos[1:] if t.kind == "fade"),
                "other_boundaries": sum(1 for t in tr_infos[1:] if not t.is_morph and t.kind != "fade"),
                "black_frames": trace.black_frames[:20],
                "jump_frames": trace.jump_frames[:20],
            }
            if is_mixed_deck
            else None
        ),
        "sweep_qa": sweep,
        "measured_timing_summary": trace.timing_summary(),
        "skipped": False,
        "frames": n_frames,
        "fps": round(fps, 3),
        "duration_sec": round(total_sec, 3),
        "transition_strips": strips,
        "transition_clips": clips,
        "timeline": timeline_entries,
        "review_timestamps_sec": sorted(set(review_timestamps)),
        "errors": errors,
        "warnings": warnings,
        "passed": errors == 0,
        "findings": [f.to_dict() for f in findings],
    }
