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
from .continuity_engine import is_bridge_slide
from .morph_engine import P_NS, inspect_transition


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
    """Decode MP4 frames resized to `target_width` via PyAV (with FFmpeg pipe fallback)."""
    try:
        import av

        frames: list[np.ndarray] = []
        fps = 30.0
        with av.open(str(mp4_path)) as container:
            stream = container.streams.video[0]
            if stream.average_rate:
                fps = float(stream.average_rate)
            src_w = stream.width or target_width
            src_h = stream.height or 360
            tw = min(target_width, src_w)
            th = max(2, int(round(src_h * (tw / max(1, src_w)))) // 2 * 2)
            for frame in container.decode(video=0):
                arr = frame.reformat(width=tw, height=th, format="rgb24").to_ndarray()
                frames.append(arr)
        return frames, fps
    except Exception:
        pass

    ff = shutil.which("ffmpeg")
    fp = shutil.which("ffprobe")
    if not ff:
        raise RuntimeError("Neither PyAV ('av') nor 'ffmpeg' is available to decode MP4 frames.")

    tw, th, fps = target_width, int(round(target_width * 9 / 16)) // 2 * 2, 30.0
    if fp:
        pr = subprocess.run(
            [fp, "-v", "error", "-select_streams", "v:0", "-show_entries", "stream=r_frame_rate", "-of", "default=nk=1:nw=1", str(mp4_path)],
            capture_output=True,
            text=True,
            check=False,
        )
        if pr.returncode == 0 and "/" in pr.stdout:
            num, den = pr.stdout.strip().splitlines()[0].split("/", 1)
            if float(den) > 0:
                fps = float(num) / float(den)

    cmd = [
        ff,
        "-v",
        "error",
        "-i",
        str(mp4_path),
        "-vf",
        f"scale={tw}:{th}",
        "-f",
        "rawvideo",
        "-pix_fmt",
        "rgb24",
        "-",
    ]
    proc = subprocess.run(cmd, capture_output=True, check=True)
    frame_bytes = tw * th * 3
    raw = proc.stdout
    n = len(raw) // frame_bytes
    frames = [
        np.frombuffer(raw[i * frame_bytes : (i + 1) * frame_bytes], dtype=np.uint8).reshape((th, tw, 3)).copy()
        for i in range(n)
    ]
    return frames, fps


def _save_transition_strip(
    frames: list[np.ndarray],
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
        clamped = max(0, min(len(frames) - 1, idx))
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
) -> dict[str, Any]:
    """Run Tier 3 dynamic MP4 video analysis and extract 10-frame transition inspection strips."""
    p = Path(pptx_path).resolve()
    prs = Presentation(str(p))

    if mp4_path is None:
        return {
            "pptx": str(p),
            "tier": 3,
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
            "skipped": False,
            "errors": 1,
            "warnings": 0,
            "passed": False,
            "transition_strips": [],
            "findings": [AuditFinding(3, "MP4_MISSING", "error", "deterministic", None, f"MP4 missing or empty: {mp4}").to_dict()],
        }

    frames, fps = decode_video_frames(mp4)
    n_frames = len(frames)
    if n_frames < 4:
        return {
            "pptx": str(p),
            "tier": 3,
            "skipped": False,
            "errors": 1,
            "warnings": 0,
            "passed": False,
            "transition_strips": [],
            "findings": [AuditFinding(3, "MP4_TOO_SHORT", "error", "deterministic", None, f"Video has only {n_frames} frames.").to_dict()],
        }

    lumas = np.array([float(f.mean()) for f in frames], dtype=np.float32)
    stds = np.array([float(f.std()) for f in frames], dtype=np.float32)
    mads = np.zeros(n_frames, dtype=np.float32)
    for i in range(1, n_frames):
        mads[i] = float(np.mean(np.abs(frames[i].astype(np.float32) - frames[i - 1].astype(np.float32))))

    findings: list[AuditFinding] = []
    n_slides = len(prs.slides)
    tr_infos = [inspect_transition(sl) for sl in prs.slides]
    slide_shapes = [flatten_slide_shapes(sl) for sl in prs.slides]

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
    bridge_flags = [is_bridge_slide(sl) is not None for sl in prs.slides]
    movie_flags = [sl._element.find(f".//{{{P_NS}}}video") is not None for sl in prs.slides]

    total_sec = n_frames / max(1.0, fps)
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
            approx_center = int(round(approx_center_sec * fps))
            half_search = max(4, int(round(max(tr_sec * 1.4, 0.9) * fps)))
            search_lo = max(1, approx_center - half_search)
            search_hi = min(n_frames - 2, approx_center + half_search)
            # Bound each search by the quiet midpoint between adjacent
            # transitions. Exclude motion inside an automatic movie slide.
            if k > 0 and not bridge_flags[k]:
                prev_end = cum_ends[k-1] + (tr_infos[k].duration_ms or 0)/1000
                search_lo = max(search_lo, round(fps*(prev_end + approx_center_sec)/2))
            if k+1 < n_transitions and not bridge_flags[k+1]:
                search_hi = min(search_hi, round(fps*(min(approx_center_sec+tr_sec, cum_ends[k+1]) + cum_ends[k+1])/2))
            if movie_flags[k] or movie_flags[k+1]:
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
    for slide, (start, end) in zip(list(prs.slides)[1:], boundary_windows):
        fade = slide._element.find(".//{*}transition/{*}fade")
        if fade is not None and fade.get("thruBlk") in ("1", "true"):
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
    for k, (t0, t1) in enumerate(boundary_windows):
        s_from, s_to = k + 1, k + 2
        span = max(1, t1 - t0)
        kf_pairs: list[tuple[str, int]] = [(lbl, t0 + int(round(p * span))) for lbl, p in pct_points]
        t_text = min(n_frames - 1, t1 + max(2, int(round(fps * 0.6))))
        if bridge_flags[k+1]:
            t_text = t1  # No reading dwell on an auto-advanced intermediate pose.
        kf_pairs.append(("t_text", t_text))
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
            clip_s = max(0.0, (t0 / fps) - 0.15)
            clip_e = min(total_sec, (t_text / fps) + 0.15)
            clip_path = _export_clip_ffmpeg(mp4, clip_s, clip_e, clips_dir / f"transition_S{s_from:02d}_S{s_to:02d}.mp4")
            if clip_path:
                clips.append(clip_path)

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
        if tr_b.is_morph and total_change > 4.0 and mid_motion < 0.08:
            review_timestamps.append(round(t50 / fps, 3))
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
            review_timestamps.append(round(t50 / fps, 3))
            findings.append(
                AuditFinding(
                    3,
                    "MORPH_POSSIBLE_CROSSFADE_FALLBACK",
                    "info",
                    "needs_visual_review",
                    s_to,
                    f"S{s_from:02d}->S{s_to:02d}: Mid-frame closely matches 50% linear blend (err={blend_err:.2f}); verify subject spatially moved rather than fading.",
                    details={"blend_err": round(blend_err, 2), "timestamp_sec": round(t50 / fps, 3)},
                )
            )

        micro_shift = float(np.mean(np.abs(frames[t1].astype(np.float32) - frames[t90].astype(np.float32))))
        if span >= 6 and micro_shift > 12.0 and not (movie_flags[k+1] and not tr_b.duration_ms):
            review_timestamps.append(round(t1 / fps, 3))
            findings.append(
                AuditFinding(
                    3,
                    "FINAL_POSITION_MICRO_SHIFT",
                    "warning",
                    "heuristic",
                    s_to,
                    f"S{s_from:02d}->S{s_to:02d}: Large frame delta in final 10% (mad={micro_shift:.1f}); check for snap/pop at transition end.",
                    details={"timestamp_sec": round(t1 / fps, 3)},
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
                "start_sec": round(t0 / fps, 3),
                "end_sec": round(t1 / fps, 3),
                "duration_sec": round((t1 - t0) / max(1.0, fps), 3),
                "keyframes": {lbl: {"frame": fidx, "sec": round(fidx / fps, 3)} for lbl, fidx in kf_pairs},
                "mid_motion_mad": round(mid_motion, 3),
                "net_change_mad": round(total_change, 3),
                "blend_similarity_err": round(blend_err, 3),
                "tail_shift_mad": round(micro_shift, 3),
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
                    "duration_sec": round(n_frames / max(1.0, fps), 2),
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
        "skipped": False,
        "frames": n_frames,
        "fps": round(fps, 3),
        "duration_sec": round(n_frames / max(1.0, fps), 2),
        "transition_strips": strips,
        "transition_clips": clips,
        "timeline": timeline_entries,
        "review_timestamps_sec": sorted(set(review_timestamps)),
        "errors": errors,
        "warnings": warnings,
        "passed": errors == 0,
        "findings": [f.to_dict() for f in findings],
    }
