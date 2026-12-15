"""Tier 3 Dynamic Video Motion Auditor (PyAV / FFmpeg frame extraction & transition analysis)."""
from __future__ import annotations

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
from .morph_engine import inspect_transition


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
    tw, th = 280, 158
    pad_top, pad_bot = 28, 24
    canvas = Image.new("RGB", (tw * len(indices), th + pad_top + pad_bot), (14, 15, 19))
    draw = ImageDraw.Draw(canvas)
    font = _load_font(13)
    draw.text((8, 6), title_text, fill=(235, 238, 245), font=font)
    for i, (label, idx) in enumerate(indices):
        clamped = max(0, min(len(frames) - 1, idx))
        tile = Image.fromarray(frames[clamped], mode="RGB").resize((tw, th), Image.Resampling.LANCZOS)
        canvas.paste(tile, (i * tw, pad_top))
        draw.text((i * tw + 8, pad_top + th + 4), f"{label} (f{clamped})", fill=(185, 195, 210), font=font)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(out_path)
    return str(out_path)


def audit_motion(
    pptx_path: str | Path,
    mp4_path: str | Path | None = None,
    out_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Run Tier 3 dynamic MP4 video analysis and extract transition inspection strips."""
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

    # Identify active transition windows or partition uniformly across slide boundaries
    strips: list[str] = []
    strips_dir = (Path(out_dir).resolve() / "motion_strips") if out_dir is not None else None
    n_transitions = max(0, n_slides - 1)

    # Estimate per-slide time slice & locate local MAD peak near each boundary
    boundary_windows: list[tuple[int, int]] = []
    if n_transitions > 0:
        est_span = n_frames / max(1, n_slides)
        for k in range(n_transitions):
            approx_center = int(round((k + 1) * est_span))
            search_lo = max(1, int(approx_center - est_span * 0.45))
            search_hi = min(n_frames - 2, int(approx_center + est_span * 0.45))
            win_mads = mads[search_lo : search_hi + 1]
            if win_mads.size > 0 and float(win_mads.max()) > 0.35:
                active = np.where(win_mads > max(0.25, float(win_mads.max()) * 0.15))[0]
                t_start = search_lo + int(active[0]) - 1
                t_end = search_lo + int(active[-1])
                t_start = max(0, t_start)
                t_end = min(n_frames - 1, max(t_start + 2, t_end))
            else:
                t_start = max(0, approx_center - max(2, int(round(fps * 0.4))))
                t_end = min(n_frames - 1, approx_center + max(2, int(round(fps * 0.4))))
            boundary_windows.append((t_start, t_end))

    # Global unexpected black-frame & blank-frame check
    allows_black = any(tr.kind == "fade" for tr in tr_infos)
    black_runs = np.where(lumas < 8.0)[0]
    if black_runs.size >= max(2, int(fps * 0.15)) and not allows_black:
        findings.append(
            AuditFinding(
                3,
                "UNEXPECTED_BLACK_FRAMES",
                "warning",
                "deterministic",
                None,
                f"Detected {int(black_runs.size)} near-black frames (luma < 8.0) without declared fade_black transition.",
                details={"first_frame": int(black_runs[0]), "count": int(black_runs.size)},
            )
        )

    flat_frames = np.where(stds < 1.5)[0]
    if flat_frames.size >= max(3, int(fps * 0.2)) and not allows_black:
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

    # Analyze each transition window
    for k, (t0, t1) in enumerate(boundary_windows):
        s_from, s_to = k + 1, k + 2
        t25 = t0 + (t1 - t0) // 4
        t50 = t0 + (t1 - t0) // 2
        t75 = t0 + (3 * (t1 - t0)) // 4
        t_text = min(n_frames - 1, t1 + max(2, int(round(fps * 0.6))))
        tr_b = tr_infos[k + 1]

        if strips_dir is not None:
            sp = _save_transition_strip(
                frames,
                [("t00", t0), ("t25", t25), ("t50", t50), ("t75", t75), ("t100", t1), ("t_text", t_text)],
                strips_dir / f"transition_S{s_from:02d}_S{s_to:02d}.png",
                f"Transition S{s_from:02d} -> S{s_to:02d} ({tr_b.kind}, {tr_b.duration_ms or 0}ms)",
            )
            strips.append(sp)

        # Morph effectiveness check: verify continuous intermediate motion
        if tr_b.is_morph:
            mid_slice = mads[max(t0 + 1, t25) : min(n_frames, t75 + 1)]
            mid_motion = float(mid_slice.mean()) if mid_slice.size > 0 else 0.0
            total_change = float(np.mean(np.abs(frames[t1].astype(np.float32) - frames[t0].astype(np.float32))))
            if total_change > 4.0 and mid_motion < 0.08:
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

        # Title ROI dual-presence ghosting heuristic
        h_px, w_px = frames[0].shape[:2]
        roi_y0, roi_y1 = int(h_px * 0.08), int(h_px * 0.34)
        roi_x0, roi_x1 = int(w_px * 0.05), int(w_px * 0.90)
        f_start = frames[t0][roi_y0:roi_y1, roi_x0:roi_x1].astype(np.float32)
        f_mid = frames[t50][roi_y0:roi_y1, roi_x0:roi_x1].astype(np.float32)
        f_end = frames[t1][roi_y0:roi_y1, roi_x0:roi_x1].astype(np.float32)
        # Check if mid-transition title ROI contains blended residue of both start and end
        fa_map = {f.name: f for f in slide_shapes[k]}
        fb_map = {f.name: f for f in slide_shapes[k + 1]}
        if tr_b.is_morph and "!!title" in fa_map and "!!title" in fb_map:
            ta = (fa_map["!!title"].shape.text_frame.text or "").strip()
            tb = (fb_map["!!title"].shape.text_frame.text or "").strip()
            if ta and tb and ta != tb:
                diff_mid_vs_blend = float(np.mean(np.abs(f_mid - 0.5 * (f_start + f_end))))
                findings.append(
                    AuditFinding(
                        3,
                        "TITLE_GHOSTING_CONFIRMED",
                        "error",
                        "deterministic",
                        s_to,
                        f"S{s_from:02d}->S{s_to:02d}: differing titles share '!!title' during Morph (mid-blend delta={diff_mid_vs_blend:.1f}). Use SmartTextMatcher slide-unique naming.",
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
        "errors": errors,
        "warnings": warnings,
        "passed": errors == 0,
        "findings": [f.to_dict() for f in findings],
    }
