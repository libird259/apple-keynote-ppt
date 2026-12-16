"""Verify an explicitly indexed movie-to-slide handoff in the rendered presentation."""

from __future__ import annotations

import io
from pathlib import Path

import numpy as np
from pptx.oxml.ns import qn


def _rgb(frame):
    return frame.reformat(width=320, height=180, format="rgb24", interpolation="AREA").to_ndarray().astype(np.float32)


def _compare(a, b):
    # A small object disappearing can leave a low global mean. Also test 10x10 regions.
    delta = np.abs(a - b).mean(axis=2)
    mean = float(delta.mean())
    peak = float(delta.reshape(18, 10, 32, 10).mean(axis=(1, 3)).max())
    return {"mean_rgb_delta": round(mean, 3), "peak_tile_delta": round(peak, 3)}, mean <= 2 and peak <= 12


def _embedded_tail(av, slide):
    videos = slide._element.xpath(".//a:videoFile")
    if len(videos) != 1:
        return None
    rid = videos[0].get(qn("r:link"))
    if not rid or rid not in slide.part.rels or slide.part.rels[rid].is_external:
        return None
    # Never open a URL from the deck. Only decode the packaged MP4 bytes.
    with av.open(io.BytesIO(slide.part.related_part(rid).blob), format="mov") as clip:
        tail = None
        for frame in clip.decode(video=0):
            tail = frame
        return _rgb(tail) if tail is not None else None


def verify_movie_handoffs(prs, targets: set[int], boundaries: dict[int, int], mp4_path: str | Path | None):
    """Map physical target slide numbers to evidence. Never guess boundaries from dwell times."""
    for page, start in boundaries.items():
        if type(page) is not int or page not in targets:
            raise ValueError(f"Slide {page} is not a direct entry after a movie")
        if type(start) is not int or start < 1:
            raise ValueError("Movie boundaries require the first incoming frame index (zero-based, >= 1)")
    ordered = sorted(boundaries)
    if any(boundaries[a] >= boundaries[b] for a, b in zip(ordered, ordered[1:])):
        raise ValueError("Movie frame indices must increase in slide order")

    evidence = {n: {"status": "unverified", "reason": "missing_boundary"} for n in targets}
    if not boundaries:
        return evidence
    for n, start in boundaries.items():
        evidence[n] = {"status": "unverified", "frame": start, "reason": "missing_render"}
    if not mp4_path or not Path(mp4_path).is_file():
        return evidence
    try:
        import av
    except ImportError:
        for n in boundaries:
            evidence[n]["reason"] = "pyav_unavailable"
        return evidence

    # Decode display order, retaining only the adjacent frames at supplied boundaries.
    wanted = {i for start in boundaries.values() for i in (start - 1, start)}
    last = max(wanted)
    samples = {}
    try:
        with av.open(str(mp4_path), format="mov") as render:
            for i, frame in enumerate(render.decode(video=0)):
                if i in wanted:
                    samples[i] = _rgb(frame)
                if i >= last:
                    break
    except (OSError, ValueError, IndexError, av.error.FFmpegError):
        for n in boundaries:
            evidence[n]["reason"] = "render_decode_error"
        return evidence

    for n, start in boundaries.items():
        item = evidence[n]
        if start not in samples or start - 1 not in samples:
            item["reason"] = "frame_out_of_range"
            continue
        try:
            tail = _embedded_tail(av, prs.slides[n - 2])
        except (OSError, ValueError, IndexError, av.error.FFmpegError):
            item["reason"] = "clip_decode_error"
            continue
        if tail is None or float(tail.mean(axis=2).std()) < 8:
            item["reason"] = "no_distinct_tail"
            continue
        before, after = samples[start - 1], samples[start]
        item["clip_to_render"], anchored = _compare(tail, before)
        item["adjacent_frames"], same = _compare(before, after)
        if not anchored:
            item["reason"] = "outgoing_frame_not_clip_tail"
            continue
        item["clip_to_incoming"], same_tail = _compare(tail, after)
        item.pop("reason")
        item["status"] = "matched" if same and same_tail else "mismatch"
    return evidence
