"""Presentation-time decoding and local motion diagnostics with bounded pixel storage."""

from __future__ import annotations

import json
import shutil
import subprocess
from fractions import Fraction
from pathlib import Path

import numpy as np

# Keep pixel-dependent motion thresholds identical across standalone and combined reports.
REVIEW_WIDTH = 480


def iter_frames(path: Path, width=640, wanted=None):
    """Yield (display index, relative PTS, RGB). Skip conversion of unrequested frames."""
    try:
        import av
    except ImportError:
        yield from _pipe(path, width, wanted)
        return
    last = max(wanted) if wanted else None
    with av.open(str(path)) as container:
        stream = container.streams.video[0]
        stream.thread_type = "AUTO"
        fps = float(stream.average_rate or 30)
        w = min(width, stream.width)
        h = max(2, round(stream.height * w / stream.width / 2) * 2)
        for i, f in enumerate(container.decode(video=0)):
            if not i:
                origin = f.time or 0.0
            if wanted is None or i in wanted:
                yield (
                    i,
                    f.time - origin if f.time is not None else i / fps,
                    f.reformat(width=w, height=h, format="rgb24").to_ndarray(),
                )
            if i == last:
                break


def _pipe(path, width, wanted):
    if not shutil.which("ffmpeg") or not shutil.which("ffprobe"):
        raise RuntimeError("Install PyAV or FFmpeg with ffprobe to decode rendered video")
    data = json.loads(
        subprocess.check_output(
            [
                "ffprobe",
                "-v",
                "error",
                "-select_streams",
                "v:0",
                "-show_entries",
                "stream=width,height,avg_frame_rate:frame=best_effort_timestamp_time",
                "-of",
                "json",
                str(path),
            ]
        )
    )
    info = data["streams"][0]
    rate = info.get("avg_frame_rate", "0/0")
    fps = float(Fraction(rate)) if rate != "0/0" else 30.0
    w = min(width, info["width"])
    h = max(2, round(info["height"] * w / info["width"] / 2) * 2)
    n = w * h * 3
    cmd = [
        "ffmpeg",
        "-nostdin",
        "-v",
        "error",
        "-i",
        str(path),
        "-map",
        "0:v:0",
        "-vf",
        f"scale={w}:{h}",
        "-fps_mode",
        "passthrough",
        "-f",
        "rawvideo",
        "-pix_fmt",
        "rgb24",
        "-",
    ]
    times = data.get("frames", [])
    origin = float(times[0].get("best_effort_timestamp_time", 0)) if times else 0.0
    with subprocess.Popen(cmd, stdout=subprocess.PIPE) as proc:
        try:
            i = 0
            while block := proc.stdout.read(n):
                if len(block) != n:
                    raise ValueError("Truncated video frame")
                if wanted is None or i in wanted:
                    ts = times[i].get("best_effort_timestamp_time") if i < len(times) else None
                    yield (
                        i,
                        float(ts) - origin if ts is not None else i / fps,
                        np.frombuffer(block, np.uint8).reshape(h, w, 3),
                    )
                i += 1
            if proc.wait():
                raise RuntimeError("Video decoding failed")
        finally:
            if proc.poll() is None:
                proc.kill()


def _dropout(a, b, c):
    """A→B→A with a localized loss of detail. Reject full-frame flashes and simple translations."""
    delta = np.minimum(abs(a - b), abs(c - b))
    changed = (delta > 18) & (abs(a - c) < delta * 0.3)
    area = changed.mean()
    if not 0.001 < area < 0.65 or abs(a - c).mean() > 0.36 * delta.mean():
        return None
    y, x = np.nonzero(changed)
    y0, y1 = max(0, int(y.min()) - 2), min(len(a), int(y.max()) + 3)
    x0, x1 = max(0, int(x.min()) - 2), min(a.shape[1], int(x.max()) + 3)

    def texture(f):
        z = f[y0:y1, x0:x1]
        return abs(np.diff(z, axis=0)).mean() + abs(np.diff(z, axis=1)).mean()

    ref = min(texture(a), texture(c))
    if ref < 1 or texture(b) > 0.67 * ref:
        return None
    return [x0, y0, x1, y1]


def scan(path, width=320, *, observe=None):
    """Keep only three luminance planes, scalar time series and candidate coordinates."""
    times, means, stds, mads, hits = [], [], [], [], []
    older = previous = None
    for i, ts, rgb in iter_frames(path, width):
        if observe is not None:
            observe(i, ts, rgb)
        current = rgb[:, :, 0] * np.float32(0.299) + rgb[:, :, 1] * np.float32(0.587) + rgb[:, :, 2] * np.float32(0.114)
        times.append(ts)
        means.append(current.mean())
        stds.append(current.std())
        mad = float(abs(current - previous).mean()) if i else 0.0
        if i >= 2 and min(mad, mads[-1]) > 0.12:
            box = _dropout(older, previous, current)
            if box:
                hits.append((i - 1, box, [current.shape[1], current.shape[0]]))
        mads.append(mad)
        older, previous = previous, current
    return np.asarray(times), np.asarray(means), np.asarray(stds), np.asarray(mads), hits


def double_edges(start, middle, end):
    """Estimate whether both distinct outer contours persist together in a Morph midpoint."""

    def edges(frame):
        a = frame.astype(np.float32).mean(axis=2)
        return np.maximum(abs(np.diff(a, axis=0, append=a[-1:])), abs(np.diff(a, axis=1, append=a[:, -1:])))

    a, b, c = map(edges, (start, middle, end))

    def retained(left, right):
        unique = (left > 40) & (right < 9)
        if unique.sum() < max(12, left.size * 0.00045):
            return 0.0
        return float(((b[unique] > 0.26 * left[unique]) & (b[unique] < 0.84 * left[unique])).mean())

    return min(retained(a, c), retained(c, a))
