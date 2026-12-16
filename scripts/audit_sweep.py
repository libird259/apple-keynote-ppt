"""Measure a high-contrast vertical playhead in a decoded horizontal sweep."""

import argparse
import json
from pathlib import Path

import numpy as np

from .audit_motion import decode_video_frames


def track(frames, color="FF933C", tolerance=78, height_fraction=0.39):
    """Find one narrow vertical strip in each frame, rejecting ambiguous candidates."""
    rgb = np.array(bytes_to_rgb(color), dtype=np.int16)
    xs = []
    for frame in frames:
        h, w = frame.shape[:2]
        mask = np.ones((h, w), bool)
        for channel, v in enumerate(rgb):
            values = frame[:, :, channel]
            mask &= (values >= max(0, int(v) - tolerance)) & (values <= min(255, int(v) + tolerance))
        cols = np.flatnonzero(mask.sum(0) >= height_fraction * h)
        if not len(cols) or cols[-1] - cols[0] >= 0.04 * w or np.max(np.diff(cols), initial=0) > 2:
            xs.append(None)
        else:
            xs.append(float(cols.mean()))
    return xs


def bytes_to_rgb(color):
    data = bytes.fromhex(color.lstrip("#"))
    if len(data) != 3:
        raise ValueError("Use a six-digit hex color")
    return list(data)


def analyze(xs, width, *, start=0, stop=None):
    """Report duplicate positions and reversals over the interior 80% of a traverse."""
    if start < 0 or (stop is not None and stop > len(xs)):
        raise ValueError("Frame window outside clip")
    points = [(i, x) for i, x in enumerate(xs[start:stop], start) if x is not None]
    if len(points) < 8 or abs(points[-1][1] - points[0][1]) < width * 0.25:
        raise ValueError("Insufficient evidence of one wide sweep")
    a, x0 = points[0]
    b, x1 = points[-1]
    if len(points) != b - a + 1:
        raise ValueError("Marker lost or ambiguous. Narrow the frame window")
    x = np.array([v for _, v in points])
    p = (x - x0) / (x1 - x0)
    middle = np.flatnonzero((p >= 0.1) & (p <= 0.9))
    if len(middle) < 6:
        raise ValueError("Insufficient samples in the moving region")
    i, j = int(middle[0]), int(middle[-1])
    dx = np.diff(x[i : j + 1]) * np.sign(x1 - x0)
    stationary = np.flatnonzero(dx == 0)
    backward = np.flatnonzero(dx < 0)
    return dict(
        first=a,
        last=b,
        interior=[a + i, a + j],
        sample_width=width,
        repeated_positions=(stationary + a + i + 1).tolist(),
        reversals=(backward + a + i + 1).tolist(),
        median_step_px=float(np.median(dx)),
        peak_step_px=float(dx.max()),
        continuous=not (len(stationary) or len(backward)),
    )


def audit_sweep(path, color="FF933C", **window):
    frames, rate = decode_video_frames(Path(path), target_width=480)
    if not frames:
        raise ValueError("Video has no frames")
    return dict(fps=rate, **analyze(track(frames, color), frames[0].shape[1], **window))


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("file", type=Path)
    p.add_argument("--color", default="FF933C")
    p.add_argument("--start", type=int, default=0)
    p.add_argument("--stop", type=int)
    args = p.parse_args()
    result = audit_sweep(args.file, args.color, start=args.start, stop=args.stop)
    print(json.dumps(result, indent=2))
    raise SystemExit(0 if result["continuous"] else 1)
