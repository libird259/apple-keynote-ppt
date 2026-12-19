"""Measure a high-contrast vertical playhead in a decoded horizontal sweep."""

import argparse
import json
from pathlib import Path

import numpy as np

from .frame_scan import REVIEW_WIDTH, iter_frames


def track(frames, color="FF933C", tolerance=78, height_fraction=0.39):
    """Find one narrow vertical strip in each frame, rejecting ambiguous candidates."""
    rgb = bytes_to_rgb(color)
    return [_marker_x(frame, rgb, tolerance, height_fraction) for frame in frames]


def _marker_x(frame, rgb, tolerance=78, height_fraction=0.39):
    h, w = frame.shape[:2]
    mask = np.ones((h, w), bool)
    for channel, v in enumerate(rgb):
        values = frame[:, :, channel]
        mask &= (values >= max(0, v - tolerance)) & (values <= min(255, v + tolerance))
    cols = np.flatnonzero(mask.sum(0) >= height_fraction * h)
    if not len(cols) or cols[-1] - cols[0] >= 0.04 * w or np.max(np.diff(cols), initial=0) > 2:
        return None
    return float(cols.mean())


def bytes_to_rgb(color):
    spec = color.removeprefix("#")
    if len(spec) != 6 or not all(ch in "0123456789abcdefABCDEF" for ch in spec):
        raise ValueError("Use a six-digit hex color")
    return list(bytes.fromhex(spec))


def analyze(xs, width, *, start=0, stop=None):
    """Report duplicate positions and reversals over the interior 80% of a traverse."""
    if not 0 <= start < len(xs) or (stop is not None and not start < stop <= len(xs)):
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
    rgb = bytes_to_rgb(color)
    xs = []
    for _, pts, frame in iter_frames(Path(path), width=REVIEW_WIDTH):
        xs.append(_marker_x(frame, rgb))
    if not xs:
        raise ValueError("Video has no frames")
    rate = (len(xs) - 1) / pts if pts > 0 else 30.0
    return dict(fps=rate, **analyze(xs, frame.shape[1], **window))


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
