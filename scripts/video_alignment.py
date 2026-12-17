"""Cross-check exported static poses against decoded slides in playback order."""

from pathlib import Path

import numpy as np
from PIL import Image


def sample_holds(ends, transitions, bridges, movies, at):
    samples = {}
    for i, end in enumerate(ends):
        if bridges[i] or movies[i]:
            continue
        start = (ends[i - 1] if i else 0) + (transitions[i].duration_ms or 0) / 1000
        samples[i + 1] = sorted({at(start + f * (end - start)) for f in (.4, .67, .85)}) if end > start else []
    return samples


def _thumbnail(image):
    return np.asarray(image.convert("RGB").resize((144, 81), Image.Resampling.BOX), dtype=np.float32)


def compare_poses(png_files, samples, frames):
    """Ignore small codec shifts. Compare errors to the reference's own contrast."""
    matched, unmatched, scores = [], [], []
    previous = -1
    for page, indices in samples.items():
        with Image.open(Path(png_files[page - 1])) as image:
            ref = _thumbnail(image)
        contrast = float(np.sqrt(np.mean((ref - ref.mean(axis=(0, 1))) ** 2)))
        best, index = float("inf"), None
        for j in indices:
            if j <= previous:
                continue
            actual = _thumbnail(Image.fromarray(frames[j]))
            diff = np.maximum(0, abs(actual - ref) - 5)
            error = float(np.sqrt(np.mean(diff ** 2))) / max(7, contrast)
            if error < best:
                best, index = error, j
        scores.append({"slide": page, "frame": index, "error": round(best, 4) if index is not None else None})
        if best <= .36:
            matched.append(page)
            previous = index
        else:
            unmatched.append(page)
    return {"matched": matched, "unmatched": unmatched, "samples": scores}


def visible_area(frame):
    """Approximate foreground area on a uniform stage relative to its corner colors."""
    a = frame.astype(np.float32)
    corners = np.stack([a[:4, :4], a[:4, -4:], a[-4:, :4], a[-4:, -4:]])
    bg = np.median(corners, axis=(0, 1, 2))
    return float(np.mean(np.max(abs(a - bg), axis=2) > 30))
