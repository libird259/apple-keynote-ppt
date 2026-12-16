"""Restore one 60 fps studio insert in a PowerPoint export, preserving the presentation clock."""

from __future__ import annotations

import json
import subprocess
from fractions import Fraction
from pathlib import Path
from tempfile import TemporaryDirectory

import numpy as np

CLOCK = "fps=60:start_time=0:round=near"


def _streams(path):
    return json.loads(subprocess.check_output(["ffprobe", "-v", "error", "-show_streams", "-of", "json", str(path)]))[
        "streams"
    ]


def samples(path, *, conform=False):
    """Read a small luma trace. Resample Office PTS only, never interpolate the Blender source."""
    streams = _streams(path)
    video = next(s for s in streams if s["codec_type"] == "video")
    if (video["width"], video["height"]) != (1920, 1080):
        raise ValueError("Expected 1920×1080 footage")
    spec = (CLOCK + "," if conform else "") + "scale=96:54,format=gray"
    data = subprocess.check_output(
        [
            "ffmpeg",
            "-nostdin",
            "-v",
            "error",
            "-i",
            str(path),
            "-map",
            "0:v:0",
            "-an",
            "-vf",
            spec,
            "-fps_mode",
            "passthrough",
            "-f",
            "rawvideo",
            "-",
        ]
    )
    frames = np.frombuffer(data, np.uint8).reshape(-1, 96 * 54).astype(np.float32)
    return (60 if conform else float(Fraction(video["r_frame_rate"]))), frames


def locate(office, arc, rate):
    """Return [first, end). Rank moving interior poses instead of taking the first poster match."""
    if not 59.9 <= rate <= 63 or len(arc) < 12:
        raise ValueError("Use a 60 fps presentation and at least 12 source frames")

    def standard(data):
        return (data - data.mean(1, keepdims=True)) / data.std(1, keepdims=True).clip(min=1)

    raw, ref = standard(office), standard(arc)
    if abs(ref[1:] - ref[0]).mean() < 0.012:
        raise ValueError("The insert has no distinctive movement")
    size = round(len(ref) * rate / 60)
    offsets = np.unique(np.linspace(0, len(ref) - 1, min(33, len(ref))).round().astype(int))
    steps = np.rint(offsets * rate / 60).astype(int)
    hits = np.flatnonzero(abs(raw[:, ::4] - ref[0, ::4]).mean(1) < 0.11)
    hits = hits[(hits > 0) & (hits + size < len(raw))]
    if not hits.size:
        raise ValueError("No complete studio shot found")
    scores = np.zeros(len(hits))
    for k, step in zip(offsets, steps):
        scores += abs(raw[hits + step, ::5] - ref[k, ::5]).mean(1)
    valid = []
    for ix in scores.argsort():
        start = int(hits[ix])
        if valid and abs(start - valid[0]) <= 6:
            continue
        if scores[ix] / len(offsets) > 0.32:
            break
        # A small cadence error is permitted. Each anchor still needs a nearby matching source pose.
        for k, step in zip(offsets, steps):
            region = ref[max(0, k - 5) : k + 6]
            if abs(region - raw[start + step]).mean(1).min() > 0.135:
                break
        else:
            valid.append(start)
            if len(valid) > 1:
                raise ValueError("Ambiguous studio shot, multiple plausible insert locations")
    if not valid:
        raise ValueError("Unexpected shot content")
    return valid[0], valid[0] + size


def master(source, target, arc=None):
    source, target = Path(source).resolve(), Path(target).resolve()
    arc = Path(arc or Path(__file__).resolve().parents[1] / "assets/graphite/arc.mp4").resolve()
    if target in (source, arc):
        raise ValueError("Choose a separate output file")
    streams = _streams(source)
    sound = [s for s in streams if s["codec_type"] == "audio"]
    if any(s["codec_type"] == "audio" for s in _streams(arc)):
        raise ValueError("Use a silent insert. Audio belongs to the presentation.")
    fps, original = samples(arc)
    if fps != 60:
        raise ValueError("Expected a 60 fps insert")
    rate, native = samples(source, conform=True)
    first, end = locate(native, original, rate)
    clock = "setparams=range=limited:colorspace=bt709:color_primaries=bt709:color_trc=bt709,settb=1/60,setpts=N"
    graph = (
        f"[0:v:0]{CLOCK},split=2[left][right];[left]trim=end_frame={first},{clock}[a];"
        f"[1:v:0]{clock}[b];[right]trim=start_frame={end},{clock}[c];"
        "[a][b][c]concat=n=3:v=1:a=0,settb=1/60,setpts=N[out]"
    )
    target.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=target.parent) as tmp:
        candidate = Path(tmp) / "checked.mp4"
        subprocess.run(
            [
                "ffmpeg",
                "-v",
                "error",
                "-nostdin",
                "-i",
                str(source),
                "-i",
                str(arc),
                "-filter_complex",
                graph,
                "-map",
                "[out]",
                "-map",
                "0:a?",
                "-c:a",
                "copy",
                "-r",
                "60",
                "-c:v",
                "libx264",
                "-preset",
                "fast",
                "-crf",
                "15",
                "-pix_fmt",
                "yuv420p",
                "-colorspace",
                "bt709",
                "-color_trc",
                "bt709",
                "-color_primaries",
                "bt709",
                "-movflags",
                "+faststart",
                str(candidate),
            ],
            check=True,
        )
        fps, result = samples(candidate)
        if fps != 60 or len(result) != len(native):
            raise ValueError("Unexpected output duration")
        audio = [s for s in _streams(candidate) if s["codec_type"] == "audio"]
        if len(audio) != len(sound) or any(
            x["codec_name"] != y["codec_name"]
            or any(abs(float(x.get(field, 0)) - float(y.get(field, 0))) > 0.03 for field in ("start_time", "duration"))
            for x, y in zip(sound, audio)
        ):
            raise ValueError("Audio streams changed")
        shot = result[first:end]
        error = abs(shot - original).mean(1)
        if error.max() > 2 or np.any(np.all(np.diff(shot, axis=0) == 0, axis=1)):
            raise ValueError("Insert failed decoded frame comparison")
        candidate.replace(target)
    return {
        "first": first,
        "end": end,
        "frames": len(result),
        "fps": 60,
        "audio_streams": len(audio),
        "max_luma_error": round(float(error.max()), 4),
    }
