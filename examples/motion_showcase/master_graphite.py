"""Conform a silent 1080p Graphite PowerPoint recording with the original 60 fps shot."""

import argparse
import json
import subprocess
from fractions import Fraction
from pathlib import Path

import numpy as np


def samples(path):
    info = json.loads(subprocess.check_output(["ffprobe", "-v", "error", "-show_streams", "-of", "json", str(path)]))[
        "streams"
    ]
    stream = info[0]
    if (stream["width"], stream["height"]) != (1920, 1080) or any(s["codec_type"] == "audio" for s in info):
        raise ValueError("Expected silent 1080p footage")
    data = subprocess.check_output(
        [
            "ffmpeg",
            "-v",
            "error",
            "-i",
            str(path),
            "-vf",
            "scale=96:54,format=gray",
            "-fps_mode",
            "passthrough",
            "-f",
            "rawvideo",
            "-",
        ]
    )
    frames = np.frombuffer(data, np.uint8).reshape(-1, 96 * 54).astype(np.float32)
    return float(Fraction(stream["r_frame_rate"])), frames


def locate(office, arc, rate):
    """Match the entry and confirm the scene halfway through and at the cut."""
    if not 59.9 <= rate <= 63 or len(arc) != 240:
        raise ValueError("Use the 60 fps export and the original 240-frame shot")

    def standard(data):
        return (data - data.mean(1, keepdims=True)) / data.std(1, keepdims=True).clip(min=1)

    native, original = standard(office), standard(arc)
    hits = np.flatnonzero(np.mean(abs(native - original[0]), axis=1) < 0.08)
    if not hits.size:
        raise ValueError("Missing macro entry")
    first = int(hits[0])
    end = first + round(4 * rate)
    if not first or end >= len(native):
        raise ValueError("Incomplete export")
    for index in (60, 120, 180, 239):
        frame = native[first + round(index * rate / 60)]
        errors = abs(original[max(0, index - 6) : index + 7] - frame).mean(1)
        if errors.min() > 0.10:
            raise ValueError("Unexpected shot content")
    return first, end


def master(source, target, arc=None):
    arc = arc or Path(__file__).resolve().parents[2] / "assets/graphite/arc.mp4"
    if target.resolve() in (source.resolve(), arc.resolve()):
        raise ValueError("Choose a separate output file")
    rate, native = samples(source)
    fps, original = samples(arc)
    if fps != 60:
        raise ValueError("Expected a 60 fps insert")
    first, end = locate(native, original, rate)
    # Use integer timebase ticks so no native motion frame gets interpolated.
    clock = "setparams=range=limited:colorspace=bt709:color_primaries=bt709:color_trc=bt709,settb=1/60,setpts=N"
    filters = (
        f"[0:v]trim=end_frame={first},{clock}[a];"
        f"[1:v]{clock}[b];[0:v]trim=start_frame={end},{clock}[c];"
        "[a][b][c]concat=n=3:v=1:a=0,settb=1/60,setpts=N[out]"
    )
    subprocess.run(
        [
            "ffmpeg",
            "-v",
            "error",
            "-y",
            "-i",
            str(source),
            "-i",
            str(arc),
            "-filter_complex",
            filters,
            "-map",
            "[out]",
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
            "-movflags",
            "+faststart",
            str(target),
        ],
        check=True,
    )
    fps, result = samples(target)
    if fps != 60 or len(result) != first + 240 + len(native) - end:
        raise ValueError("Unexpected output duration")
    shot = result[first : first + 240]
    error = abs(shot - original).mean(1)
    if error.max() > 2 or np.any(np.all(np.diff(shot, axis=0) == 0, axis=1)):
        raise ValueError("Insert failed decoded frame comparison")
    print(
        f"Replaced [{first}, {end}) with 240 frames. {len(result)} frames at 60 fps. "
        f"Peak mean luma error {error.max():.3f} / 255."
    )


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("target", type=Path)
    parser.add_argument("--insert", type=Path, help="Original silent 4-second 1080p60 shot")
    args = parser.parse_args()
    master(args.source, args.target, args.insert)
