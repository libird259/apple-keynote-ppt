"""STRATA KINETIC. Unified 3D spatial UI stage, choreography, and native PowerPoint 3D Morph."""

from __future__ import annotations

import argparse
import json
import math
from pathlib import Path

import numpy as np
from PIL import Image

from .deck_builder import DeckBuilder
from .exceptions import InvalidParameterError
from .product_stage import insert_studio_clip
from .strata_native import build_native_3d_deck, write_strata_meta
from .strata_stage import (
    SpatialStage,
    inverse_map,  # noqa: F401
)
from .strata_stage import ease_quintic as ease
from .strata_stage import studio_backdrop as studio  # noqa: F401


def pose(t):
    """Continuous camera orbit. Lift and camera movement overlap but settle independently."""
    lift = ease((t - 0.04) / 0.28) * (1 - ease((t - 0.70) / 0.26))
    yaw = -36 * ease((t - 0.015) / 0.34) + 66 * ease((t - 0.31) / 0.46) - 30 * ease((t - 0.76) / 0.23)
    pitch = 16 * ease((t - 0.05) / 0.30) - 7 * ease((t - 0.34) / 0.4) - 9 * ease((t - 0.76) / 0.215)
    zoom = (
        1
        - 0.32 * ease(t / 0.29)
        + 0.062 * ease((t - 0.34) / 0.22)
        - 0.062 * ease((t - 0.56) / 0.21)
        + 0.32 * ease((t - 0.76) / 0.24)
    )
    return lift, math.radians(yaw), math.radians(pitch), zoom


def project(box, z, cam, shift=(0, 0)):
    """Pinhole camera in design units. Positive z points toward the viewer."""
    lift, yaw, pitch, zoom = cam
    left, t, w, h = box
    pts = np.array([[left, t], [left + w, t], [left + w, t + h], [left, t + h]], float)
    x, y = pts.T
    x = x - 800 + shift[0]
    y = y - 450 + shift[1]
    cy, sy = math.cos(yaw), math.sin(yaw)
    cp, sp = math.cos(pitch), math.sin(pitch)
    u = cy * x + sy * z
    v = cp * y - sp * (-sy * x + cy * z)
    depth = sp * y + cp * (-sy * x + cy * z)
    k = zoom * 2350 / (2350 - depth)
    return np.column_stack(
        (800 + u * k + 70 * math.sin(yaw) * lift, 450 + v * k + (15 + 45 * abs(math.sin(yaw))) * lift)
    )


class Stage(SpatialStage):
    """Backward-compatible STRATA stage backed by unified SpatialStage + native 3D Morph."""

    def __init__(
        self,
        image,
        layers,
        width=1920,
        *,
        surface_style="matte_surface",
        lighting=True,
        choreography="spatial_explode",
        frame_provider=None,
    ):
        super().__init__(
            image,
            layers,
            width=width,
            surface_style=surface_style,
            lighting=lighting,
            choreography=choreography,
            frame_provider=frame_provider,
        )

    def planes(self, t):
        """Yield rendered layer tuples `(idx, origin, slab, blur, drop)` for time `t`."""
        from .strata_stage import DESIGN_H, DESIGN_W, choreography_state

        cam, lifts, focus_idx, interaction = choreography_state(t, self.choreography, self.specs)
        base_padded, layer_paddeds = self._source_slices(t, interaction)
        items = []
        b_depth, b_orig, b_slab, b_blur, b_drop, b_z = self._render_slab(
            base_padded,
            self.size,
            (0.0, 0.0, DESIGN_W, DESIGN_H),
            0.0,
            (0.0, 0.0),
            cam,
            0.0,
            is_base=True,
            surface=self.surface_style,
            focus_gain=interaction["focus_dim"] if focus_idx is not None else 1.0,
            t=t,
            idx=0,
        )
        items.append((b_z, 0, b_orig, b_slab, b_blur, b_drop))
        for row, padded, lf in zip(self.layers, layer_paddeds, lifts):
            spec = row["spec"]
            z = spec.height * lf
            shift = (spec.offset[0] * lf, spec.offset[1] * lf)
            depth, orig, slab, blur, drop, z_val = self._render_slab(
                padded,
                row["tile"].size,
                row["box"],
                z,
                shift,
                cam,
                lf,
                is_base=False,
                surface=spec.surface if self.surface_style == "matte_surface" else self.surface_style,
                focus_gain=1.0,
                t=t,
                idx=row["idx"],
            )
            items.append((z_val, row["idx"], orig, slab, blur, drop))
        items.sort(key=lambda item: (item[0], item[1]))
        for _, idx, orig, slab, blur, drop in items:
            yield (idx, orig, slab, blur, drop)

    def live(
        self,
        path,
        *,
        mode: str = "native_3d",
        choreography: str | None = None,
        duration_ms: int = 1050,
        single_panel: bool = False,
    ):
        """Generate ghost-free live PowerPoint deck (native_3d Morph, native_glb, or video_bridge)."""
        return build_native_3d_deck(
            self,
            path,
            mode=mode,
            choreography=choreography or self.choreography,
            duration_ms=duration_ms,
            single_panel=single_panel,
        )


def build(
    manifest,
    out_dir,
    *,
    preview=False,
    live_mode=None,
    choreography=None,
    surface_style=None,
    lighting=None,
):
    manifest = Path(manifest)
    settings = json.loads(manifest.read_text(encoding="utf8"))
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    eff_choreo = settings.get("choreography", "spatial_explode") if choreography is None else choreography
    eff_surface = settings.get("surface_style", "matte_surface") if surface_style is None else surface_style
    eff_lighting = settings.get("lighting", True) if lighting is None else lighting
    eff_live_mode = settings.get("live_mode", "native_3d") if live_mode is None else live_mode
    with Image.open(manifest.parent / settings["image"]) as img:
        stage = Stage(
            img,
            settings["layers"],
            width=960 if preview else 1920,
            surface_style=eff_surface,
            lighting=eff_lighting,
            choreography=eff_choreo,
        )
    duration = settings.get("duration_sec", 8)
    if not 4 <= duration <= 30:
        raise InvalidParameterError("Choose a duration between 4 and 30 seconds")
    for i, t in enumerate((0.26, 0.50, 0.72)):
        stage.composite(t).save(out / f"pose-{i + 1}.png")
    if preview:
        return
    import av

    movie = out / "strata.mp4"
    poster = out / "cover.png"
    stage.composite(0.0).save(poster)
    live_meta = stage.live(out / "strata-live.pptx", mode=eff_live_mode, choreography=eff_choreo)
    count = round(duration * 60)
    with av.open(str(movie), "w") as container:
        stream = container.add_stream("libx264", rate=60)
        stream.width, stream.height = stage.size
        stream.pix_fmt = "yuv420p"
        stream.options = {"crf": "15", "preset": "veryfast", "threads": "6"}
        for i in range(count):
            frame = av.VideoFrame.from_image(stage.composite(i / (count - 1)))
            frame.pts = i
            container.mux(stream.encode(frame))
        container.mux(stream.encode())
    with av.open(str(movie)) as reader:
        decoded = 0
        for frame in reader.decode(video=0):
            if abs(frame.time - decoded / 60) > 0.0084:
                raise RuntimeError("Invalid camera timestamp")
            decoded += 1
        if decoded != count:
            raise RuntimeError("Missing camera frames")
    deck = DeckBuilder("STRATA")
    insert_studio_clip(deck, movie, poster, milliseconds=round(count * 1000 / 60))
    write_strata_meta(deck.prs, render_mode="continuous_video", choreography=eff_choreo)
    deck.save(out / "strata.pptx")
    (out / "strata_meta.json").write_text(
        json.dumps(
            {
                "live": live_meta,
                "video": {"fps": 60, "frames": decoded, "duration_sec": duration},
                "registration": stage.verify_zero_depth_registration(),
            },
            indent=2,
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("manifest")
    parser.add_argument("--out-dir", default="build/strata")
    parser.add_argument("--preview", action="store_true")
    parser.add_argument("--live-mode", default=None, choices=("auto", "native_3d", "native_glb", "video_bridge"))
    parser.add_argument("--choreography", default=None, choices=("pure_rotation", "spatial_explode", "keynote_showcase"))
    parser.add_argument("--surface-style", default=None, choices=("matte_surface", "layered_glass", "minimal"))
    parser.add_argument("--no-lighting", action="store_true")
    ns = parser.parse_args()
    build(
        ns.manifest,
        ns.out_dir,
        preview=ns.preview,
        live_mode=ns.live_mode,
        choreography=ns.choreography,
        surface_style=ns.surface_style,
        lighting=False if ns.no_lighting else None,
    )
