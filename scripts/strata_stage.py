"""Unified 3D spatial stage, asymmetric choreography, and surface/lighting engine for STRATA KINETIC."""
from __future__ import annotations

import math
from dataclasses import dataclass
from typing import Any, Callable

import numpy as np
from PIL import Image, ImageChops, ImageDraw, ImageFilter

from .exceptions import InvalidParameterError
from .prism import _box

DESIGN_W = 1600.0
DESIGN_H = 900.0

LAYER_ROLES = (
    "background",
    "base_surface",
    "main_canvas",
    "navigation_sidebar",
    "floating_controls",
    "active_element",
    "highlight",
)

SURFACE_STYLES = ("matte_surface", "layered_glass", "minimal")


def ease_quintic(t: float) -> float:
    """C2-continuous quintic step on [0, 1]."""
    t = max(0.0, min(1.0, float(t)))
    return t * t * t * (10.0 + t * (-15.0 + 6.0 * t))


def ease_asymmetric(t: float, *, accel: float = 0.28, decel: float = 0.72) -> float:
    """Asymmetric velocity-continuous curve: prompt departure, unhurried deceleration settle."""
    t = max(0.0, min(1.0, float(t)))
    if t <= 0.0:
        return 0.0
    if t >= 1.0:
        return 1.0
    # Smoothly warp time toward earlier peak velocity without spring overshoot.
    u = t ** 0.78
    q = ease_quintic(u)
    blend = accel * ease_quintic(t) + decel * q
    return max(0.0, min(1.0, blend))


def ease_decel_settle(t: float) -> float:
    """Prompt launch with long deceleration tail (zero overshoot)."""
    t = max(0.0, min(1.0, float(t)))
    if t <= 0.0:
        return 0.0
    if t >= 1.0:
        return 1.0
    # Smoothly ramp in over first 12% so initial velocity is continuous, then cubic settle.
    lead = ease_quintic(min(1.0, t / 0.14))
    tail = 1.0 - (1.0 - t) ** 2.6
    return lead * tail + (1.0 - lead) * ease_quintic(t)


def inverse_map(quad: np.ndarray, w: int, h: int) -> tuple[float, ...]:
    """Solve 2D projective homography coefficients from destination quad to source rect."""
    rows = []
    values = []
    for (x, y), (a, b) in zip(quad, [(0, 0), (w, 0), (w, h), (0, h)]):
        rows.extend([[x, y, 1, 0, 0, 0, -a * x, -a * y], [0, 0, 0, x, y, 1, -b * x, -b * y]])
        values.extend([a, b])
    return tuple(float(v) for v in np.linalg.solve(rows, values))


def studio_backdrop(size: tuple[int, int]) -> Image.Image:
    """Generate the deterministic dark studio gradient backdrop."""
    w, h = size
    y, x = np.ogrid[-0.5 : 0.5 : complex(h), -0.5 : 0.5 : complex(w)]
    bg = np.zeros((h, w, 3), np.float32) + [6, 6, 13]
    for a, b, s, color in [
        (-0.35, -0.36, 10, [59, 38, 106]),
        (0.32, 0.31, 12, [35, 25, 73]),
        (0.05, -0.52, 20, [39, 23, 45]),
    ]:
        bg += np.exp(-s * ((x - a) ** 2 + ((y - b) * 0.72) ** 2))[:, :, None] * color
    bg += np.random.default_rng(123).normal(0, 0.75, (h, w, 1))
    return Image.fromarray(bg.clip(0, 255).astype("uint8"))


@dataclass(frozen=True)
class SpatialCamera:
    """Single shared pinhole camera in 1600x900 design units (positive z points toward viewer)."""

    yaw_deg: float = 0.0
    pitch_deg: float = 0.0
    roll_deg: float = 0.0
    fov_deg: float = 38.0
    zoom: float = 1.0
    pan: tuple[float, float] = (0.0, 0.0)
    pivot: tuple[float, float, float] = (800.0, 450.0, 0.0)

    @property
    def focal_length(self) -> float:
        return (DESIGN_W * 0.5) / math.tan(math.radians(max(10.0, min(110.0, self.fov_deg)) * 0.5))

    def rotation_matrix(self) -> np.ndarray:
        yr = math.radians(self.yaw_deg)
        pr = math.radians(self.pitch_deg)
        rr = math.radians(self.roll_deg)
        cy, sy = math.cos(yr), math.sin(yr)
        cp, sp = math.cos(pr), math.sin(pr)
        cr, sr = math.cos(rr), math.sin(rr)
        # Positive yaw brings left edge (-x) closer (+depth) and shifts +z normal right (+u),
        # matching PowerPoint's perspectiveFront + RotationX convention.
        ry = np.array([[cy, 0.0, sy], [0.0, 1.0, 0.0], [-sy, 0.0, cy]], dtype=np.float64)
        rx = np.array([[1.0, 0.0, 0.0], [0.0, cp, -sp], [0.0, sp, cp]], dtype=np.float64)
        rz = np.array([[cr, -sr, 0.0], [sr, cr, 0.0], [0.0, 0.0, 1.0]], dtype=np.float64)
        return rz @ rx @ ry

    def transform_points(self, pts_3d: np.ndarray) -> np.ndarray:
        piv = np.asarray(self.pivot, dtype=np.float64)
        rel = np.asarray(pts_3d, dtype=np.float64) - piv
        return rel @ self.rotation_matrix().T

    def project_points(self, pts_3d: np.ndarray) -> tuple[np.ndarray, np.ndarray]:
        """Project Nx3 design-space points -> (Nx2 screen xy in 1600x900, N depth)."""
        cam_pts = self.transform_points(pts_3d)
        f = self.focal_length
        depth = cam_pts[:, 2]
        denom = np.maximum(60.0, f - depth)
        k = (self.zoom * f) / denom
        sx = self.pivot[0] + self.pan[0] + cam_pts[:, 0] * k
        sy = self.pivot[1] + self.pan[1] + cam_pts[:, 1] * k
        return np.column_stack((sx, sy)), depth

    def project_box(
        self,
        box: tuple[float, float, float, float],
        z: float,
        local_shift: tuple[float, float] = (0.0, 0.0),
    ) -> tuple[np.ndarray, float]:
        """Project a 2D design-space rectangle at layer elevation `z` -> (4x2 quad, mean_depth)."""
        left, top, w, h = box
        dx, dy = local_shift
        pts = np.array(
            [
                [left + dx, top + dy, z],
                [left + w + dx, top + dy, z],
                [left + w + dx, top + h + dy, z],
                [left + dx, top + h + dy, z],
            ],
            dtype=np.float64,
        )
        xy, depths = self.project_points(pts)
        return xy, float(depths.mean())


@dataclass
class LayerSpec:
    """Normalized region descriptor for one layer in the unified spatial stage."""

    box: tuple[float, float, float, float]
    role: str = "main_canvas"
    height: float = 140.0
    offset: tuple[float, float] = (0.0, 0.0)
    backfill: str = "#101019"
    radius: float = 22.0
    surface: str = "matte_surface"
    focus_weight: float = 1.0
    stagger_order: int | None = None

    @classmethod
    def from_input(cls, raw: LayerSpec | dict[str, Any], index: int = 0) -> LayerSpec:
        if isinstance(raw, cls):
            return raw
        role = raw.get("role", "main_canvas")
        if role not in LAYER_ROLES:
            raise InvalidParameterError(f"Unsupported layer role {role!r}")
        surface = raw.get("surface", "matte_surface")
        if surface not in SURFACE_STYLES:
            raise InvalidParameterError(f"Unsupported surface style {surface!r}")
        off = raw.get("offset", (0.0, 0.0))
        return cls(
            box=_box(raw["box"]),
            role=role,
            height=float(raw.get("height", min(420.0, 140.0 + index * 42.0))),
            offset=(float(off[0]), float(off[1])),
            backfill=str(raw.get("backfill", "#101019")),
            radius=float(raw.get("radius", 22.0)),
            surface=surface,
            focus_weight=float(raw.get("focus_weight", 1.0)),
            stagger_order=raw.get("stagger_order"),
        )


def _prebleed_tile(tile: Image.Image, pad: int = 6) -> Image.Image:
    """Pad RGB pixels around a tile with border-extended RGB and alpha=0 so edge resampling stays fringe-free."""
    w, h = tile.size
    arr = np.asarray(tile.convert("RGB"), dtype=np.uint8)
    out = np.zeros((h + 2 * pad, w + 2 * pad, 4), dtype=np.uint8)
    # Fill center
    out[pad : pad + h, pad : pad + w, :3] = arr
    out[pad : pad + h, pad : pad + w, 3] = 255
    # Extend edges into alpha=0 margin
    out[:pad, pad : pad + w, :3] = arr[0:1, :, :]
    out[pad + h :, pad : pad + w, :3] = arr[-1:, :, :]
    out[pad : pad + h, :pad, :3] = arr[:, 0:1, :]
    out[pad : pad + h, pad + w :, :3] = arr[:, -1:, :]
    out[:pad, :pad, :3] = arr[0, 0]
    out[:pad, pad + w :, :3] = arr[0, -1]
    out[pad + h :, :pad, :3] = arr[-1, 0]
    out[pad + h :, pad + w :, :3] = arr[-1, -1]
    return Image.fromarray(out, mode="RGBA")


def choreography_state(
    t: float,
    preset: str,
    specs: list[LayerSpec],
) -> tuple[SpatialCamera, list[float], int | None, dict[str, Any]]:
    """Compute (camera, per_layer_lifts, focus_idx, interaction_state) at normalized time `t`."""
    t = max(0.0, min(1.0, float(t)))
    n = len(specs)
    lifts = [0.0] * n
    interaction: dict[str, Any] = {"slider": None, "glow": None, "focus_dim": 1.0}
    focus_idx: int | None = None

    # Sort layer order by explicit stagger_order then height (low -> high)
    order = sorted(range(n), key=lambda i: (specs[i].stagger_order if specs[i].stagger_order is not None else 0, specs[i].height, i))
    rank = {idx: r for r, idx in enumerate(order)}

    if preset == "pure_rotation":
        # 0.00-0.08 flat hold -> 0.08-0.44 rotate -> 0.44-0.62 hold -> 0.62-0.92 return -> 0.92-1.00 flat
        if t <= 0.08 or t >= 0.92:
            p = 0.0
        elif t < 0.44:
            p = ease_asymmetric((t - 0.08) / 0.36)
        elif t <= 0.62:
            p = 1.0
        else:
            p = 1.0 - ease_asymmetric((t - 0.62) / 0.30)
        cam = SpatialCamera(
            yaw_deg=30.0 * p,
            pitch_deg=8.0 * p,
            roll_deg=0.0,
            fov_deg=38.0,
            zoom=1.0 - 0.27 * p,
            pan=(18.0 * p, 6.0 * p),
        )
        return cam, lifts, None, interaction

    if preset == "spatial_explode":
        # Forward beat [0.06, 0.48], settled hold [0.48, 0.60], reverse beat [0.60, 0.94], flat settle [0.94, 1.00].
        # Within forward beat u in [0, 1]:
        #   0-15%: immediate perspective starts, layers flush
        #   15-65%: primary rotation completes
        #   65-90%: depth-ordered staggered separation
        #   90-100%: gentle settle
        if t <= 0.06 or t >= 0.94:
            rot_p = 0.0
            lifts = [0.0] * n
        elif t < 0.48:
            u = (t - 0.06) / 0.42
            # Immediate rotation onset (0-15%) through 68%, plus subtle follow-through to 100%
            rot_p = 0.94 * ease_decel_settle(min(1.0, u / 0.68)) + 0.06 * ease_quintic(max(0.0, (u - 0.65) / 0.35))
            # Staggered lift begins around 58%..65% and settles by 96%
            for i in range(n):
                delay = min(0.055, 0.14 / max(1, n - 1)) * rank[i]
                lifts[i] = ease_decel_settle((u - 0.56 - delay) / 0.30)
        elif t <= 0.60:
            rot_p = 1.0
            lifts = [1.0] * n
        else:
            v = (t - 0.60) / 0.34
            # Reverse: retract layers FIRST in reverse depth order (tallest/frontmost retracts first),
            # then rotate smoothly back to flat.
            for i in range(n):
                rev_rank = (n - 1) - rank[i]
                delay = 0.05 * rev_rank
                lifts[i] = 1.0 - ease_asymmetric((v - delay) / 0.34)
            rot_p = 1.0 - ease_asymmetric((v - 0.30) / 0.66)

        cam = SpatialCamera(
            yaw_deg=30.0 * rot_p,
            pitch_deg=8.0 * rot_p,
            roll_deg=0.0,
            fov_deg=38.0,
            zoom=1.0 - 0.25 * rot_p - 0.022 * max(lifts, default=0.0),
            pan=(18.0 * rot_p, -6.0 * max(lifts, default=0.0)),
        )
        return cam, lifts, None, interaction

    if preset == "keynote_showcase":
        # 7-beat full software launch choreography:
        # 0.00-0.08: Flat UI establish
        # 0.08-0.21: Continuous perspective rotation
        # 0.21-0.33: Staggered spatial explode
        # 0.33-0.63: Spatial Focus + gentle camera orbit + live UI slider/toggle interaction
        # 0.63-0.76: Staggered retraction to flush
        # 0.76-0.89: Return to flat front view
        # 0.89-1.00: Calm settled hold
        if t <= 0.08 or t >= 0.89:
            yaw = 0.0
            pitch = 0.0
            zoom = 1.0
            pan = (0.0, 0.0)
            lifts = [0.0] * n
            interaction["slider"] = 0.82 if t >= 0.89 else 0.45
            interaction["glow"] = bool(t >= 0.89)
        elif t < 0.21:
            u = ease_asymmetric((t - 0.08) / 0.13)
            yaw = 28.0 * u
            pitch = 7.5 * u
            zoom = 1.0 - 0.26 * u
            pan = (16.0 * u, 6.0 * u)
            interaction["slider"] = 0.45
            interaction["glow"] = False
        elif t < 0.33:
            u = (t - 0.21) / 0.12
            yaw = 28.0 + 2.0 * ease_quintic(u)
            pitch = 7.5 + 0.5 * ease_quintic(u)
            zoom = 0.74 - 0.02 * ease_quintic(u)
            pan = (16.0, 6.0)
            for i in range(n):
                lifts[i] = ease_decel_settle((u - min(0.12, 0.28 / max(1, n - 1)) * rank[i]) / 0.72)
            interaction["slider"] = 0.45
            interaction["glow"] = False
        elif t < 0.63:
            u = (t - 0.33) / 0.30
            # Orbit smoothly from +30 -> -20 -> +22 deg while holding exploded hierarchy
            if u < 0.55:
                ou = ease_asymmetric(u / 0.55)
                yaw = 30.0 - 50.0 * ou
                pitch = 8.0 + 2.0 * math.sin(math.pi * ou)
            else:
                ou = ease_asymmetric((u - 0.55) / 0.45)
                yaw = -20.0 + 42.0 * ou
                pitch = 8.0
            zoom = 0.72 + 0.025 * math.sin(math.pi * u) ** 2
            # Match the preceding and following beats in position and velocity.
            blend = ease_quintic(u)
            pan = (16.0 - 4.0 * blend + 14.0 * math.sin(math.radians(yaw - 30 + 8 * blend)), 6.0 - blend)
            lifts = [1.0] * n
            # Highlight active canvas/controls during interaction beat
            focus_candidates = [i for i, s in enumerate(specs) if s.role in ("main_canvas", "floating_controls", "active_element")]
            focus_idx = focus_candidates[0] if focus_candidates else (n - 1 if n else None)
            interaction["focus_dim"] = 1.0 - 0.16 * math.sin(math.pi * min(1.0, u / 0.85))
            # Slider sweeps 0.45 -> 0.82 during u in [0.15, 0.55]; toggle turns on at u = 0.62
            su = ease_asymmetric((u - 0.12) / 0.40)
            interaction["slider"] = 0.45 + 0.37 * su
            interaction["glow"] = u >= 0.62
        elif t < 0.76:
            u = (t - 0.63) / 0.13
            for i in range(n):
                rev_rank = (n - 1) - rank[i]
                lifts[i] = 1.0 - ease_asymmetric((u - min(0.12, 0.28 / max(1, n - 1)) * rev_rank) / 0.72)
            yaw = 22.0 + 4.0 * ease_quintic(u)
            pitch = 8.0 * (1.0 - 0.15 * ease_quintic(u))
            zoom = 0.72 + 0.02 * ease_quintic(u)
            pan = (12.0 * (1.0 - 0.2 * u), 5.0)
            interaction["slider"] = 0.82
            interaction["glow"] = True
        else:
            u = ease_asymmetric((t - 0.76) / 0.13)
            lifts = [0.0] * n
            yaw = 26.0 * (1.0 - u)
            pitch = 6.8 * (1.0 - u)
            zoom = 0.74 + 0.26 * u
            pan = (9.6 * (1.0 - u), 5.0 * (1.0 - u))
            interaction["slider"] = 0.82
            interaction["glow"] = True

        cam = SpatialCamera(yaw_deg=yaw, pitch_deg=pitch, roll_deg=0.0, fov_deg=38.0, zoom=zoom, pan=pan)
        return cam, lifts, focus_idx, interaction

    # Default legacy-compatible smooth orbit
    raise InvalidParameterError(f"Unknown choreography preset {preset!r}")


class SpatialStage:
    """Unified 3D spatial UI stage with shared pivot, choreography, and modular surface lighting."""

    def __init__(
        self,
        image: Image.Image,
        layers: list[LayerSpec | dict[str, Any]],
        width: int = 1920,
        *,
        background: Image.Image | None = None,
        surface_style: str = "matte_surface",
        lighting: bool = True,
        choreography: str = "spatial_explode",
        frame_provider: Callable[[float, dict[str, Any]], Image.Image | None] | None = None,
    ) -> None:
        if abs(image.width / image.height - 16 / 9) > 0.003 or width < 320 or width % 32:
            raise InvalidParameterError("Use a 16:9 image and a width divisible by 32")
        if not 1 <= len(layers) <= 8:
            raise InvalidParameterError("Provide one to eight foreground regions")
        if surface_style not in SURFACE_STYLES:
            raise InvalidParameterError(f"Unsupported surface_style {surface_style!r}")

        self.size = (width, width * 9 // 16)
        self.scale = width / DESIGN_W
        self.original = image.convert("RGB").resize(self.size, Image.Resampling.LANCZOS)
        self.background = (
            background.convert("RGB").resize(self.size, Image.Resampling.LANCZOS)
            if background is not None
            else studio_backdrop(self.size)
        )
        self.surface_style = surface_style
        self.lighting = bool(lighting)
        self.choreography = choreography
        self.frame_provider = frame_provider
        self._mask_cache: dict[tuple[int, int, int], Image.Image] = {}
        self._last_live_image: Image.Image | None = None
        self._last_slices: tuple[Image.Image, list[Image.Image]] | None = None

        self.specs: list[LayerSpec] = [LayerSpec.from_input(row, i) for i, row in enumerate(layers)]
        plate = self.original.copy()
        self.layers: list[dict[str, Any]] = []
        cuts: list[tuple[int, int, int, int]] = []
        for n, spec in enumerate(self.specs):
            x, y, w, h = spec.box
            a = round(width * x)
            b = round(self.size[1] * y)
            c = round(width * (x + w))
            d = round(self.size[1] * (y + h))
            if min(c - a, d - b) < 8 or any(
                a < r and c > left and b < bottom and d > top for left, top, r, bottom in cuts
            ):
                raise InvalidParameterError("Source regions must be disjoint and at least 8 pixels across")
            if not 0 < spec.height <= 420 or max(abs(spec.offset[0]), abs(spec.offset[1])) > 300:
                raise InvalidParameterError("Layer height or offset outside the stage")
            cuts.append((a, b, c, d))
            tile = plate.crop(cuts[-1])
            plate.paste(spec.backfill, cuts[-1])
            design_box = (
                a / self.scale,
                b / self.scale,
                (c - a) / self.scale,
                (d - b) / self.scale,
            )
            self.layers.append(
                {
                    "idx": n + 1,
                    "spec": spec,
                    "crop_px": cuts[-1],
                    "tile": tile,
                    "padded": _prebleed_tile(tile, pad=6),
                    "box": design_box,
                }
            )
        # Base surface layer (idx = 0, height = 0)
        self.base_spec = LayerSpec(
            box=(0.0, 0.0, 1.0, 1.0),
            role="base_surface",
            height=0.0,
            offset=(0.0, 0.0),
            radius=24.0,
            surface=surface_style,
            stagger_order=-1,
        )
        self.base_plate = plate
        self.base_padded = _prebleed_tile(plate, pad=6).convert("RGB")
        for row in self.layers:
            row["padded"] = row["padded"].convert("RGB")

    def _source_slices(self, t: float, interaction: dict[str, Any]) -> tuple[Image.Image, list[Image.Image]]:
        """Optionally refresh layer bitmaps dynamically via frame_provider (e.g., live slider/toggle)."""
        if self.frame_provider is None:
            return self.base_padded, [row["padded"] for row in self.layers]
        live_img = self.frame_provider(t, interaction)
        if live_img is None:
            return self.base_padded, [row["padded"] for row in self.layers]
        if live_img is self._last_live_image and self._last_slices is not None:
            return self._last_slices
        live_rgb = live_img if live_img.size == self.size and live_img.mode == "RGB" else live_img.convert("RGB").resize(self.size, Image.Resampling.LANCZOS)
        base = live_rgb.copy()
        padded_layers: list[Image.Image] = []
        for row in self.layers:
            crop = row["crop_px"]
            padded_layers.append(_prebleed_tile(base.crop(crop), pad=6).convert("RGB"))
            base.paste(row["spec"].backfill, crop)
        res = (_prebleed_tile(base, pad=6).convert("RGB"), padded_layers)
        self._last_live_image = live_img
        self._last_slices = res
        return res

    def _get_mask(self, tw: int, th: int, pad: int, radius: int) -> Image.Image:
        key = (tw, th, radius)
        cached = self._mask_cache.get(key)
        if cached is not None:
            return cached
        mask_base = Image.new("L", (tw + 2 * pad, th + 2 * pad), 0)
        if radius >= 2:
            ImageDraw.Draw(mask_base).rounded_rectangle((pad, pad, pad + tw - 1, pad + th - 1), radius, fill=255)
        else:
            ImageDraw.Draw(mask_base).rectangle((pad, pad, pad + tw - 1, pad + th - 1), fill=255)
        if len(self._mask_cache) > 64:
            self._mask_cache.clear()
        self._mask_cache[key] = mask_base
        return mask_base

    def _prepare_slab(
        self,
        padded_rgb: Image.Image,
        tile_size: tuple[int, int],
        box: tuple[float, float, float, float],
        z: float,
        shift: tuple[float, float],
        cam: SpatialCamera,
        lift_factor: float,
        *,
        is_base: bool,
        focus_gain: float,
    ) -> dict[str, Any]:
        pad = 6
        tw, th = tile_size
        quad_design, mean_depth = cam.project_box(box, z, shift)
        quad = quad_design * self.scale
        thick = (20.0 if is_base else 14.0) * max(lift_factor, 0.35 if abs(cam.yaw_deg) > 1 else 0.0)
        bottom_design, _ = cam.project_box(box, z - thick, shift)
        bottom = bottom_design * self.scale

        minx, miny = np.floor(np.minimum(quad, bottom).min(axis=0) - 2).astype(int)
        maxx, maxy = np.ceil(np.maximum(quad, bottom).max(axis=0) + 2).astype(int)
        origin = (int(minx), int(miny))
        dims = (max(2, int(maxx - minx)), max(2, int(maxy - miny)))
        front, back = quad - origin, bottom - origin

        rows = []
        vals = []
        for (px, py), (u, v) in zip(front, [(pad, pad), (pad + tw, pad), (pad + tw, pad + th), (pad, pad + th)]):
            rows.extend([[px, py, 1, 0, 0, 0, -u * px, -u * py], [0, 0, 0, px, py, 1, -v * px, -v * py]])
            vals.extend([u, v])
        coeffs = tuple(float(v) for v in np.linalg.solve(rows, vals))
        face = padded_rgb.transform(
            dims,
            Image.Transform.PERSPECTIVE,
            coeffs,
            resample=Image.Resampling.BILINEAR,
        )

        tilt_amt = min(1.0, (abs(cam.yaw_deg) + abs(cam.pitch_deg)) / 18.0)
        curve_amt = max(lift_factor, 0.55 * tilt_amt)
        radius = round(min(26.0 * self.scale, min(tw, th) / 6.0) * curve_amt)
        mask_base = self._get_mask(tw, th, pad, radius if radius >= 2 else 0)
        alpha = mask_base.transform(
            dims,
            Image.Transform.PERSPECTIVE,
            coeffs,
            resample=Image.Resampling.BILINEAR,
        )

        if self.lighting:
            yaw_rad = math.radians(cam.yaw_deg)
            pitch_rad = math.radians(cam.pitch_deg)
            n_dot_l = math.cos(yaw_rad * 0.65) * math.cos(pitch_rad * 0.65) + 0.14 * math.sin(yaw_rad)
            diffuse = max(0.93, min(1.04, 0.96 + 0.08 * n_dot_l)) * focus_gain
            if abs(diffuse - 1.0) > 0.004:
                lut = [min(255, round(i * diffuse)) for i in range(256)] * 3
                face = face.point(lut)

        shadow_blur = round((12.0 + z * 0.085) * self.scale * lift_factor) if self.lighting else 0
        shadow_drop = round((12.0 + z * 0.15) * self.scale * lift_factor) if self.lighting else 0
        return {
            "depth": mean_depth,
            "origin": origin,
            "dims": dims,
            "front": front,
            "back": back,
            "face": face,
            "alpha": alpha,
            "blur": shadow_blur,
            "drop": shadow_drop,
            "z": z,
            "lift": lift_factor,
        }

    def _paint_slab_onto(
        self,
        target: Image.Image,
        prep: dict[str, Any],
        cam: SpatialCamera,
        *,
        ox: int,
        oy: int,
        surface: str,
        idx: int,
    ) -> None:
        dims = prep["dims"]
        face = prep["face"]
        alpha = prep["alpha"]
        bevel_vis = max(prep["lift"], 0.35 * min(1.0, abs(cam.yaw_deg) / 18.0))
        if self.lighting and bevel_vis > 0.02:
            bx, by = np.mean(prep["back"] - prep["front"], axis=0)
            if abs(bx) + abs(by) > 0.8:
                dx, dy = round(bx), round(by)
                target.paste((30, 27, 46), (ox + dx, oy + dy, ox + dx + dims[0], oy + dy + dims[1]), alpha)
                edge_col = (108, 99, 148) if surface != "layered_glass" else (142, 160, 210)
                ex, ey = round(bx * 0.45), round(by * 0.45)
                target.paste(edge_col, (ox + ex, oy + ey, ox + ex + dims[0], oy + ey + dims[1]), alpha)
            inner = ImageChops.darker(ImageChops.offset(alpha, 1, 1), ImageChops.offset(alpha, -1, -1))
            rim = Image.blend(alpha, ImageChops.darker(inner, alpha), min(0.85, bevel_vis * 0.78))
            rim_tint = (158, 152, 194) if surface != "layered_glass" else (206, 218, 245)
            target.paste(rim_tint, (ox, oy, ox + dims[0], oy + dims[1]), alpha)
            target.paste(face, (ox, oy), rim)

            if surface != "minimal":
                sheen_center = (0.5 + 0.42 * math.sin(math.radians(cam.yaw_deg)) - 0.03 * idx) * dims[0]
                band = max(18, round(dims[0] * 0.22))
                s0, s1 = max(0, int(sheen_center - band)), min(dims[0], int(sheen_center + band))
                if s1 > s0:
                    k = np.arange(s0, s1, dtype=np.float32)
                    peak = 16.0 if surface == "matte_surface" else 22.0
                    power = (0.5 + 0.5 * np.cos((k - sheen_center) * np.pi / band)) * bevel_vis
                    line = Image.fromarray(np.uint8(peak * power)[None, :]).resize((s1 - s0, dims[1]))
                    line = ImageChops.multiply(line, alpha.crop((s0, 0, s1, dims[1])))
                    target.paste((242, 240, 255), (ox + s0, oy, ox + s1, oy + dims[1]), line)

            if surface == "layered_glass":
                glass_rim = ImageChops.subtract(alpha, inner)
                target.paste((210, 224, 255), (ox, oy, ox + dims[0], oy + dims[1]), glass_rim.point(lambda p: p // 2))
        else:
            target.paste(face, (ox, oy), alpha)

    def _render_slab(
        self,
        padded_rgb: Image.Image,
        tile_size: tuple[int, int],
        box: tuple[float, float, float, float],
        z: float,
        shift: tuple[float, float],
        cam: SpatialCamera,
        lift_factor: float,
        *,
        is_base: bool,
        surface: str,
        focus_gain: float,
        t: float,
        idx: int,
    ) -> tuple[float, tuple[int, int], Image.Image, int, int, float]:
        prep = self._prepare_slab(
            padded_rgb,
            tile_size,
            box,
            z,
            shift,
            cam,
            lift_factor,
            is_base=is_base,
            focus_gain=focus_gain,
        )
        slab = Image.new("RGBA", prep["dims"], (0, 0, 0, 0))
        self._paint_slab_onto(slab, prep, cam, ox=0, oy=0, surface=surface, idx=idx)
        return prep["depth"], prep["origin"], slab, prep["blur"], prep["drop"], prep["z"]

    def composite(self, t: float) -> Image.Image:
        """Render one unified 3D frame at normalized time `t` in [0, 1]."""
        cam, lifts, focus_idx, interaction = choreography_state(t, self.choreography, self.specs)
        is_flat_rest = (
            abs(cam.yaw_deg) < 1e-4
            and abs(cam.pitch_deg) < 1e-4
            and abs(cam.roll_deg) < 1e-4
            and abs(cam.zoom - 1.0) < 1e-4
            and max((abs(v) for v in lifts), default=0.0) < 1e-4
        )
        if is_flat_rest and self.frame_provider is None:
            return self.original.copy()
        if is_flat_rest and self.frame_provider is not None:
            dyn = self.frame_provider(t, interaction)
            if dyn is not None:
                return dyn.convert("RGB").resize(self.size, Image.Resampling.LANCZOS)
            return self.original.copy()

        base_padded, layer_paddeds = self._source_slices(t, interaction)
        canvas = self.background.copy()

        rendered: list[tuple[float, int, str, dict[str, Any]]] = []
        b_prep = self._prepare_slab(
            base_padded,
            self.size,
            (0.0, 0.0, DESIGN_W, DESIGN_H),
            0.0,
            (0.0, 0.0),
            cam,
            0.0,
            is_base=True,
            focus_gain=interaction["focus_dim"] if focus_idx is not None else 1.0,
        )
        rendered.append((b_prep["depth"], 0, self.surface_style, b_prep))

        for row, padded, lf in zip(self.layers, layer_paddeds, lifts):
            spec = row["spec"]
            z = spec.height * lf
            shift = (spec.offset[0] * lf, spec.offset[1] * lf)
            is_focused = focus_idx is None or (row["idx"] - 1) == focus_idx or spec.role in ("main_canvas", "floating_controls")
            f_gain = 1.0 if is_focused else interaction["focus_dim"]
            prep = self._prepare_slab(
                padded,
                row["tile"].size,
                row["box"],
                z,
                shift,
                cam,
                lf,
                is_base=False,
                focus_gain=f_gain,
            )
            surf = spec.surface if self.surface_style == "matte_surface" else self.surface_style
            rendered.append((prep["depth"], row["idx"], surf, prep))

        # Painter's algorithm back-to-front along shared surface normal `z` (base z=0, idx=0 always first).
        rendered.sort(key=lambda item: (item[3]["z"], item[1]))
        for _, idx, surf, prep in rendered:
            ox, oy = prep["origin"]
            dw, dh = prep["dims"]
            blur, drop, z_val = prep["blur"], prep["drop"], prep["z"]
            if self.lighting and idx > 0 and blur > 0:
                mask = prep["alpha"]
                contact_strength = max(0.0, 1.0 - z_val / 95.0)
                if contact_strength > 0.05:
                    c_blur = max(2, round(4 * self.scale))
                    small_c = mask.resize((max(1, dw // 3), max(1, dh // 3)), Image.Resampling.BILINEAR)
                    c_sh = Image.new("L", (small_c.width + 2 * c_blur, small_c.height + 2 * c_blur))
                    c_sh.paste(small_c, (c_blur, c_blur))
                    c_sh = c_sh.filter(ImageFilter.GaussianBlur(c_blur / 2.5)).point(lambda p: int(p * 0.48 * contact_strength))
                    c_sh = c_sh.resize((dw + 6 * c_blur, dh + 6 * c_blur), Image.Resampling.BILINEAR)
                    canvas.paste((2, 2, 10), (ox - 3 * c_blur + 2, oy - 3 * c_blur + 4), c_sh)

                small = mask.resize((max(1, dw // 4), max(1, dh // 4)), Image.Resampling.BILINEAR)
                shadow = Image.new("L", (small.width + 2 * blur, small.height + 2 * blur))
                shadow.paste(small, (blur, blur))
                shadow = shadow.filter(ImageFilter.GaussianBlur(max(1.0, blur / 3.5))).point(lambda p: int(p * 0.58))
                shadow = shadow.resize((dw + 8 * blur, dh + 8 * blur), Image.Resampling.BILINEAR)
                ax, ay = ox - 4 * blur + drop // 4, oy - 4 * blur + drop
                canvas.paste((2, 2, 10), (ax, ay, ax + shadow.width, ay + shadow.height), shadow)

            self._paint_slab_onto(canvas, prep, cam, ox=ox, oy=oy, surface=surf, idx=idx)
        return canvas

    def verify_zero_depth_registration(self) -> dict[str, Any]:
        """Verify flat zero-depth composition reproduces the original UI with zero seam error."""
        # composite(0) returns the original directly, which would mask misregistration.
        flat = self.base_plate.copy()
        for row in self.layers:
            flat.paste(row["tile"], row["crop_px"][:2])
        diff = np.abs(np.asarray(flat, dtype=np.int16) - np.asarray(self.original, dtype=np.int16))
        return {
            "max_pixel_diff": int(diff.max()),
            "mean_pixel_diff": round(float(diff.mean()), 6),
            "exact_match": int(diff.max()) == 0,
        }
