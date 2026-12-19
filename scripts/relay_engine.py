"""RELAY v3.3.1 core engine: anchor/identity contracts, Optical Scan, Canvas Glide, Type Relay & post-save verifier."""
from __future__ import annotations

import math
import re
import unicodedata
from pathlib import Path
from typing import Any

import numpy as np
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from .audit_structure import EMU, FlattenedShape, flatten_slide_shapes
from .crop_motion import classify as classify_crop
from .exceptions import InvalidParameterError
from .morph_engine import inspect_transition, set_morph, slide_has_video
from .motion_timeline import EasingCurve, MotionTimeline, TimelineAction, TimelineStage, TimingRelation

DECORATIVE_PREFIXES = ("!!glow", "!!foot", "!!num", "!!eyebrow", "!!title", "!!bg_", "!!relay_sheen")


def is_decorative_actor(name: str) -> bool:
    return not name or name.startswith(DECORATIVE_PREFIXES) or name.endswith(("::scan_rim", "_top_scrim", "_bot_scrim"))


def _scene3d_rot_tuple(shape_el: Any) -> tuple[int, int, int] | None:
    rot = shape_el.find(".//{*}scene3d/{*}camera/{*}rot")
    if rot is None:
        return None
    return (int(rot.get("lat", "0")), int(rot.get("lon", "0")), int(rot.get("rev", "0")))


def scene3d_rot_delta_deg(shape_a: Any, shape_b: Any) -> float:
    """Return max per-axis native <a:scene3d>/<a:camera>/<a:rot> delta in degrees, or 0.0."""
    ra = _scene3d_rot_tuple(shape_a._element)
    rb = _scene3d_rot_tuple(shape_b._element)
    if ra is None or rb is None:
        return 0.0
    turn = 360 * 60000
    worst = 0
    for a_v, b_v in zip(ra, rb):
        delta = (a_v - b_v) % turn
        worst = max(worst, min(delta, turn - delta))
    return worst / 60000.0


def _shape_image_sha1(shape: Any) -> str | None:
    try:
        return str(shape.image.sha1)
    except Exception:
        return None


def _has_native_3d(shape: Any) -> bool:
    el = shape._element
    return el.find(".//{*}scene3d") is not None or el.find(".//{*}model3d") is not None


def resolve_anchor_to_slide(
    flat: FlattenedShape,
    uv: tuple[float, float],
    *,
    sw: float = 13.333,
    sh: float = 7.5,
) -> dict[str, Any]:
    """Map normalized media/shape coordinates `(u, v)` into slide-space inches `(x, y)` through crop, scale, rotation & groups."""
    u, v = float(uv[0]), float(uv[1])
    if flat.w <= 1e-6 or flat.h <= 1e-6 or flat.crop_w <= 1e-6 or flat.crop_h <= 1e-6:
        return {
            "x": round(flat.x, 4),
            "y": round(flat.y, 4),
            "local_uv": (0.0, 0.0),
            "in_crop": False,
            "in_canvas": False,
            "visible": False,
        }

    # For cropped pictures, map image-space (u, v) to displayed box local fraction (lu, lv).
    # Non-pictures have default crop=(0, 0, 1, 1), so lu=u, lv=v directly.
    lu = (u - flat.crop_u) / flat.crop_w
    lv = (v - flat.crop_v) / flat.crop_h
    in_crop = (-1e-4 <= lu <= 1.0 + 1e-4) and (-1e-4 <= lv <= 1.0 + 1e-4)

    cx = flat.x + flat.w * 0.5
    cy = flat.y + flat.h * 0.5
    dx = (lu - 0.5) * flat.w
    dy = (lv - 0.5) * flat.h
    if abs(flat.rotation_deg) >= 1e-4:
        rad = math.radians(flat.rotation_deg)
        cos_a, sin_a = math.cos(rad), math.sin(rad)
        sx = cx + dx * cos_a - dy * sin_a
        sy = cy + dx * sin_a + dy * cos_a
    else:
        sx = cx + dx
        sy = cy + dy

    in_canvas = (0.0 <= sx <= sw) and (0.0 <= sy <= sh)
    return {
        "x": round(float(sx), 4),
        "y": round(float(sy), 4),
        "local_uv": (round(float(lu), 5), round(float(lv), 5)),
        "in_crop": bool(in_crop),
        "in_canvas": bool(in_canvas),
        "visible": bool(in_crop and in_canvas),
    }


def check_actor_identity(
    slide_a: Any,
    slide_b: Any,
    actor_name: str,
    *,
    sw: float = 13.333,
    sh: float = 7.5,
) -> dict[str, Any]:
    """Verify whether `actor_name` maintains a clean, non-fabricated cross-slide identity for Morph relay."""
    if not actor_name or not actor_name.startswith("!!"):
        return {"actor": actor_name, "verified": False, "fallback_reason": "non_actor_name"}
    if is_decorative_actor(actor_name):
        return {"actor": actor_name, "verified": False, "fallback_reason": "decorative_actor"}

    fa = [f for f in flatten_slide_shapes(slide_a) if f.name == actor_name]
    fb = [f for f in flatten_slide_shapes(slide_b) if f.name == actor_name]
    if not fa or not fb:
        return {"actor": actor_name, "verified": False, "fallback_reason": "missing_on_adjacent_slide"}
    if len(fa) > 1 or len(fb) > 1:
        return {"actor": actor_name, "verified": False, "fallback_reason": "duplicate_actor_name"}

    a, b = fa[0], fb[0]
    if a.w <= 0.01 or a.h <= 0.01 or b.w <= 0.01 or b.h <= 0.01:
        return {"actor": actor_name, "verified": False, "fallback_reason": "degenerate_bounds"}

    off_a = a.obb_x1 <= 0.0 or a.obb_x0 >= sw or a.obb_y1 <= 0.0 or a.obb_y0 >= sh
    off_b = b.obb_x1 <= 0.0 or b.obb_x0 >= sw or b.obb_y1 <= 0.0 or b.obb_y0 >= sh
    if off_a and off_b:
        return {"actor": actor_name, "verified": False, "fallback_reason": "invisible_both_slides"}

    if a.is_picture != b.is_picture:
        return {"actor": actor_name, "verified": False, "fallback_reason": "shape_kind_mismatch"}

    if a.is_picture and b.is_picture:
        sha_a, sha_b = _shape_image_sha1(a.shape), _shape_image_sha1(b.shape)
        has_3d = _has_native_3d(a.shape) or _has_native_3d(b.shape)
        if not sha_a or not sha_b:
            return {"actor": actor_name, "verified": False, "fallback_reason": "missing_image_blob"}
        if sha_a != sha_b:
            return {
                "actor": actor_name,
                "verified": False,
                "fallback_reason": "picture_sha1_mismatch_native_3d" if has_3d else "picture_sha1_mismatch_without_native_3d",
                "sha1_a": sha_a,
                "sha1_b": sha_b,
            }
        # Optical scan requires shared media identity; native 3D keeps exact same sha1 too.
        crop_move = classify_crop((a.crop_u, a.crop_v, a.crop_w, a.crop_h), (b.crop_u, b.crop_v, b.crop_w, b.crop_h))
        rot3d = scene3d_rot_delta_deg(a.shape, b.shape)
        return {
            "actor": actor_name,
            "verified": True,
            "kind": "picture",
            "same_sha1": sha_a == sha_b,
            "has_3d": has_3d,
            "scene3d_rot_deg": round(rot3d, 3),
            "crop_move": crop_move,
            "flat_a": a,
            "flat_b": b,
            "fallback_reason": "",
        }

    text_a = (a.shape.text_frame.text or "").strip() if getattr(a.shape, "has_text_frame", False) else ""
    text_b = (b.shape.text_frame.text or "").strip() if getattr(b.shape, "has_text_frame", False) else ""
    is_txt_a = bool(getattr(a.shape, "has_text_frame", False)) and (
        a.is_text or getattr(a.shape, "shape_type", None) == 17
    )
    is_txt_b = bool(getattr(b.shape, "has_text_frame", False)) and (
        b.is_text or getattr(b.shape, "shape_type", None) == 17
    )
    if (is_txt_a and not text_a) or (is_txt_b and not text_b):
        return {"actor": actor_name, "verified": False, "fallback_reason": "empty_text_actor"}

    return {
        "actor": actor_name,
        "verified": True,
        "kind": "text" if (a.is_text and b.is_text) else "shape",
        "text_a": text_a,
        "text_b": text_b,
        "flat_a": a,
        "flat_b": b,
        "fallback_reason": "",
    }


def verify_saved_relay_pptx(pptx_path: str | Path) -> dict[str, Any]:
    """Re-open a saved `.pptx` and inspect real objects, media hashes, crops, 3D cameras, text & Morph modes."""
    p = Path(pptx_path).resolve()
    prs = Presentation(str(p))
    sw, sh = prs.slide_width / EMU, prs.slide_height / EMU

    slides_info: list[dict[str, Any]] = []
    media_sha1s: set[str] = set()
    for idx, slide in enumerate(prs.slides, 1):
        tr = inspect_transition(slide)
        flat = flatten_slide_shapes(slide)
        objs: list[dict[str, Any]] = []
        for f in flat:
            sha1 = _shape_image_sha1(f.shape) if f.is_picture else None
            if sha1:
                media_sha1s.add(sha1)
            text_val = (
                f.shape.text_frame.text.strip()
                if getattr(f.shape, "has_text_frame", False)
                else ""
            )
            objs.append(
                {
                    "name": f.name,
                    "shape_id": f.shape_id,
                    "kind": "picture" if f.is_picture else ("text" if f.is_text else "shape"),
                    "box_in": (round(f.x, 3), round(f.y, 3), round(f.w, 3), round(f.h, 3)),
                    "rotation_deg": round(f.rotation_deg, 2),
                    "src_rect": (round(f.crop_u, 4), round(f.crop_v, 4), round(f.crop_w, 4), round(f.crop_h, 4)),
                    "image_sha1": sha1,
                    "has_scene3d": f.shape._element.find(".//{*}scene3d") is not None,
                    "scene3d_rot": _scene3d_rot_tuple(f.shape._element),
                    "text": text_val,
                }
            )
        slides_info.append(
            {
                "slide_index": idx,
                "transition_kind": tr.kind,
                "is_morph": tr.is_morph,
                "morph_option": tr.morph_option,
                "duration_ms": tr.duration_ms,
                "adv_click": tr.adv_click,
                "adv_tm_ms": tr.adv_tm_ms,
                "cut_intent": tr.cut_intent,
                "has_video": slide_has_video(slide),
                "objects": objs,
            }
        )

    transitions: list[dict[str, Any]] = []
    for idx in range(max(0, len(prs.slides) - 1)):
        sa, sb = prs.slides[idx], prs.slides[idx + 1]
        names_a = {f.name for f in flatten_slide_shapes(sa) if f.name.startswith("!!")}
        names_b = {f.name for f in flatten_slide_shapes(sb) if f.name.startswith("!!")}
        shared = sorted(n for n in (names_a & names_b) if not is_decorative_actor(n))
        verified: dict[str, str] = {}
        rejected: dict[str, str] = {}
        for nm in shared:
            chk = check_actor_identity(sa, sb, nm, sw=sw, sh=sh)
            if chk["verified"]:
                verified[nm] = str(chk.get("kind", "shape"))
            else:
                rejected[nm] = chk["fallback_reason"]
        tr_b = slides_info[idx + 1]
        transitions.append(
            {
                "from": idx + 1,
                "to": idx + 2,
                "is_morph": tr_b["is_morph"],
                "morph_option": tr_b["morph_option"],
                "duration_ms": tr_b["duration_ms"],
                "verified_actors": verified,
                "rejected_actors": rejected,
            }
        )

    return {
        "pptx": str(p),
        "slide_count": len(prs.slides),
        "unique_image_sha1_count": len(media_sha1s),
        "slides": slides_info,
        "transitions": transitions,
    }


# ---------------------------------------------------------------------------
# P1.A — Optical Scan (registered cropped moving window + drift measurement)
# ---------------------------------------------------------------------------


def compute_scan_crop(
    base_box: tuple[float, float, float, float],
    window_box: tuple[float, float, float, float],
    *,
    base_crop: tuple[float, float, float, float] = (0.0, 0.0, 1.0, 1.0),
    zoom: float = 1.0,
) -> dict[str, float]:
    """Compute exact normalized OOXML crop (`left, top, right, bottom`) for an optical scan window over `base_box`."""
    bx, by, bw, bh = [float(v) for v in base_box]
    wx, wy, ww, wh = [float(v) for v in window_box]
    bu, bv, b_w, b_h = [float(v) for v in base_crop]
    if not all(math.isfinite(v) for v in (bx, by, bw, bh, wx, wy, ww, wh, bu, bv, b_w, b_h, zoom)):
        raise ValueError("Scan coordinates must be finite")
    if min(bu, bv, wx - bx, wy - by, 1 - bu - b_w, 1 - bv - b_h, bx + bw - wx - ww, by + bh - wy - wh) < -1e-6:
        raise ValueError("Scan window must fit the displayed base and its crop must fit the source")
    if bw <= 0 or bh <= 0 or ww <= 0 or wh <= 0 or b_w <= 0 or b_h <= 0 or zoom < 1.0:
        raise ValueError("Invalid base/window geometry or zoom for compute_scan_crop")

    fx = (wx - bx) / bw
    fy = (wy - by) / bh
    fw = ww / bw
    fh = wh / bh

    u0 = bu + fx * b_w
    v0 = bv + fy * b_h
    uw = fw * b_w
    vh = fh * b_h

    zw = uw / zoom
    zh = vh / zoom
    cl = u0 + (uw - zw) * 0.5
    ct = v0 + (vh - zh) * 0.5
    cr = 1.0 - (cl + zw)
    cb = 1.0 - (ct + zh)
    # OOXML stores crop fractions in 100000ths. A positive float can
    # round away completely when it is written to the presentation.
    if (round(cl * 100000) + round(cr * 100000) >= 100000
            or round(ct * 100000) + round(cb * 100000) >= 100000
            or min(Inches(v) for v in (ww, wh, bw, bh)) < 1):
        raise InvalidParameterError("Scan window is too small for a PowerPoint crop")
    return {
        "crop_left": float(cl),
        "crop_top": float(ct),
        "crop_right": float(cr),
        "crop_bottom": float(cb),
        "src_u": float(cl),
        "src_v": float(ct),
        "src_w": float(zw),
        "src_h": float(zh),
    }


def add_optical_scan_slide(
    slide: Any,
    base_image: str | Path,
    *,
    base_box: tuple[float, float, float, float] = (0.0, 0.0, 13.333, 7.5),
    scan_box: tuple[float, float, float, float] = (1.5, 1.5, 3.6, 3.6),
    top_image: str | Path | None = None,
    actor: str = "scan",
    geometry: str = "ellipse",
    zoom: float = 1.0,
    base_crop: tuple[float, float, float, float] = (0.0, 0.0, 1.0, 1.0),
    rim_color: str | None = "5AC8FA",
    rim_pt: float = 2.5,
    callout: tuple[float, float, float, float, str] | None = None,
    deck: Any | None = None,
) -> dict[str, Any]:
    """Place registered base layer (`::base`), optical window (`::scan_win`), optional rim (`::scan_rim`) & callout."""
    if geometry not in ("ellipse", "rect"):
        raise ValueError("Scan geometry must be ellipse or rect")
    geom = geometry
    clean = actor.lstrip("!")
    top_path = Path(top_image) if top_image is not None else Path(base_image)
    base_path = Path(base_image)

    crop = compute_scan_crop(base_box, scan_box, base_crop=base_crop, zoom=zoom)
    if top_path != base_path:
        with Image.open(top_path) as image:
            image.verify()
    base_pic = slide.shapes.add_picture(str(base_path), *(Inches(v) for v in base_box))
    base_pic.name = f"!!{clean}::base"
    if any(abs(a - b) > 1e-6 for a, b in zip(base_crop, (0.0, 0.0, 1.0, 1.0))):
        bu, bv, bw, bh = base_crop
        base_pic.crop_left = bu
        base_pic.crop_top = bv
        base_pic.crop_right = 1.0 - bu - bw
        base_pic.crop_bottom = 1.0 - bv - bh

    win_pic = slide.shapes.add_picture(str(top_path), *(Inches(v) for v in scan_box))
    win_pic.name = f"!!{clean}::scan_win"
    win_pic.crop_left = crop["crop_left"]
    win_pic.crop_top = crop["crop_top"]
    win_pic.crop_right = crop["crop_right"]
    win_pic.crop_bottom = crop["crop_bottom"]
    prst = win_pic._element.spPr.find(qn("a:prstGeom"))
    if prst is not None:
        prst.set("prst", geom)

    rim_shape = None
    if rim_color:
        rim_type = MSO_SHAPE.OVAL if geom == "ellipse" else MSO_SHAPE.RECTANGLE
        rim_shape = slide.shapes.add_shape(rim_type, *(Inches(v) for v in scan_box))
        rim_shape.name = f"!!{clean}::scan_rim"
        rim_shape.fill.background()
        rim_shape.line.color.rgb = RGBColor.from_string(rim_color.lstrip("#"))
        rim_shape.line.width = Pt(rim_pt)
        rim_shape.shadow.inherit = False

    callout_shape = None
    if callout is not None and deck is not None:
        cx, cy, cw, ch, label = callout
        callout_shape = deck.text(
            slide, cx, cy, cw, ch, label, size=14, bold=True, color="E8F4FF", name=f"!!{clean}::scan_callout"
        )

    return {
        "base": base_pic,
        "window": win_pic,
        "rim": rim_shape,
        "callout": callout_shape,
        "crop": crop,
        "geometry": geom,
    }


def _find_window_center(
    frame: np.ndarray,
    *,
    bg_luma_ref: np.ndarray | None = None,
) -> tuple[float, float] | None:
    """Estimate center `(cx, cy)` of the bright optical scan window in pixel coordinates."""
    gray = frame.astype(np.float32).mean(axis=2)
    if bg_luma_ref is not None and bg_luma_ref.shape == gray.shape:
        diff = gray - bg_luma_ref
        mask = diff > 28.0
    else:
        mask = gray > np.percentile(gray, 82)
    ys, xs = np.nonzero(mask)
    if xs.size < 400:
        return None
    x0, x1 = float(xs.min()), float(xs.max())
    y0, y1 = float(ys.min()), float(ys.max())
    return (0.5 * (x0 + x1), 0.5 * (y0 + y1))


def measure_optical_scan_drift(
    mp4_path: str | Path,
    reference_image: str | Path | Image.Image,
    crosshair_points_px: list[tuple[int, int]],
    *,
    dim_base_image: str | Path | Image.Image | None = None,
    window_radius_px: float = 259.0,
    margin_px: float = 28.0,
    patch_r: int = 12,
    search_r: int = 10,
) -> dict[str, Any]:
    """Measure interior pixel registration drift of fixed landmarks seen inside a sweeping Optical Scan window."""
    ref_im = (
        reference_image.convert("RGB")
        if isinstance(reference_image, Image.Image)
        else Image.open(reference_image).convert("RGB")
    )
    ref_arr = np.asarray(ref_im, dtype=np.float32)
    h, w = ref_arr.shape[:2]

    dim_gray = None
    if dim_base_image is not None:
        dim_im = (
            dim_base_image.convert("RGB")
            if isinstance(dim_base_image, Image.Image)
            else Image.open(dim_base_image).convert("RGB")
        )
        if dim_im.size != (w, h):
            dim_im = dim_im.resize((w, h), Image.Resampling.BILINEAR)
        dim_gray = np.asarray(dim_im, dtype=np.float32).mean(axis=2)

    all_errors: list[float] = []
    worst_error = 0.0
    worst_frame = -1
    worst_point: tuple[int, int] | None = None
    moving_samples = 0
    centers = []
    active_frames = 0
    total_frames = 0
    covered_points: set[tuple[int, int]] = set()
    prev_center: tuple[float, float] | None = None

    from .frame_scan import iter_frames

    for fidx, _pts, rgb in iter_frames(Path(mp4_path), width=w):
        total_frames += 1
        if rgb.shape[0] != h or rgb.shape[1] != w:
            rgb = np.asarray(Image.fromarray(rgb).resize((w, h), Image.Resampling.BILINEAR), dtype=np.uint8)
        f_arr = rgb.astype(np.float32)
        wc = _find_window_center(rgb, bg_luma_ref=dim_gray)
        if wc is None:
            continue
        centers.append(wc)
        moving = prev_center is not None and math.dist(wc, prev_center) > 0.4
        if moving:
            active_frames += 1
        prev_center = wc

        inner_r = max(12.0, window_radius_px - margin_px)
        frame_hits = 0
        for cx, cy in crosshair_points_px:
            if math.hypot(cx - wc[0], cy - wc[1]) > inner_r:
                continue
            if cx - patch_r - search_r < 0 or cy - patch_r - search_r < 0 or cx + patch_r + search_r >= w or cy + patch_r + search_r >= h:
                continue
            tmpl = ref_arr[cy - patch_r : cy + patch_r + 1, cx - patch_r : cx + patch_r + 1]
            # Extract crosshair luminance channel relative to local mean to ignore mild compression gain
            tmpl_zm = tmpl - tmpl.mean(axis=(0, 1), keepdims=True)
            best_sad = float("inf")
            best_dx = 0
            best_dy = 0
            for dy in range(-search_r, search_r + 1):
                for dx in range(-search_r, search_r + 1):
                    cand = f_arr[
                        cy + dy - patch_r : cy + dy + patch_r + 1,
                        cx + dx - patch_r : cx + dx + patch_r + 1,
                    ]
                    cand_zm = cand - cand.mean(axis=(0, 1), keepdims=True)
                    sad = float(np.mean(np.abs(cand_zm - tmpl_zm)))
                    if sad < best_sad:
                        best_sad = sad
                        best_dx = dx
                        best_dy = dy
            err = math.hypot(best_dx, best_dy)
            all_errors.append(err)
            covered_points.add((cx, cy))
            frame_hits += 1
            if err > worst_error:
                worst_error = err
                worst_frame = fidx
                worst_point = (cx, cy)
        if moving and frame_hits:
            moving_samples += 1

    travel = max((math.dist(centers[0], c) for c in centers), default=0.0)
    mean_err = sum(all_errors) / len(all_errors) if all_errors else None
    coverage = len(covered_points) / max(1, len(crosshair_points_px))
    return {
        "mp4": str(Path(mp4_path).resolve()),
        "total_frames": total_frames,
        "active_frames": active_frames,
        "sampled_moving_frames": moving_samples,
        "travel_px": round(travel, 2),
        "sample_count": len(all_errors),
        "covered_crosshairs": len(covered_points),
        "total_crosshairs": len(crosshair_points_px),
        "sample_coverage": round(coverage, 3),
        "mean_drift_px": round(mean_err, 3) if mean_err is not None else None,
        "max_drift_px": round(worst_error, 3) if all_errors else None,
        "worst_frame": worst_frame if all_errors else None,
        "worst_point": worst_point,
        "passed_2px": bool(all_errors and worst_error <= 2.0 and coverage >= 0.4
                           and travel > 2 and moving_samples >= max(3, active_frames * 0.4)),
    }


# ---------------------------------------------------------------------------
# P1.B — Canvas Glide (shared-space panoramic crops + bounded tilt & parallax)
# ---------------------------------------------------------------------------


def add_canvas_glide_chapter(
    deck: Any,
    artwork: str | Path,
    stops: list[dict[str, Any]],
    *,
    actor: str = "canvas",
    overscan: float = 1.08,
    parallax_artwork: str | Path | None = None,
    parallax_factor: float = 1.18,
    reduced_motion: bool = False,
) -> list[Any]:
    """Build 3-4 adjacent canvas stops sharing one image coordinate space with optional bounded graphic tilt."""
    if not 2 <= len(stops) <= 6:
        raise ValueError("Canvas Glide expects 2..6 stops")
    reduced_motion = reduced_motion or deck.reduced_motion
    clean = actor.lstrip("!")
    sw, sh = deck.sw, deck.sh
    slides: list[Any] = []
    art_path = Path(artwork)
    with Image.open(art_path) as im:
        iw, ih = im.size

    from .directed_slides import _fit_size

    if not all(isinstance(x, (float, int)) and math.isfinite(x) for x in (overscan, parallax_factor)) or overscan < 1:
        raise InvalidParameterError("Invalid canvas overscan or parallax factor")
    if parallax_artwork is not None:
        with Image.open(parallax_artwork) as im:
            im.verify()
    # Check the complete chapter before appending its first slide.
    poses = []
    for idx, stop in enumerate(stops, 1):
        if not isinstance(stop, dict):
            raise InvalidParameterError(f"Canvas stop {idx} must be a mapping")
        try:
            u, v = stop.get("focus", (0.5, 0.5))
            zoom = float(stop.get("zoom", 1.35))
            tilt = float(stop.get("tilt_deg", 0))
            duration = int(stop.get("duration_ms", 850))
            if (not all(math.isfinite(x) for x in (u, v, zoom, tilt))
                    or not 0 <= u <= 1 or not 0 <= v <= 1 or zoom < 1 or duration <= 0):
                raise ValueError
            for field in ("box", "fg_box"):
                if stop.get(field) is not None:
                    bx, by, bw, bh = stop[field]
                    if (not all(math.isfinite(x) for x in (bx, by, bw, bh))
                            or min(Inches(bw), Inches(bh)) < 1):
                        raise ValueError
            stop = stop.copy()
            for key in ("title", "caption", "notes", "eyebrow"):
                if key in stop and not isinstance(stop[key], str):
                    raise ValueError(f"{key} must be text")
                if key in stop:
                    stop[key] = stop[key].replace("\r\n", "\n").replace("\r", "\n")
            title = _fit_size(stop.get("title") or "", 11.4, 0.82, 32)
            caption = _fit_size(stop.get("caption") or "", 11.4, 0.55, 16)
        except (TypeError, ValueError, OverflowError, AttributeError) as exc:
            raise InvalidParameterError(f"Invalid canvas stop {idx}. Check focus, dimensions, timing and text. {exc}") from exc
        if reduced_motion or stop.get("at_rest", False):
            tilt = 0.0
        tilt = max(-4.0, min(4.0, tilt))
        box = stop.get("box")
        if box is None:
            # Use a linear upper bound on cos(theta)+aspect*sin(theta)
            # so interpolated positions also cover both pairs of corners.
            pad_scale = max(overscan, 1 + max(sw / sh, sh / sw) * math.radians(abs(tilt)) + 0.002) if tilt else 1.0
            bw, bh = sw * pad_scale, sh * pad_scale
            box = ((sw - bw) * 0.5, (sh - bh) * 0.5, bw, bh)
        x, y, w, h = box
        ratio = (w / h) / (iw / ih)
        cw = min(1.0, ratio) / zoom
        ch = min(1.0, 1.0 / ratio) / zoom
        if min(cw, ch) < 1e-5:
            raise InvalidParameterError(f"Canvas stop {idx} crop is too small for PowerPoint")
        cu = min(1.0 - cw, max(0.0, u - cw * 0.5))
        cv = min(1.0 - ch, max(0.0, v - ch * 0.5))
        poses.append((stop, box, (cu, cv, cw, ch), tilt, title, caption, duration))

    for idx, (stop, box, (cu, cv, cw, ch), tilt, title, caption, dur) in enumerate(poses):
        u, _ = stop.get("focus", (0.5, 0.5))
        slide = deck.new_slide(notes=stop.get("notes", ""))
        pic = slide.shapes.add_picture(str(art_path), *(Inches(v) for v in box))
        pic.name = f"!!{clean}::canvas"
        pic.crop_left = cu
        pic.crop_right = 1.0 - (cu + cw)
        pic.crop_top = cv
        pic.crop_bottom = 1.0 - (cv + ch)
        if abs(tilt) > 1e-3:
            pic.rotation = tilt

        if parallax_artwork is not None and stop.get("fg_box"):
            fx, fy, fw, fh = stop["fg_box"]
            shift_x = (0.5 - u) * (parallax_factor - 1.0) * 1.8
            fg_pic = slide.shapes.add_picture(
                str(parallax_artwork), Inches(fx + shift_x), Inches(fy), Inches(fw), Inches(fh)
            )
            fg_pic.name = f"!!{clean}::parallax_fg"

        if stop.get("eyebrow") or stop.get("title"):
            deck.rect(
                slide,
                0.0,
                0.0,
                sw,
                1.78,
                fill=deck.theme.color("bg"),
                alpha=76,
                radius=0,
                name=f"!!{clean}_top_scrim",
            )
        if stop.get("eyebrow"):
            deck.eyebrow(slide, stop["eyebrow"], y=0.45, x=0.85, w=11.4)
        if stop.get("title"):
            deck.text(
                slide,
                0.85,
                0.82,
                11.4,
                0.82,
                stop["title"],
                size=title,
                bold=True,
                color=deck.theme.color("fg"),
                name=f"!!{clean}_title_{idx + 1}",
            )
        if stop.get("caption"):
            deck.rect(
                slide,
                0.0,
                6.38,
                sw,
                sh - 6.38,
                fill=deck.theme.color("bg"),
                alpha=76,
                radius=0,
                name=f"!!{clean}_bot_scrim",
            )
            deck.text(
                slide,
                0.85,
                6.55,
                11.4,
                0.55,
                stop["caption"],
                size=caption,
                bold=False,
                color=deck.theme.color("fg_secondary"),
                name=f"!!{clean}_cap_{idx + 1}",
            )
        if idx > 0:
            if reduced_motion:
                deck.set_transition(slide, kind="fade", dur=min(350, dur))
            else:
                set_morph(slide, dur=dur, option="byObject", mode="replace")
        slides.append(slide)
    return slides


# ---------------------------------------------------------------------------
# P1.C — Type Relay (slide-wide byObject / byWord / byChar safety classifier)
# ---------------------------------------------------------------------------

_NUMERIC_UNIT_RE = re.compile(r"\d+(?:[.,]\d+)?(?:\s*(?:dBA|dB|%|ms|Hz|kHz|mm|cm|W|°C|K|s|fps|px))?", re.I)
_PRODUCT_CODE_RE = re.compile(r"\b[A-Za-z]{2,}[A-Za-z0-9]*(?:[-_\s]+[A-Za-z]*\d+[A-Za-z0-9]*|\d+)\b")


def _has_combining_marks(text: str) -> bool:
    # Character Morph may separate base glyphs from emoji modifiers or split flags.
    return any(
        unicodedata.category(ch).startswith("M") or ch == "\u200d"
        or "\U0001f3fb" <= ch <= "\U0001f3ff" or "\U0001f1e6" <= ch <= "\U0001f1ff"
        for ch in text
    )


def _char_overlap_ratio(a: str, b: str) -> float:
    sa = [ch for ch in a if not ch.isspace()]
    sb = [ch for ch in b if not ch.isspace()]
    if not sa or not sb:
        return 0.0
    from collections import Counter

    ca, cb = Counter(sa), Counter(sb)
    common = sum((ca & cb).values())
    return common / max(1, max(len(sa), len(sb)))


def _word_tokens(text: str) -> list[str]:
    return re.findall(r"[\w.%+-]+|[\u4e00-\u9fff]", text)


def analyze_type_relay(
    slide_a: Any,
    slide_b: Any,
    *,
    preferred_option: str = "byChar",
    min_char_overlap: float = 0.50,
) -> dict[str, Any]:
    """Evaluate ALL matched text pairs across `slide_a -> slide_b` and pick safest slide-wide Morph option."""
    from collections import Counter

    if preferred_option not in {"byObject", "byWord", "byChar", "auto"}:
        raise ValueError("Unknown Type Relay option")
    aa, bb = ([f for f in flatten_slide_shapes(sl) if f.is_text] for sl in (slide_a, slide_b))
    fa, fb = ({f.name: f for f in items} for items in (aa, bb))
    shared_names = sorted(set(fa) & set(fb))

    decisions: list[dict[str, Any]] = []
    block_by_char_reasons: list[str] = []
    block_by_word_reasons: list[str] = []

    # A text-mode Morph applies to the entire slide, including unrelated labels.
    for items in (aa, bb):
        if any(n > 1 for n in Counter(f.name for f in items).values()):
            block_by_word_reasons.append("ambiguous_text_names")
            block_by_char_reasons.append("ambiguous_text_names")
        for f in items:
            text = f.shape.text_frame.text
            if _NUMERIC_UNIT_RE.search(text) or _has_combining_marks(text) or len(text.splitlines()) > 1:
                block_by_char_reasons.append(f"{f.name}:protected_sibling")
    for nm in shared_names:
        ta = (fa[nm].shape.text_frame.text or "").strip()
        tb = (fb[nm].shape.text_frame.text or "").strip()
        if ta == tb:
            decisions.append({"actor": nm, "change": "identical", "allow_by_char": True, "allow_by_word": True})
            continue

        overlap = _char_overlap_ratio(ta, tb)
        has_num_a, has_num_b = bool(_NUMERIC_UNIT_RE.search(ta)), bool(_NUMERIC_UNIT_RE.search(tb))
        has_code = bool(_PRODUCT_CODE_RE.search(ta) or _PRODUCT_CODE_RE.search(tb))
        multiline = len(ta.splitlines()) > 1 or len(tb.splitlines()) > 1
        combining = _has_combining_marks(ta) or _has_combining_marks(tb)
        toks_a, toks_b = set(_word_tokens(ta)), set(_word_tokens(tb))
        word_overlap = len(toks_a & toks_b) / max(1, max(len(toks_a), len(toks_b)))

        reasons_char: list[str] = []
        if has_num_a or has_num_b:
            reasons_char.append(f"{nm}:numeric_decimal_unit")
        if has_code:
            reasons_char.append(f"{nm}:product_code")
        if multiline:
            reasons_char.append(f"{nm}:multiline_wrap")
        if combining:
            reasons_char.append(f"{nm}:combining_marks")
        if overlap < min_char_overlap:
            reasons_char.append(f"{nm}:low_char_overlap({overlap:.2f})")
        if max(len(ta), len(tb)) > 28:
            reasons_char.append(f"{nm}:long_text({max(len(ta), len(tb))})")

        reasons_word: list[str] = []
        if (has_num_a or has_num_b) and word_overlap < 0.25:
            reasons_word.append(f"{nm}:disjoint_numeric")
        if combining:
            reasons_word.append(f"{nm}:combining_marks")
        if multiline and word_overlap < 0.20:
            reasons_word.append(f"{nm}:disjoint_multiline")
        if word_overlap == 0.0:
            reasons_word.append(f"{nm}:zero_word_overlap")

        block_by_char_reasons.extend(reasons_char)
        block_by_word_reasons.extend(reasons_word)
        decisions.append(
            {
                "actor": nm,
                "text_a": ta,
                "text_b": tb,
                "char_overlap": round(overlap, 3),
                "word_overlap": round(word_overlap, 3),
                "allow_by_char": not reasons_char,
                "allow_by_word": not reasons_word,
                "char_blocks": reasons_char,
                "word_blocks": reasons_word,
            }
        )

    changed = [d for d in decisions if d.get("change") != "identical"]
    if not changed:
        selected = "byObject"
        reason = "no_changed_matched_text"
    elif preferred_option == "byChar" and not block_by_char_reasons:
        selected = "byChar"
        reason = "verified_short_shared_glyph_relay"
    elif preferred_option in ("byChar", "byWord", "auto") and not block_by_word_reasons:
        selected = "byWord"
        reason = (
            f"fallback_to_byWord:{block_by_char_reasons[0]}"
            if (preferred_option == "byChar" and block_by_char_reasons)
            else "verified_word_phrase_relay"
        )
    else:
        selected = "byObject"
        reason = f"fallback_to_byObject:{(block_by_word_reasons or block_by_char_reasons or ['object_safe'])[0]}"

    return {
        "preferred_option": preferred_option,
        "selected_option": selected,
        "fallback_applied": selected != preferred_option and preferred_option != "auto",
        "reason": reason,
        "changed_count": len(changed),
        "block_by_char_reasons": block_by_char_reasons,
        "block_by_word_reasons": block_by_word_reasons,
        "decisions": decisions,
    }


def apply_type_relay(
    slide_a: Any,
    slide_b: Any,
    *,
    preferred_option: str = "byChar",
    dur_ms: int = 850,
    min_char_overlap: float = 0.50,
    reduced_motion: bool = False,
) -> dict[str, Any]:
    """Analyze slide-wide text pairs and apply the safest editable Morph option to `slide_b`."""
    if reduced_motion:
        from .morph_engine import set_transition

        set_transition(slide_b, kind="fade", dur=min(350, int(dur_ms)))
        return {
            "preferred_option": preferred_option,
            "selected_option": "fade",
            "fallback_applied": True,
            "reason": "reduced_motion",
        }
    info = analyze_type_relay(slide_a, slide_b, preferred_option=preferred_option, min_char_overlap=min_char_overlap)
    set_morph(slide_b, dur=int(dur_ms), option=info["selected_option"], mode="replace")
    return info


# ---------------------------------------------------------------------------
# P2 — Tactile Choreography, Scale-Cue Settle, Specular Sheen & Quiet Glow
# ---------------------------------------------------------------------------


def apply_relay_entrance(
    slide: Any,
    shape_ids: list[int],
    *,
    slide_index: int = 1,
    delay_ms: int = 40,
    dur_ms: int = 460,
    distance_px: float = 16.0,
    stagger_ms: int = 55,
    scale_cue: float | None = None,
    reduced_motion: bool = False,
    mode: str = "preserve",
) -> int:
    """Attach a zero-click post-settle auto entrance (12-24 px glide, optional 0.98->1.00 scale cue)."""
    valid_ids = [int(sid) for sid in shape_ids if sid is not None]
    if not valid_ids:
        return 0
    dist_norm = 0.0 if reduced_motion else float(distance_px) / 1080.0
    eff_delay = max(0, min(60, int(delay_ms))) if not reduced_motion else 0
    eff_dur = min(260, int(dur_ms)) if reduced_motion else int(dur_ms)
    tl = MotionTimeline(slide_index=slide_index)
    for idx, sid in enumerate(valid_ids):
        tl.add_action(
            TimelineAction(
                shape_id=sid,
                stage=TimelineStage.CONTENT_ENTRANCE,
                relation=TimingRelation.WITH_PREVIOUS if idx == 0 else TimingRelation.STAGGER,
                duration=eff_dur,
                delay=eff_delay if idx == 0 else 0,
                stagger_interval=0 if reduced_motion else int(stagger_ms),
                easing=EasingCurve.DECELERATED_GLIDE,
                direction="none" if reduced_motion else "up",
                distance=dist_norm,
                trigger="auto",
                scale_cue=None if reduced_motion else scale_cue,
            )
        )
    return tl.apply_to_slide(slide, reduced_motion=reduced_motion, mode=mode)


def add_specular_sheen(
    slide: Any,
    box: tuple[float, float, float, float],
    *,
    color: str = "FFFFFF",
    alpha: int = 18,
    angle_deg: float = 24.0,
    enabled: bool = True,
    reduced_motion: bool = False,
    name: str = "!!relay_sheen",
) -> Any | None:
    """Add an optional restrained diagonal highlight constrained inside `box`; removable without breaking motion."""
    if not enabled or reduced_motion:
        return None
    from lxml import etree

    A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
    x, y, w, h = [float(v) for v in box]
    sp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sp.name = name
    if sp.adjustments:
        sp.adjustments[0] = 0.08
    sp.fill.gradient()
    sp.fill.gradient_angle = float(angle_deg)
    sp.line.fill.background()
    sp.shadow.inherit = False
    spPr = sp._element.spPr
    gf = spPr.find(f"{{{A_NS}}}gradFill")
    assert gf is not None
    old_gs = gf.find(f"{{{A_NS}}}gsLst")
    if old_gs is not None:
        gf.remove(old_gs)
    gs_lst = etree.Element(f"{{{A_NS}}}gsLst")
    gf.insert(0, gs_lst)
    rgb_hex = color.lstrip("#").upper()
    alpha_val = str(max(2, min(40, int(alpha))) * 1000)
    for pos, a_v in (("0", "0"), ("42000", "0"), ("50000", alpha_val), ("58000", "0"), ("100000", "0")):
        gs = etree.SubElement(gs_lst, f"{{{A_NS}}}gs", pos=pos)
        clr = etree.SubElement(gs, f"{{{A_NS}}}srgbClr", val=rgb_hex)
        etree.SubElement(clr, f"{{{A_NS}}}alpha", val=a_v)
    return sp


def add_quiet_ambient_glow(
    deck: Any,
    slide: Any,
    cx: float,
    cy: float,
    size: float,
    color: str,
    *,
    alpha: int = 14,
    slot: int = 1,
    reduced_motion: bool = False,
) -> Any | None:
    """Place a low-contrast static dark-field backdrop glow that never animates on live dwell."""
    if reduced_motion or deck.theme.mode != "dark":
        return None
    return deck.glow(slide, cx, cy, size, color, alpha=max(6, min(28, int(alpha))), slot=slot)
