"""RELAY v3.3.0 core engine: anchor/identity contracts, Optical Scan, Canvas Glide, Type Relay & post-save verifier."""
from __future__ import annotations

import math
from pathlib import Path
from typing import Any

from pptx import Presentation

from .audit_structure import EMU, FlattenedShape, flatten_slide_shapes
from .crop_motion import classify as classify_crop
from .morph_engine import inspect_transition, slide_has_video

DECORATIVE_PREFIXES = ("!!glow", "!!foot", "!!num", "!!eyebrow", "!!title", "!!bg_")


def is_decorative_actor(name: str) -> bool:
    return not name or name.startswith(DECORATIVE_PREFIXES)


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

    if a.is_picture != b.is_picture:
        return {"actor": actor_name, "verified": False, "fallback_reason": "shape_kind_mismatch"}

    if a.is_picture and b.is_picture:
        sha_a, sha_b = _shape_image_sha1(a.shape), _shape_image_sha1(b.shape)
        has_3d = _has_native_3d(a.shape) or _has_native_3d(b.shape)
        if not sha_a or not sha_b:
            return {"actor": actor_name, "verified": False, "fallback_reason": "missing_image_blob"}
        if sha_a != sha_b and not has_3d:
            return {
                "actor": actor_name,
                "verified": False,
                "fallback_reason": "picture_sha1_mismatch_without_native_3d",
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
        if not (text_a or text_b):
            return {"actor": actor_name, "verified": False, "fallback_reason": "empty_text_actor"}

    off_a = a.obb_x1 <= 0.0 or a.obb_x0 >= sw or a.obb_y1 <= 0.0 or a.obb_y0 >= sh
    off_b = b.obb_x1 <= 0.0 or b.obb_x0 >= sw or b.obb_y1 <= 0.0 or b.obb_y0 >= sh
    if off_a and off_b:
        return {"actor": actor_name, "verified": False, "fallback_reason": "invisible_both_slides"}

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
