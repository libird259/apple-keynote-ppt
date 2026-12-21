"""Tier 1 Structural & OOXML Auditor for apple-keynote-ppt."""
from __future__ import annotations

import io
import math
import sys
import zipfile
from collections import Counter
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

if not __package__:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
    __package__ = "scripts"

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn

from .crop_motion import window
from .layout_evidence import layout_evidence
from .morph_engine import (
    P_NS,
    are_composite_siblings,
    inspect_transition,
    read_deck_meta,
    slide_has_video,
)
from .replica_sync import inspect_replicas
from .trajectory import trajectory_conflicts

EMU = 914400

CHROME_PREFIXES = ("!!glow", "!!foot", "!!num", "!!eyebrow", "!!title")


@dataclass
class AuditFinding:
    """Single deterministic or heuristic finding emitted by any QA tier."""

    tier: int
    code: str
    severity: str  # "error" | "warning" | "info"
    certainty: str  # "deterministic" | "heuristic" | "needs_visual_review"
    slide: int | None
    message: str
    shapes: list[str] = field(default_factory=list)
    autofixable: bool = False
    details: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class ExemptionPolicy:
    """Controls deliberate visual exemptions during structural layout auditing."""

    glow_prefixes: tuple[str, ...] = ("!!glow", "!!hollow", "!!slice", "!!wake_ring")
    allow_full_bleed: bool = True
    allow_intentional_peek: bool = True
    allow_occluded_seeds: bool = True


@dataclass
class FlattenedShape:
    """Shape geometry resolved through `<p:grpSp>` transforms and rotation."""

    shape: Any
    shape_id: int
    name: str
    x: float
    y: float
    w: float
    h: float
    rotation_deg: float
    obb_x0: float
    obb_y0: float
    obb_x1: float
    obb_y1: float
    z_order: int
    is_text: bool
    is_picture: bool
    is_connector: bool
    is_container: bool
    # Visible source-crop window (normalized): left/top origin and width/height.
    # Full-frame default keeps non-picture shapes comparable across slides.
    crop_u: float = 0.0
    crop_v: float = 0.0
    crop_w: float = 1.0
    crop_h: float = 1.0

    @property
    def center(self) -> tuple[float, float]:
        return (self.x + self.w * 0.5, self.y + self.h * 0.5)

    @property
    def obb(self) -> tuple[float, float, float, float]:
        return (self.obb_x0, self.obb_y0, self.obb_x1, self.obb_y1)


def rotated_obb(x: float, y: float, w: float, h: float, deg: float) -> tuple[float, float, float, float]:
    """Compute exact axis-aligned bounding box of a 4-corner rotated rectangle."""
    if abs(deg) < 1e-4:
        return (x, y, x + w, y + h)
    rad = math.radians(deg)
    cos_a, sin_a = math.cos(rad), math.sin(rad)
    cx, cy = x + w * 0.5, y + h * 0.5
    corners = [(-w * 0.5, -h * 0.5), (w * 0.5, -h * 0.5), (w * 0.5, h * 0.5), (-w * 0.5, h * 0.5)]
    xs, ys = [], []
    for dx, dy in corners:
        xs.append(cx + dx * cos_a - dy * sin_a)
        ys.append(cy + dx * sin_a + dy * cos_a)
    return (min(xs), min(ys), max(xs), max(ys))


def flatten_slide_shapes(slide) -> list[FlattenedShape]:
    """Flatten top-level and `<p:grpSp>` grouped shapes into slide-space coordinates."""
    result: list[FlattenedShape] = []
    z_counter = 0

    def walk(shapes_iter, off_x: float, off_y: float, sx: float, sy: float, parent_rot: float) -> None:
        nonlocal z_counter
        for sh in shapes_iter:
            if getattr(sh, "shape_type", None) == 6:  # MSO_SHAPE_TYPE.GROUP
                xfrm = sh._element.grpSpPr.xfrm if sh._element.grpSpPr is not None else None
                gx = sh.left / EMU * sx + off_x
                gy = sh.top / EMU * sy + off_y
                gw = max(1e-6, sh.width / EMU)
                gh = max(1e-6, sh.height / EMU)
                ch_x, ch_y, ch_w, ch_h = 0.0, 0.0, gw, gh
                if xfrm is not None:
                    ch_off = xfrm.find(qn("a:chOff"))
                    ch_ext = xfrm.find(qn("a:chExt"))
                    if ch_off is not None and ch_ext is not None:
                        ch_x = int(ch_off.get("x", "0")) / EMU
                        ch_y = int(ch_off.get("y", "0")) / EMU
                        ch_w = max(1e-6, int(ch_ext.get("cx", str(int(gw * EMU)))) / EMU)
                        ch_h = max(1e-6, int(ch_ext.get("cy", str(int(gh * EMU)))) / EMU)
                nsx = sx * (gw / ch_w)
                nsy = sy * (gh / ch_h)
                nox = gx - ch_x * nsx
                noy = gy - ch_y * nsy
                walk(sh.shapes, nox, noy, nsx, nsy, parent_rot + float(getattr(sh, "rotation", 0.0) or 0.0))
                continue

            x = off_x + (sh.left / EMU) * sx
            y = off_y + (sh.top / EMU) * sy
            w = (sh.width / EMU) * sx
            h = (sh.height / EMU) * sy
            rot = parent_rot + float(getattr(sh, "rotation", 0.0) or 0.0)
            ox0, oy0, ox1, oy1 = rotated_obb(x, y, w, h, rot)
            st = getattr(sh, "shape_type", None)
            is_text = bool(getattr(sh, "has_text_frame", False) and (sh.text_frame.text or "").strip())
            is_pic = st == 13
            is_conn = st == 9
            is_cont = (st == 1 and not is_text and w >= 1.2 and h >= 0.55) or sh.name.endswith("::frame")
            # Capture picture crop as a normalized visible-window (u, v, cw, ch).
            # For non-pictures we leave the default (0, 0, 1, 1) = full frame.
            crop_u, crop_v, crop_cw, crop_ch = window(sh) if is_pic else (0, 0, 1, 1)
            result.append(
                FlattenedShape(
                    shape=sh,
                    shape_id=int(sh.shape_id),
                    name=sh.name or "",
                    x=x,
                    y=y,
                    w=w,
                    h=h,
                    rotation_deg=rot,
                    obb_x0=ox0,
                    obb_y0=oy0,
                    obb_x1=ox1,
                    obb_y1=oy1,
                    z_order=z_counter,
                    is_text=is_text,
                    is_picture=is_pic,
                    is_connector=is_conn,
                    is_container=is_cont,
                    crop_u=crop_u,
                    crop_v=crop_v,
                    crop_w=crop_cw,
                    crop_h=crop_ch,
                )
            )
            z_counter += 1

    walk(slide.shapes, 0.0, 0.0, 1.0, 1.0, 0.0)
    # python-pptx skips AlternateContent. A native model has one raster
    # fallback with the same shape id, name and transformed viewport.
    from pptx.shapes.picture import Picture
    for ac in slide.shapes._spTree.findall("{*}AlternateContent"):
        fallback = ac.find("{*}Fallback/{*}pic")
        if fallback is not None and ac.find(".//{*}model3d") is not None:
            walk([Picture(fallback, slide.shapes)], 0.0, 0.0, 1.0, 1.0, 0.0)
    return result


def _overlap_area(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
    iw = max(0.0, min(a[2], b[2]) - max(a[0], b[0]))
    ih = max(0.0, min(a[3], b[3]) - max(a[1], b[1]))
    return iw * ih


def _estimate_text_overflow(sh) -> tuple[bool, float, float]:
    """Heuristically estimate if wrapped text exceeds textbox height."""
    if not getattr(sh, "has_text_frame", False):
        return False, 0.0, 0.0
    txt = (sh.text_frame.text or "").strip()
    if not txt:
        return False, 0.0, 0.0
    box_w = max(0.2, sh.width / EMU)
    box_h = max(0.1, sh.height / EMU)
    total_h = 0.0
    for para in sh.text_frame.paragraphs:
        p_txt = para.text or ""
        sizes = [r.font.size.pt for r in para.runs if r.font.size is not None]
        pt = max(sizes) if sizes else 14.0
        # Weighted char width: CJK ~ 1.0 em, Latin ~ 0.56 em
        eff_units = sum(1.02 if ord(ch) > 127 else 0.56 for ch in p_txt) or 1.0
        chars_per_line_in = max(0.5, box_w * 72.0 / pt)
        lines = max(1, math.ceil(eff_units / chars_per_line_in))
        ls = para.line_spacing if isinstance(para.line_spacing, (int, float)) else 1.2
        total_h += lines * (pt / 72.0) * float(ls)
    return total_h > box_h * 1.28 + 0.12, total_h, box_h


def audit_structure(
    pptx_path: str | Path,
    policy: ExemptionPolicy | None = None,
) -> dict[str, Any]:
    """Run Tier 1 structural, OOXML, geometry, and Morph trajectory audit on a `.pptx`."""
    p = Path(pptx_path).resolve()
    findings: list[AuditFinding] = []

    def unreadable(code, message):
        findings.append(AuditFinding(1, code, "error", "deterministic", None, message))
        return {
            "pptx": str(p), "tier": 1, "passed": False, "verification_level": "unverified",
            "errors": sum(f.severity == "error" for f in findings),
            "warnings": sum(f.severity == "warning" for f in findings), "slides": 0,
            "findings": [f.to_dict() for f in findings],
        }

    if not p.is_file():
        return unreadable("FILE_MISSING", f"File not found: {p}")

    # 1. ZIP & XML well-formedness + embedded image integrity
    try:
        with zipfile.ZipFile(p, "r") as zf:
            bad = zf.testzip()
            if bad is not None:
                findings.append(AuditFinding(1, "ZIP_CORRUPT", "error", "deterministic", None, f"Corrupt ZIP member: {bad}"))
            for name in zf.namelist():
                if name.endswith((".xml", ".rels")):
                    try:
                        etree.fromstring(zf.read(name))
                    except etree.XMLSyntaxError as exc:
                        findings.append(AuditFinding(1, "XML_INVALID", "error", "deterministic", None, f"Malformed XML in {name}: {exc}"))
                elif name.startswith("ppt/media/") and name.lower().endswith((".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp")):
                    try:
                        with Image.open(io.BytesIO(zf.read(name))) as im:
                            im.verify()
                    except Exception as exc:
                        findings.append(AuditFinding(1, "IMAGE_CORRUPT", "error", "deterministic", None, f"Corrupt media image {name}: {exc}"))
    except (OSError, RuntimeError, zipfile.BadZipFile) as exc:
        return unreadable("BAD_PPTX_ZIP", f"Not a valid PPTX archive: {exc}")

    try:
        prs = Presentation(str(p))
        if not prs.slides:
            return unreadable("EMPTY_DECK", "The presentation has no slides")
        deck_meta = read_deck_meta(prs)
        sw, sh = prs.slide_width / EMU, prs.slide_height / EMU
        if min(sw, sh) <= 0:
            raise ValueError("Slide dimensions must be positive")
        # python-pptx resolves some malformed parts only when iterating shapes.
        return _audit_slides(prs, p, policy or ExemptionPolicy(), findings, deck_meta, sw, sh)
    except (KeyError, IndexError, TypeError, AttributeError, ValueError, OSError, ArithmeticError, etree.XMLSyntaxError) as exc:
        return unreadable("BAD_PPTX_PARTS", f"Cannot read presentation parts: {exc}")


def _dominant_pictures(shapes, sw, sh):
    """Large visible images only, excluding off-canvas poses and small logos."""
    hashes = set()
    for item in shapes:
        if not item.is_picture:
            continue
        x0, y0, x1, y1 = item.obb
        w = max(0, min(x1, sw) - max(0, x0))
        h = max(0, min(y1, sh) - max(0, y0))
        if w * h >= 0.5 * sw * sh:
            try:
                hashes.add(item.shape.image.sha1)
            except (KeyError, ValueError, AttributeError, OSError):
                continue
    return hashes


def _is_decor_shape(item) -> bool:
    """Identify thin decorative lines/rules/accents that cannot serve as sole Morph subject."""
    nm = (item.name or "").lower()
    if nm.startswith(("!!anchor_rule", "!!rule", "!!line", "!!deco", "!!divider", "!!chrome")):
        return True
    if not item.is_picture and not item.is_text:
        return min(item.w, item.h) <= 0.14
    return False


def _audit_slides(prs, p, pol, findings, deck_meta, sw, sh):
    fonts_used: set[str] = set()
    slide_shapes: list[list[FlattenedShape]] = []
    slide_transitions = []
    boundary_audit: list[dict[str, Any]] = []

    # 2. Per-slide OOXML, shape bounds, relationships, aspect ratio, fonts, overlaps
    for idx, sl in enumerate(prs.slides):
        snum = idx + 1
        flat = flatten_slide_shapes(sl)
        slide_shapes.append(flat)
        sld_el = sl._element

        # Check duplicate transition / timing nodes
        tr_info = inspect_transition(sl)
        slide_transitions.append(tr_info)
        if tr_info.transition_count > 1:
            findings.append(
                AuditFinding(
                    1,
                    "DUPLICATE_TRANSITION_XML",
                    "error",
                    "deterministic",
                    snum,
                    f"Slide {snum:02d} has {tr_info.transition_count} transition nodes (expected <= 1).",
                    autofixable=True,
                )
            )
        timings = sld_el.findall(qn("p:timing"))
        if len(timings) > 1:
            findings.append(
                AuditFinding(
                    1,
                    "DUPLICATE_TIMING_XML",
                    "error",
                    "deterministic",
                    snum,
                    f"Slide {snum:02d} has {len(timings)} <p:timing> nodes (expected <= 1).",
                    autofixable=True,
                )
            )

        # Dangling animation targets
        valid_ids = {f.shape_id for f in flat}
        # Also include group container shape_ids in case groups are animated directly
        for raw_sh in sl.shapes:
            valid_ids.add(int(raw_sh.shape_id))
        for t_el in timings:
            for sp_tgt in t_el.findall(f".//{{{P_NS}}}spTgt"):
                raw_spid = sp_tgt.get("spid")
                if not raw_spid or not raw_spid.isdigit() or int(raw_spid) not in valid_ids:
                    findings.append(
                        AuditFinding(
                            1,
                            "DANGLING_ANIMATION_TARGET",
                            "error",
                            "deterministic",
                            snum,
                            f"Slide {snum:02d} animation targets missing shape spid={raw_spid!r}.",
                            autofixable=True,
                        )
                    )

        # Duplicate !! names on the same slide
        bang_names = [f.name for f in flat if f.name.startswith("!!")]
        dups = sorted(k for k, cnt in Counter(bang_names).items() if cnt > 1)
        if dups:
            findings.append(
                AuditFinding(
                    1,
                    "DUPLICATE_MORPH_NAME",
                    "error",
                    "deterministic",
                    snum,
                    f"Slide {snum:02d} has duplicate !! anchor names {dups}.",
                    shapes=dups,
                    autofixable=True,
                )
            )

        # Per-shape checks
        for f in flat:
            if f.is_connector:
                if f.w < 0 or f.h < 0 or (f.w <= 0 and f.h <= 0):
                    findings.append(
                        AuditFinding(1, "INVALID_SHAPE_DIM", "error", "deterministic", snum, f"Slide {snum:02d}: connector '{f.name}' has invalid zero/negative length ({f.w:.2f}x{f.h:.2f}).", shapes=[f.name])
                    )
            elif f.w <= 0 or f.h <= 0:
                findings.append(
                    AuditFinding(1, "INVALID_SHAPE_DIM", "error", "deterministic", snum, f"Slide {snum:02d}: '{f.name}' has non-positive size ({f.w:.2f}x{f.h:.2f}).", shapes=[f.name])
                )

            # Font inventory + text overflow
            if getattr(f.shape, "has_text_frame", False):
                for para in f.shape.text_frame.paragraphs:
                    for run in para.runs:
                        if run.font.name:
                            fonts_used.add(run.font.name)
                        rPr = run._r.find(qn("a:rPr"))
                        if rPr is not None:
                            for ftag in ("a:ea", "a:cs"):
                                fel = rPr.find(qn(ftag))
                                if fel is not None and fel.get("typeface"):
                                    fonts_used.add(fel.get("typeface"))
                over, est_h, act_h = _estimate_text_overflow(f.shape)
                if over:
                    findings.append(
                        AuditFinding(
                            1,
                            "TEXT_OVERFLOW_RISK",
                            "warning",
                            "heuristic",
                            snum,
                            f"Slide {snum:02d}: textbox '{f.name}' estimated text height {est_h:.2f}\" > box height {act_h:.2f}\".",
                            shapes=[f.name],
                        )
                    )

            # Picture relationship & aspect ratio integrity
            if f.is_picture:
                try:
                    img = f.shape.image
                    iw, ih = img.size
                    blipFill = f.shape._element.blipFill
                    srcRect = blipFill.find(qn("a:srcRect")) if blipFill is not None else None
                    crop_l = int(srcRect.get("l", "0")) / 100000.0 if srcRect is not None else 0.0
                    crop_r = int(srcRect.get("r", "0")) / 100000.0 if srcRect is not None else 0.0
                    crop_t = int(srcRect.get("t", "0")) / 100000.0 if srcRect is not None else 0.0
                    crop_b = int(srcRect.get("b", "0")) / 100000.0 if srcRect is not None else 0.0
                    eff_w = max(1.0, iw * max(0.05, 1.0 - crop_l - crop_r))
                    eff_h = max(1.0, ih * max(0.05, 1.0 - crop_t - crop_b))
                    nat_ar = eff_w / eff_h
                    ren_ar = max(1e-4, f.w) / max(1e-4, f.h)
                    # A hidden audio control uses a tiny poster, unrelated to visible artwork.
                    audio_icon = f.shape._element.find(".//" + qn("a:audioFile")) is not None and max(f.w, f.h)<0.05
                    if not audio_icon and abs(nat_ar - ren_ar) / nat_ar > 0.18:
                        findings.append(
                            AuditFinding(
                                1,
                                "IMAGE_ASPECT_DISTORTION",
                                "warning",
                                "deterministic",
                                snum,
                                f"Slide {snum:02d}: picture '{f.name}' aspect distorted (natural {nat_ar:.2f} vs rendered {ren_ar:.2f}).",
                                shapes=[f.name],
                            )
                        )
                except Exception as exc:
                    findings.append(
                        AuditFinding(1, "BROKEN_IMAGE_REL", "error", "deterministic", snum, f"Slide {snum:02d}: broken image on '{f.name}': {exc}", shapes=[f.name])
                    )

            # Out-of-bounds / edge straddling check with explicit exemptions
            if f.name.startswith(pol.glow_prefixes):
                continue
            if pol.allow_full_bleed and f.w >= sw * 0.96 and f.h >= sh * 0.35:
                continue
            x0, y0, x1, y1 = f.obb
            strictly_outside = (x1 <= 0.0) or (x0 >= sw) or (y1 <= 0.0) or (y0 >= sh)
            strictly_inside = (x0 >= -0.05) and (x1 <= sw + 0.05) and (y0 >= -0.05) and (y1 <= sh + 0.05)
            if not strictly_outside and not strictly_inside:
                # Check if intentionally occluded underneath a foreground opaque cover
                is_occluded = False
                if pol.allow_occluded_seeds:
                    for other in flat:
                        if other.z_order > f.z_order and not other.is_text:
                            if other.obb_x0 <= x0 and other.obb_y0 <= y0 and other.obb_x1 >= x1 and other.obb_y1 >= y1:
                                is_occluded = True
                                break
                if not is_occluded:
                    findings.append(
                        AuditFinding(
                            1,
                            "EDGE_STRADDLE",
                            "warning",
                            "heuristic",
                            snum,
                            f"Slide {snum:02d}: '{f.name}' straddles canvas edge (OBB {x0:.2f},{y0:.2f}-{x1:.2f},{y1:.2f}).",
                            shapes=[f.name],
                        )
                    )

        # Unintended overlap among visible foreground shapes on same slide
        fg_shapes = [
            f
            for f in flat
            if (f.is_text or f.is_picture)
            and not f.name.startswith(pol.glow_prefixes)
            and "::screen" not in f.name
            and "::glass" not in f.name
            and not (f.w >= sw * 0.92 and f.h >= sh * 0.85)
        ]
        for i in range(len(fg_shapes)):
            for j in range(i + 1, len(fg_shapes)):
                a, b = fg_shapes[i], fg_shapes[j]
                if are_composite_siblings(a.name, b.name, a.obb, b.obb):
                    continue
                inter = _overlap_area(a.obb, b.obb)
                min_area = max(1e-6, min((a.obb_x1 - a.obb_x0) * (a.obb_y1 - a.obb_y0), (b.obb_x1 - b.obb_x0) * (b.obb_y1 - b.obb_y0)))
                if inter / min_area > 0.25:
                    # Exempt occluded seeds covered by a much larger opaque foreground shape
                    lower, upper = (a, b) if a.z_order < b.z_order else (b, a)
                    if pol.allow_occluded_seeds and not upper.is_text and inter / max(1e-6, (lower.obb_x1 - lower.obb_x0) * (lower.obb_y1 - lower.obb_y0)) >= 0.85:
                        continue
                    findings.append(
                        AuditFinding(
                            1,
                            "UNINTENDED_OVERLAP",
                            "warning",
                            "heuristic",
                            snum,
                            f"Slide {snum:02d}: foreground shapes '{a.name}' and '{b.name}' overlap by {inter / min_area:.0%}.",
                            shapes=[a.name, b.name],
                        )
                    )

    # 3. Consecutive slide Morph presence, CJK title ghosting, and trajectory crossing checks
    morph_pairs: list[dict[str, Any]] = []
    direct_entries = []
    for idx in range(len(prs.slides) - 1):
        fa = {f.name: f for f in slide_shapes[idx] if f.name.startswith("!!")}
        fb = {f.name: f for f in slide_shapes[idx + 1] if f.name.startswith("!!")}
        shared = sorted(set(fa) & set(fb))
        heroes = [n for n in shared if not n.startswith(CHROME_PREFIXES)]
        tr_b = slide_transitions[idx + 1]
        if not tr_b.has_visual_effect:
            direct_entries.append({
                "to": idx + 2, "intent": tr_b.cut_intent,
                "after_video": slide_has_video(prs.slides[idx]),
            })

        if heroes:
            morph_pairs.append({"from": idx + 1, "to": idx + 2, "heroes": heroes, "has_morph": tr_b.is_morph, "duration_ms": tr_b.duration_ms})
            # Respect reduced_motion decks and explicit intentional non-Morph transitions (e.g. fade / fade_black)
            if (not tr_b.present and not tr_b.cut_intent and not deck_meta.get("reduced_motion", False)
                    and not slide_has_video(prs.slides[idx])):
                findings.append(
                    AuditFinding(
                        1,
                        "MISSING_MORPH_TRANSITION",
                        "error",
                        "deterministic",
                        idx + 2,
                        f"Slide {idx + 2:02d} shares hero !! anchors {heroes[:5]} with Slide {idx + 1:02d} but has no transition.",
                        shapes=heroes,
                        autofixable=True,
                    )
                )
            elif tr_b.has_visual_effect and not tr_b.is_morph:
                findings.append(
                    AuditFinding(
                        1,
                        "NON_MORPH_TRANSITION_PRESERVED",
                        "info",
                        "deterministic",
                        idx + 2,
                        f"Slide {idx + 2:02d} shares hero !! anchors {heroes[:5]} and explicitly uses '{tr_b.kind}' transition (preserved).",
                        shapes=heroes,
                        autofixable=False,
                    )
                )

        # CJK/Latin Title ghosting check: if both slides name a DIFFERENT title as `!!title` under Morph
        if tr_b.is_morph and "!!title" in fa and "!!title" in fb:
            ta = (fa["!!title"].shape.text_frame.text or "").strip() if getattr(fa["!!title"].shape, "has_text_frame", False) else ""
            tb = (fb["!!title"].shape.text_frame.text or "").strip() if getattr(fb["!!title"].shape, "has_text_frame", False) else ""
            if ta and tb and ta != tb:
                findings.append(
                    AuditFinding(
                        1,
                        "TITLE_GHOSTING_RISK",
                        "warning",
                        "deterministic",
                        idx + 2,
                        f"Slide {idx + 1:02d}->{idx + 2:02d}: different headlines share '!!title' under Morph ('{ta[:18]}' -> '{tb[:18]}'), risking CJK/text stroke ghosting.",
                        shapes=["!!title"],
                        autofixable=True,
                    )
                )

        if tr_b.is_morph:
            is_text_only_over_img = False
            if (heroes and not deck_meta.get("reduced_motion")
                    and all(fa[k].is_text and fb[k].is_text for k in heroes)):
                old = _dominant_pictures(slide_shapes[idx], sw, sh)
                new = _dominant_pictures(slide_shapes[idx + 1], sw, sh)
                if old and new and old.isdisjoint(new):
                    is_text_only_over_img = True
                    findings.append(AuditFinding(
                        1, "TEXT_ONLY_MORPH_OVER_IMAGE_CHANGE", "warning", "needs_visual_review", idx + 2,
                        f"S{idx+1:02d} → S{idx+2:02d}: only text has explicit subject matches "
                        "while the dominant pictures change. Inspect the background at midpoint.",
                        shapes=heroes,
                    ))
            # Detect distinct dual-picture handoff (legacy !!img_out/!!img_in OR run-scoped !!asset_* pairs, zero asset swap)
            def _is_off_canvas(item):
                return item.obb_x1 <= 0.0 or item.obb_x0 >= sw or item.obb_y1 <= 0.0 or item.obb_y0 >= sh

            legacy_dual_pic = (
                any(k.startswith("!!img_out_") for k in fa)
                and any(k.startswith("!!img_in_") for k in fb)
                and any(fa[k].is_picture for k in fa if k.startswith("!!img_out_"))
                and any(fb[k].is_picture for k in fb if k.startswith("!!img_in_"))
            )
            matched_pics = [k for k in heroes if fa[k].is_picture and fb[k].is_picture]
            run_scoped_dual_pic = (
                len(matched_pics) >= 2
                and any(_is_off_canvas(fb[k]) and not _is_off_canvas(fa[k]) for k in matched_pics)
                and any(_is_off_canvas(fa[k]) and not _is_off_canvas(fb[k]) for k in matched_pics)
            )
            has_dual_pic = legacy_dual_pic or run_scoped_dual_pic
            has_crop_pic = any(
                fa[k].is_picture and fb[k].is_picture
                and getattr(fa[k].shape, "image", None) is not None
                and getattr(fb[k].shape, "image", None) is not None
                and fa[k].shape.image.sha1 == fb[k].shape.image.sha1
                and (
                    (fa[k].shape.crop_left, fa[k].shape.crop_top, fa[k].shape.crop_right, fa[k].shape.crop_bottom)
                    != (fb[k].shape.crop_left, fb[k].shape.crop_top, fb[k].shape.crop_right, fb[k].shape.crop_bottom)
                )
                for k in heroes
            )
            decor_only = bool(heroes) and all(_is_decor_shape(fa[k]) and _is_decor_shape(fb[k]) for k in heroes)
            if decor_only and not deck_meta.get("reduced_motion") and not has_dual_pic:
                findings.append(AuditFinding(
                    1, "DECOR_ONLY_MORPH", "warning", "needs_visual_review", idx + 2,
                    f"S{idx+1:02d} → S{idx+2:02d}: Morph matches only decorative shapes {heroes[:4]} without any content subject.",
                    shapes=heroes,
                ))
            b_cat = (
                "morph_text_only_over_image_change" if is_text_only_over_img
                else "morph_dual_picture" if has_dual_pic
                else "morph_crop" if has_crop_pic
                else "morph_decor_only" if decor_only
                else "morph_subject"
            )
            boundary_audit.append({
                "from_slide": idx + 1,
                "to_slide": idx + 2,
                "primary_kind": tr_b.kind,
                "category": b_cat,
                "has_compat_fallback": tr_b.kind != "fade" and tr_b.present,
                "matched_heroes": list(heroes),
                "decor_only": decor_only,
            })
            swapped_pics: list[str] = []
            for nm in heroes:
                sa_item, sb_item = fa[nm], fb[nm]
                if not (sa_item.is_picture and sb_item.is_picture):
                    continue
                try:
                    if sa_item.shape.image.sha1 != sb_item.shape.image.sha1:
                        swapped_pics.append(nm)
                except Exception:
                    pass
            if swapped_pics:
                findings.append(
                    AuditFinding(
                        1,
                        "MORPH_IMAGE_ASSET_SWAP",
                        "warning",
                        "deterministic",
                        idx + 2,
                        f"Slide {idx + 1:02d}->{idx + 2:02d}: Morph-matched picture(s) {swapped_pics[:4]} changed underlying image asset. Inspect the midpoint for crossfade ghosting.",
                        shapes=swapped_pics,
                    )
                )

            for group in trajectory_conflicts(fa, fb, heroes, sw, sh):
                names = sorted({n for pair in group["pairs"] for n in pair["objects"]})
                findings.append(AuditFinding(
                    1, "MORPH_TRAJECTORY_CROSSING", "warning", "heuristic", idx + 2,
                    f"Morph S{idx+1:02d}→S{idx+2:02d} may overlap in motion ({len(group['pairs'])} pairs).",
                    shapes=names, details=group,
                ))
        else:
            b_cat = (
                "fade_reduced_motion" if (tr_b.kind == "fade" and deck_meta.get("reduced_motion"))
                else "fade_page" if tr_b.kind == "fade"
                else "static_cut"
            )
            boundary_audit.append({
                "from_slide": idx + 1,
                "to_slide": idx + 2,
                "primary_kind": tr_b.kind,
                "category": b_cat,
                "has_compat_fallback": False,
                "matched_heroes": list(heroes),
                "decor_only": False,
            })

    # Count only the primary transition into each page. Morph's legacy
    # fallback often contains a fade even when PowerPoint plays a Morph.
    incoming = slide_transitions[1:]
    fades = [i for i, tr in enumerate(incoming, 2) if tr.kind == "fade"]
    streak = longest = 0
    for tr in incoming:
        streak = streak + 1 if tr.kind == "fade" else 0
        longest = max(longest, streak)
    mix = {"boundaries": len(incoming), "fade_targets": fades,
           "longest_fade_run": longest, "morph_count": sum(tr.is_morph for tr in incoming)}
    if (not deck_meta.get("reduced_motion") and
            (longest >= 4 or (len(incoming) >= 6 and len(fades) * 2 > len(incoming)))):
        findings.append(AuditFinding(
            1, "REPEATED_PAGE_FADES", "warning", "needs_visual_review", None,
            f"Primary fades on {len(fades)}/{len(incoming)} boundaries "
            f"(longest run {longest}, incoming slides {fades}). Review pacing. "
            "Carry the same subject by cropping or repositioning, or confirm quiet motion is intentional.",
            details=mix,
        ))

    replica_info = inspect_replicas(prs)
    for rf in replica_info.get("findings", []):
        findings.append(
            AuditFinding(
                1,
                rf["code"],
                rf["severity"],
                rf.get("certainty", "deterministic"),
                rf.get("slide"),
                rf["message"],
                shapes=rf.get("shapes", []),
                autofixable=bool(rf.get("autofixable", False)),
            )
        )

    errors = sum(1 for f in findings if f.severity == "error")
    warnings = sum(1 for f in findings if f.severity == "warning")
    return {
        "pptx": str(p),
        "tier": 1,
        "verification_level": "structural_xml",
        "composition_mode": deck_meta.get("composition_mode", "unknown"),
        "layout_evidence": layout_evidence(prs),
        "replica_sync": replica_info,
        "slides": len(prs.slides),
        "canvas_in": [round(sw, 3), round(sh, 3)],
        "fonts_used": sorted(fonts_used),
        "morph_pairs": morph_pairs,
        "transition_mix": mix,
        "boundary_audit": boundary_audit,
        "direct_entries": direct_entries,
        "errors": errors,
        "warnings": warnings,
        "passed": errors == 0,
        "findings": [f.to_dict() for f in findings],
    }
