"""PRISM: extract a shared visual from UI screenshots and stage native PowerPoint relays."""

from __future__ import annotations

import math
import re
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path

import numpy as np
from PIL import Image
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

from .exceptions import InvalidParameterError
from .motion_timeline import EasingCurve, MotionTimeline, TimelineAction, TimingRelation


@dataclass
class Region:
    bounds: tuple[float, float, float, float]
    aspect: float
    pixels: np.ndarray
    source: str


def _box(values):
    if (
        not isinstance(values, (list, tuple))
        or len(values) != 4
        or not all(isinstance(v, (float, int)) and math.isfinite(v) for v in values)
        or min(values[:2]) < 0
        or min(values[2:]) <= 0
        or max(values[0] + values[2], values[1] + values[3]) > 1.000001
    ):
        raise InvalidParameterError("Use a normalized UI box [left, top, width, height] within the screenshot")
    return tuple(values)


def _components(image):
    """Bound the search cost. Find substantial, contiguous colorful tiles on neutral UI."""
    scale = min(1.0, 300 / max(image.size))
    w, h = [max(1, round(length * scale)) for length in image.size]
    rgb = np.asarray(image.resize((w, h), Image.Resampling.BOX), dtype=np.int16)
    mask = (np.ptp(rgb, axis=2) > 44) & (rgb.max(axis=2) > 76)
    for y, x in zip(*np.nonzero(mask)):
        if not mask[y, x]:
            continue
        left = r = int(x)
        u = b = int(y)
        mask[y, x] = False
        pending = [(left, u)]
        count = 0
        while pending:
            a, c = pending.pop()
            count += 1
            left, r, u, b = min(left, a), max(r, a), min(u, c), max(b, c)
            for i, j in ((a - 1, c), (a + 1, c), (a, c - 1), (a, c + 1)):
                if 0 <= i < w and 0 <= j < h and mask[j, i]:
                    mask[j, i] = False
                    pending.append((i, j))
        width, height = r + 1 - left, b + 1 - u
        if min(width, height) >= 12 and 0.018 <= width * height / (w * h) <= 0.94 and count >= width * height * 0.68:
            yield left / w, u / h, width / w, height / h


def candidates(path, region=None):
    with Image.open(path) as raw:
        im = raw.convert("RGB")
    result = []
    for box in [_box(region)] if region is not None else _components(im):
        x, y, w, h = box
        pixels = (round(x * im.width), round(y * im.height), round((x + w) * im.width), round((y + h) * im.height))
        if pixels[0] == pixels[2] or pixels[1] == pixels[3]:
            raise InvalidParameterError("UI region has no pixels")
        crop = im.crop(pixels)
        thumb = np.asarray(crop.resize((32, 32), Image.Resampling.BOX), dtype=np.float32)
        if thumb[2:-2, 2:-2].std(axis=(0, 1)).mean() < 12:
            continue
        result.append(Region(box, crop.width / crop.height, thumb, "hint" if region is not None else "auto"))
    return result


def match(left, right):
    """Use appearance, scale-independent shape and an ambiguity margin, never just a filename."""
    options = []
    for a in left:
        for b in right:
            if abs(math.log(a.aspect / b.aspect)) > 0.085:
                continue
            error = np.abs(a.pixels - b.pixels)[2:-2, 2:-2]
            if error.mean() > 9 or np.percentile(error, 90) > 24:
                continue
            x = min(a.bounds[2] * a.bounds[3], b.bounds[2] * b.bounds[3])
            options.append((float(error.mean()), x, a, b))
    for score, area, a, b in sorted(options, key=lambda v: -v[1]):
        if any((a is c) != (b is d) and cost < score + 3 for cost, _, c, d in options):
            continue
        return a, b, round(score, 3)
    return None


def _edges_gray(rgb: np.ndarray) -> np.ndarray:
    gray = rgb.mean(axis=2)
    return np.maximum(
        np.abs(np.diff(gray, axis=0, append=gray[-1:])),
        np.abs(np.diff(gray, axis=1, append=gray[:, -1:])),
    )


def _local_refresh(ea: np.ndarray, eb: np.ndarray) -> bool:
    """A few changed glyphs can disappear in a whole-screen registration score."""
    # Count unmatched, high-contrast strokes in 16px windows at 8px intervals.
    # Smooth wallpaper parallax can change brightness without changing text edges.
    delta = np.abs(ea - eb) > 90
    h, w = delta.shape
    padded = np.pad(delta, ((0, -h % 8), (0, -w % 8)))
    blocks = padded.reshape(padded.shape[0] // 8, 8, -1, 8).sum(axis=(1, 3))
    windows = blocks[:-1, :-1] + blocks[1:, :-1] + blocks[:-1, 1:] + blocks[1:, 1:]
    return bool(np.any(windows >= 10))


def _register_vertical_scroll(
    path_a: str | Path,
    path_b: str | Path,
    *,
    region_a: tuple[float, float, float, float] | None = None,
    region_b: tuple[float, float, float, float] | None = None,
) -> dict | None:
    """Register two same-size UI screenshots under pure vertical scrolling.

    Returns registration metadata (including optional stationary top/bottom chrome heights
    and vertical shift ``dy`` in pixels where ``b[y] ≈ a[y + dy]``), or ``None`` if the pair
    cannot be reliably stitched (different aspect ratios, horizontal move, flat screen,
    cross-page jump, or heavy local UI refresh).
    """
    with Image.open(path_a) as raw_a, Image.open(path_b) as raw_b:
        if raw_a.size != raw_b.size:
            return None
        w, h = raw_a.size
        if min(w, h) < 48:
            return None
        # Some mobile capture tools always write an alpha channel, even
        # when every pixel is opaque. Only reject actual transparency.
        for image in (raw_a, raw_b):
            if "A" in image.getbands() or "transparency" in image.info:
                if image.convert("RGBA").getchannel("A").getextrema()[0] < 255:
                    return None
        arr_a = np.asarray(raw_a.convert("RGB"), dtype=np.float32)
        arr_b = np.asarray(raw_b.convert("RGB"), dtype=np.float32)

    row_diff = np.abs(arr_a - arr_b).mean(axis=(1, 2))
    row_p90 = np.percentile(np.abs(arr_a - arr_b).mean(axis=2), 90, axis=1)

    # Detect optional stationary top/bottom chrome bars (only if textured & capped < 25% height)
    cap = max(0, int(h * 0.25))
    top_y = 0
    while top_y < cap and row_diff[top_y] < 3.5 and row_p90[top_y] < 12.0:
        top_y += 1
    if top_y > 0 and (top_y < 8 or arr_a[:top_y].std() < 6.0):
        top_y = 0

    bot_count = 0
    while bot_count < cap and row_diff[h - 1 - bot_count] < 3.5 and row_p90[h - 1 - bot_count] < 12.0:
        bot_count += 1
    if bot_count > 0 and (bot_count < 8 or arr_a[h - bot_count :].std() < 6.0):
        bot_count = 0
    bot_y = h - bot_count

    scroll_h = bot_y - top_y
    if scroll_h < max(40, int(h * 0.45)):
        return None

    sa = arr_a[top_y:bot_y]
    sb = arr_b[top_y:bot_y]
    min_dy = max(4, int(round(scroll_h * 0.04)))
    max_dy = int(round(scroll_h * 0.65))
    if max_dy <= min_dy:
        return None

    # Coarse search on downsampled grayscale (~160px wide) for speed
    ds = max(1, w // 160)
    ca = sa[::ds, ::ds].mean(axis=2)
    cb = sb[::ds, ::ds].mean(axis=2)
    ch = ca.shape[0]
    c_min = max(1, min_dy // ds)
    c_max = min(ch - max(10, int(ch * 0.35)), max_dy // ds)
    if c_max <= c_min:
        return None

    best_score = float("inf")
    best_cdy = 0
    for cdy in range(-c_max, c_max + 1):
        if abs(cdy) < c_min:
            continue
        if cdy > 0:
            err = float(np.abs(ca[cdy:] - cb[:-cdy]).mean())
        else:
            d = -cdy
            err = float(np.abs(ca[:-d] - cb[d:]).mean())
        if err < best_score:
            best_score = err
            best_cdy = cdy

    if best_cdy == 0:
        return None

    # Fine search ±ds*2 at full resolution
    est_dy = best_cdy * ds
    lo_dy = max(-max_dy, est_dy - max(4, ds * 2))
    hi_dy = min(max_dy, est_dy + max(4, ds * 2))
    dy = est_dy
    best_err = float("inf")
    for cand in range(lo_dy, hi_dy + 1):
        if abs(cand) < min_dy:
            continue
        if cand > 0:
            if scroll_h - cand < int(scroll_h * 0.35):
                continue
            ov_err = float(np.abs(sa[cand:] - sb[:-cand]).mean())
        else:
            d = -cand
            if scroll_h - d < int(scroll_h * 0.35):
                continue
            ov_err = float(np.abs(sa[:-d] - sb[d:]).mean())
        if ov_err < best_err:
            best_err = ov_err
            dy = cand

    if abs(dy) < min_dy:
        return None

    # Respect ui_region hints when both sides provide a coherent vertical displacement
    if region_a is not None and region_b is not None:
        dx_hint = abs((region_a[0] - region_b[0]) * w)
        dy_hint = (region_a[1] - region_b[1]) * h
        if dx_hint <= 3.0 and abs(dy_hint) >= min_dy and abs(dy - dy_hint) > max(8.0, 0.025 * h):
            return None

    # Reject static chrome false positives: verify chrome band really stays fixed better than scrolling
    if top_y > 0:
        fixed_err = float(np.abs(arr_a[:top_y] - arr_b[:top_y]).mean())
        if dy > 0 and top_y + dy <= h:
            scroll_err = float(np.abs(arr_a[dy : dy + top_y] - arr_b[:top_y]).mean())
            if scroll_err < fixed_err + 2.0:
                top_y = 0
    if bot_count > 0:
        fixed_err = float(np.abs(arr_a[bot_y:] - arr_b[bot_y:]).mean())
        if dy > 0 and bot_y - dy >= 0:
            scroll_err = float(np.abs(arr_a[bot_y:] - arr_b[bot_y - dy : h - dy]).mean())
            if scroll_err < fixed_err + 2.0:
                bot_y = h
                bot_count = 0

    scroll_h = bot_y - top_y
    sa, sb = arr_a[top_y:bot_y], arr_b[top_y:bot_y]
    if dy > 0:
        ov_a, ov_b = sa[dy:], sb[:-dy]
    else:
        d = -dy
        ov_a, ov_b = sa[:-d], sb[d:]

    ov_h = ov_a.shape[0]
    if ov_h < max(24, int(scroll_h * 0.35)):
        return None

    diff = np.abs(ov_a - ov_b).mean(axis=2)
    mean_err = float(diff.mean())
    median_err = float(np.median(diff))
    inlier_frac = float((diff < 12.0).mean())
    err_zero = float(np.abs(sa - sb).mean())

    # Overlap must have real texture (prevent flat-background false stitching)
    ea, eb = _edges_gray(ov_a), _edges_gray(ov_b)
    if float(ea.mean()) < 2.2 or float(ov_a.std()) < 15.0:
        return None

    # Strict global registration accuracy & clear improvement over static overlay
    if median_err > 5.0 or mean_err > 10.0 or inlier_frac < 0.72:
        return None
    if mean_err >= 0.55 * err_zero or (err_zero - mean_err) < 6.0:
        return None

    # Reject horizontal pan/misalignment: dx=0 must clearly beat shifted dx
    for dx in (-8, -4, 4, 8):
        if w <= abs(dx) + 8:
            continue
        if dx > 0:
            s_err = float(np.abs(ov_a[:, dx:] - ov_b[:, :-dx]).mean())
        else:
            s_err = float(np.abs(ov_a[:, :dx] - ov_b[:, -dx:]).mean())
        if s_err <= mean_err + 0.5:
            return None

    # Reject local refresh / popup / cross-page differences using edge agreement
    strong = (ea > 35.0) | (eb > 35.0)
    if strong.sum() < 40:
        return None
    agree = np.abs(ea - eb) <= 35.0
    edge_agreement = float(agree[strong].mean())
    if edge_agreement < 0.85 or _local_refresh(ea, eb):
        return None
    # Check interior grid patches for localized popups or refreshed charts
    # (exclude the outer 24px border rows/cols where scrolling backdrop edge effects live)
    gy0 = min(24, ov_h // 10)
    gx0 = min(24, w // 10)
    core_s = strong[gy0 : ov_h - gy0, gx0 : w - gx0]
    core_ag = agree[gy0 : ov_h - gy0, gx0 : w - gx0]
    if core_s.size > 0:
        th, tw = max(1, core_s.shape[0] // 6), max(1, core_s.shape[1] // 3)
        for r in range(6):
            for c in range(3):
                ts = core_s[r * th : (r + 1) * th, c * tw : (c + 1) * tw]
                ta = core_ag[r * th : (r + 1) * th, c * tw : (c + 1) * tw]
                if ts.sum() >= 200 and float((~ta[ts]).mean()) > 0.48:
                    return None

    return {
        "w": w,
        "h": h,
        "top_y": top_y,
        "bot_y": bot_y,
        "scroll_h": scroll_h,
        "dy": int(dy),
        "mean_err": round(mean_err, 3),
        "median_err": round(median_err, 3),
        "inlier_frac": round(inlier_frac, 3),
        "edge_agreement": round(edge_agreement, 3),
    }


def _stitch_scroll_chain(paths: list[Path], regs: list[dict]) -> dict | None:
    """Stitch a verified same-direction vertical scroll chain into one lossless PNG strip."""
    if not paths or not regs or len(regs) != len(paths) - 1:
        return None
    w, h = regs[0]["w"], regs[0]["h"]
    # Only rows stationary across *every* pair can be reused as fixed chrome.
    top_y = min(r["top_y"] for r in regs)
    bot_y = max(r["bot_y"] for r in regs)
    scroll_h = bot_y - top_y
    if scroll_h < max(40, int(h * 0.45)):
        return None
    # Require consistent scroll direction across the entire chain
    signs = {1 if r["dy"] > 0 else -1 for r in regs}
    if len(signs) != 1:
        return None
    direction = next(iter(signs))

    # Compute each frame's top offset inside the canonical strip coordinate system
    raw_offsets = [0]
    for r in regs:
        raw_offsets.append(raw_offsets[-1] + r["dy"])
    min_off = min(raw_offsets)
    offsets = [o - min_off for o in raw_offsets]
    strip_h = max(offsets) + scroll_h
    if strip_h > int(h * 4.5):
        return None

    frames = []
    for path in paths:
        with Image.open(path) as raw:
            frame = np.asarray(raw.convert("RGB"), dtype=np.uint8)
        if not frames:
            im0 = frame
        else:
            # Fixed bars are taken from the first screenshot for the entire
            # chain. Never substitute them for a refreshed counter or status.
            for band in (slice(0, top_y), slice(bot_y, h)):
                if frame[band].size and np.any(np.abs(
                    frame[band].astype(np.int16) - im0[band]
                ).mean(axis=2) > 60):
                    return None
        frames.append(frame[top_y:bot_y])

    # Order frames in increasing vertical offset order for clean seam placement
    order = sorted(range(len(frames)), key=lambda i: offsets[i])
    canvas = np.zeros((strip_h, w, 3), dtype=np.float32)
    first_i = order[0]
    canvas[offsets[first_i] : offsets[first_i] + scroll_h] = frames[first_i].astype(np.float32)

    for prev_i, cur_i in zip(order, order[1:]):
        y_prev_end = offsets[prev_i] + scroll_h
        y_cur_start = offsets[cur_i]
        ov_len = y_prev_end - y_cur_start
        cur_f = frames[cur_i].astype(np.float32)
        if ov_len < 16:
            canvas[y_cur_start : y_cur_start + scroll_h] = cur_f
            continue
        ov_existing = canvas[y_cur_start:y_prev_end]
        ov_new = cur_f[:ov_len]
        if _local_refresh(_edges_gray(ov_existing), _edges_gray(ov_new)):
            return None
        row_err = np.abs(ov_existing - ov_new).mean(axis=(1, 2))
        ksize = min(17, max(3, ov_len // 6))
        if ksize % 2 == 0:
            ksize += 1
        kernel = np.ones(ksize, dtype=np.float32) / ksize
        smoothed = np.convolve(row_err, kernel, mode="valid")
        pad = min(24, max(0, (len(smoothed) - 4) // 2))
        if pad > 0 and len(smoothed) > 2 * pad:
            seam_local = int(np.argmin(smoothed[pad:-pad])) + pad + ksize // 2
        else:
            seam_local = int(np.argmin(smoothed)) + ksize // 2
        half_f = min(8, seam_local, ov_len - seam_local)
        if half_f > 0:
            lo = seam_local - half_f
            hi = seam_local + half_f
            alpha = np.linspace(0.0, 1.0, hi - lo, dtype=np.float32)[:, None, None]
            canvas[y_cur_start + lo : y_cur_start + hi] = (
                ov_existing[lo:hi] * (1.0 - alpha) + ov_new[lo:hi] * alpha
            )
            canvas[y_cur_start + hi : y_cur_start + scroll_h] = cur_f[hi:]
        else:
            canvas[y_cur_start + seam_local : y_cur_start + scroll_h] = cur_f[seam_local:]

    strip_buf = BytesIO()
    Image.fromarray(np.clip(canvas + 0.5, 0, 255).astype(np.uint8), mode="RGB").save(
        strip_buf, format="PNG", compress_level=3
    )
    top_bytes = None
    if top_y > 0:
        tbuf = BytesIO()
        Image.fromarray(im0[:top_y], mode="RGB").save(tbuf, format="PNG", compress_level=3)
        top_bytes = tbuf.getvalue()
    bot_bytes = None
    if bot_y < h:
        bbuf = BytesIO()
        Image.fromarray(im0[bot_y:], mode="RGB").save(bbuf, format="PNG", compress_level=3)
        bot_bytes = bbuf.getvalue()

    return {
        "png_bytes": strip_buf.getvalue(),
        "strip_h": strip_h,
        "full_w": w,
        "full_h": h,
        "top_y": top_y,
        "bot_y": bot_y,
        "scroll_h": scroll_h,
        "offsets": offsets,
        "direction": direction,
        "top_bytes": top_bytes,
        "bot_bytes": bot_bytes,
    }


def place_scroll_strip(stage, gate):
    """Place a single shared lossless scroll strip with native OOXML srcRect crop window."""
    info = stage.ui_scroll
    actor = info["actor"]
    ox, oy, width, height = gate
    full_h = info["full_h"]
    top_y = info["top_y"]
    bot_y = info["bot_y"]
    scroll_h = info["scroll_h"]
    strip_h = info["strip_h"]
    off_y = info["offset_y"]

    scroll_gate = (
        ox,
        oy + height * (top_y / full_h),
        width,
        height * (scroll_h / full_h),
    )
    pic = stage.slide.shapes.add_picture(BytesIO(info["png_bytes"]), *(Inches(v) for v in scroll_gate))
    pic.name = actor
    pic.crop_left = 0.0
    pic.crop_right = 0.0
    pic.crop_top = off_y / strip_h
    pic.crop_bottom = (strip_h - off_y - scroll_h) / strip_h

    if info["top_bytes"] is not None:
        t_gate = (ox, oy, width, height * (top_y / full_h))
        t_pic = stage.slide.shapes.add_picture(BytesIO(info["top_bytes"]), *(Inches(v) for v in t_gate))
        t_pic.name = f"!!shell_{actor[2:]}_top::screen"
    if info["bot_bytes"] is not None:
        b_gate = (ox, oy + height * (bot_y / full_h), width, height * ((full_h - bot_y) / full_h))
        b_pic = stage.slide.shapes.add_picture(BytesIO(info["bot_bytes"]), *(Inches(v) for v in b_gate))
        b_pic.name = f"!!shell_{actor[2:]}_bot::screen"

    return pic, scroll_gate


def prepare(stages, plan, *, interface_only=False):
    """Find a single consistent focus per slide before drawing. Leave existing full-image moves intact."""
    if plan.motion_intensity.value == "minimal":
        return
    cache = {}
    active = {}
    layouts = ("interface",) if interface_only else ("device_showcase", "full_bleed", "interface")
    for i, (left, right, beat) in enumerate(zip(stages, stages[1:], plan.storyboard)):
        if any(s.content.relay_scan is not None or s.content.relay_turn is not None for s in (left, right)):
            continue
        if left.content.ui_lens or right.content.ui_lens:
            continue
        if beat.reason != "new_subject" or any(s.content.must_be_static for s in (left, right)):
            continue
        if any(
            len(s.content.assets) != 1 or s.spec.layout not in layouts
            for s in (left, right)
        ):
            continue
        # Splitting a screenshot cannot consume a full-image handoff on an adjacent edge.
        if any(
            any(k.startswith("!!asset_") for k in plan.storyboard[j].persisting_actors)
            for j in (i - 1, i + 1)
            if 0 <= j < len(plan.storyboard)
        ):
            continue

        def options(s):
            key = (Path(s.content.assets[0]), tuple(s.content.ui_region) if s.content.ui_region is not None else None)
            if key not in cache:
                cache[key] = candidates(*key)
            return cache[key]

        found = match([active[i][1]] if i in active else options(left), options(right))
        if not found:
            continue
        a, b, error = found
        actor = active[i][0] if i in active else f"!!prism_{i + 1:03d}"
        active[i], active[i + 1] = (actor, a), (actor, b)
        for stage, region in ((left, a), (right, b)):
            stage.ui = (actor, region.bounds)
            stage.spec.visual_hero = actor
            stage.spec.subjects[0] = actor
        beat.persisting_actors.append(actor)
        beat.handoff_actor = actor
        beat.transition_kind = "morph"
        beat.duration_ms = {"balanced": 670, "cinematic": 920, "showcase": 1040}[plan.motion_intensity.value]
        beat.recommended_transition = (
            "ui_element_extraction" if b.bounds[2] > a.bounds[2] else "ui_element_reintegration"
        )
        beat.reason = "prism_region"
        plan.prism_matches.append(
            dict(
                from_slide=i + 1,
                to_slide=i + 2,
                actor=actor,
                source=a.source,
                target=b.source,
                start=a.bounds,
                end=b.bounds,
                rgb_error=error,
            )
        )

    for left, right, beat in zip(stages, stages[1:], plan.storyboard):
        if left.ui or right.ui:
            beat.prev_hero, beat.next_hero = left.spec.visual_hero, right.spec.visual_hero
            beat.exiting_actors = [a for a in left.spec.subjects if a not in beat.persisting_actors]
            beat.entering_actors = [a for a in right.spec.subjects if a not in beat.persisting_actors]

    # Upgrade contiguous same-layout interface chains to a single shared lossless scroll strip
    # when every consecutive screenshot pair passes strict vertical-scroll registration.
    chains: list[list[int]] = []
    idx = 0
    while idx < len(stages) - 1:
        if stages[idx].ui and stages[idx + 1].ui and stages[idx].ui[0] == stages[idx + 1].ui[0]:
            actor = stages[idx].ui[0]
            chain = [idx]
            j = idx + 1
            while j < len(stages) and stages[j].ui and stages[j].ui[0] == actor:
                chain.append(j)
                j += 1
            chains.append(chain)
            idx = j
        else:
            idx += 1

    for chain in chains:
        if any(stages[k].spec.layout != "interface" or stages[k].content.ui_panel or stages[k].content.ui_lens for k in chain):
            continue
        paths = [Path(stages[k].content.assets[0]) for k in chain]
        regs = []
        ok_chain = True
        for a_i, b_i in zip(chain, chain[1:]):
            reg = _register_vertical_scroll(
                stages[a_i].content.assets[0],
                stages[b_i].content.assets[0],
                region_a=stages[a_i].content.ui_region,
                region_b=stages[b_i].content.ui_region,
            )
            if reg is None:
                ok_chain = False
                break
            regs.append(reg)
        if not ok_chain:
            continue
        stitched = _stitch_scroll_chain(paths, regs)
        if stitched is None:
            continue
        actor = stages[chain[0]].ui[0]
        for pos, k in enumerate(chain):
            stages[k].ui_scroll = {
                "actor": actor,
                "png_bytes": stitched["png_bytes"],
                "strip_h": stitched["strip_h"],
                "full_w": stitched["full_w"],
                "full_h": stitched["full_h"],
                "top_y": stitched["top_y"],
                "bot_y": stitched["bot_y"],
                "scroll_h": stitched["scroll_h"],
                "offset_y": stitched["offsets"][pos],
                "top_bytes": stitched["top_bytes"],
                "bot_bytes": stitched["bot_bytes"],
            }
        # Record scroll_strip mode in prism_matches and keep beat action accurate
        edge_set = {(a_i + 1, b_i + 1): reg for (a_i, b_i), reg in zip(zip(chain, chain[1:]), regs)}
        for rec in plan.prism_matches:
            pair_key = (rec["from_slide"], rec["to_slide"])
            if pair_key in edge_set:
                reg = edge_set[pair_key]
                rec["mode"] = "scroll_strip"
                rec["shift_px"] = reg["dy"]
                rec["registration_err"] = reg["mean_err"]
                rec["edge_agreement"] = reg["edge_agreement"]
                beat = plan.storyboard[pair_key[0] - 1]
                beat.recommended_transition = "continuous_vertical_scroll"
                beat.reason = "prism_scroll"


def split_picture(stage, path, gate):
    """Use independent rasters. Morph interpolates srcRect on different full screens, exposing unrelated pixels."""
    actor, (x, y, w, h) = stage.ui
    ox, oy, width, height = gate
    with Image.open(path) as raw:
        frame = raw.convert("RGBA" if "A" in raw.getbands() else "RGB")
    iw, ih = frame.size
    lft, top, right, bottom = bounds = round(x * iw), round(y * ih), round((x + w) * iw), round((y + h) * ih)
    tile = frame.crop(bounds)
    border = [
        (lft, top - 4, right, top - 3),
        (lft, bottom + 3, right, bottom + 4),
        (lft - 4, top, lft - 3, bottom),
        (right + 3, top, right + 4, bottom),
    ]
    edges = [
        np.asarray(frame.crop(coords)).reshape(-1, len(frame.getbands()))
        for coords in border
        if coords[0] >= 0 and coords[1] >= 0 and coords[2] <= iw and coords[3] <= ih
    ]
    fill = tuple(map(int, np.median(np.concatenate(edges), axis=0))) if edges else frame.getpixel((0, 0))
    frame.paste(fill, bounds)

    def place(bitmap, box, name):
        stream = BytesIO()
        bitmap.save(stream, format="PNG", compress_level=2)
        pic = stage.slide.shapes.add_picture(stream, *(Inches(n) for n in box))
        pic.name = name

    panel = stage.content.ui_panel
    if panel and ih > iw:
        backing = f"!!shell_{panel['id']}::screen"
    elif stage.spec.layout == "interface" and not panel:
        # Match only the same relay in the same viewport. Separate names make
        # PowerPoint fade through the slide background as the control moves.
        viewport = "_".join(str(Inches(n)) for n in gate)
        backing = f"!!shell_{actor[2:]}_{viewport}::screen"
    else:
        backing = f"prism_{stage.spec.slide_index}::screen"
    place(frame, gate, backing)
    box = (ox + width * lft / iw, oy + height * top / ih, width * (right - lft) / iw, height * (bottom - top) / ih)
    place(tile, box, actor)
    stage.boxes[actor] = box


def validate_ui(c):
    if not isinstance(c.ui_pace, (int, float)) or not 0.5 <= c.ui_pace <= 2:
        raise InvalidParameterError("ui_pace must be between 0.5 and 2")
    if c.ui_region is None and c.ui_tap is None and c.ui_input is None and c.ui_panel is None:
        return
    if len(c.assets) != 1 or c.content_kind.strip().lower() not in ("interface", "screen", "device"):
        raise InvalidParameterError("UI cues require one interface, screen or device screenshot")
    if c.ui_panel is not None:
        panel = c.ui_panel
        if not isinstance(panel, dict) or not re.fullmatch(r"[a-zA-Z0-9_-]{1,48}", str(panel.get("id", ""))):
            raise InvalidParameterError("Supply a short panel id")
        _box(panel.get("box", []))
        rows = panel.get("rows", [])
        if (
            not isinstance(rows, list)
            or len(rows) > 5
            or not all(
                isinstance(r, str) and r.strip() and len(r.splitlines()) == 1 for r in [panel.get("label"), *rows]
            )
        ):
            raise InvalidParameterError("Supply a panel label and up to five menu items")
    if c.ui_region is not None:
        _box(c.ui_region)
    if c.ui_tap is not None and (
        not isinstance(c.ui_tap, (list, tuple))
        or len(c.ui_tap) != 2
        or not all(isinstance(v, (float, int)) and 0.02 <= v <= 0.98 for v in c.ui_tap)
    ):
        raise InvalidParameterError("A UI tap needs two coordinates within the screen")
    if c.ui_input is not None:
        if not isinstance(c.ui_input, dict) or not isinstance(c.ui_input.get("parts"), (list, tuple)):
            raise InvalidParameterError("UI input needs a box and a list of parts")
        words = c.ui_input["parts"]
        if not 1 <= len(words) <= 16 or not all(
            isinstance(s, str) and s.strip() and len(s.splitlines()) == 1 for s in words
        ):
            raise InvalidParameterError("Supply 1-16 short text fragments")
        _box(c.ui_input.get("box", []))


def draw_panel(stage):
    """A button and its expanded sheet share one real, editable rounded rectangle."""
    from .directed_slides import _line_units

    panel = stage.content.ui_panel
    if not panel:
        return
    deck, slide = stage.deck, stage.slide
    ox, oy, width, height = stage.screen_box
    a, b, u, v = panel["box"]
    x, y, w, h = box = (ox + width * a, oy + height * b, width * u, height * v)
    rows = panel.get("rows", [])
    actor = "!!panel_" + str(panel["id"])
    deck.rect(
        slide,
        *box,
        fill=("595568", "282633") if rows else ("D9D2FF", "A89BF7"),
        alpha=94,
        line="928BA9" if rows else "E2DEFF",
        lw=0.7,
        angle=300,
        radius=0.32 if rows else h / 2,
        name=actor,
    )
    stage.boxes[actor] = box
    stage.spec.subjects.append(actor)
    line_h = h / (1 + len(rows))
    pad = min(0.2, 0.08 * w)
    for i, label in enumerate([panel["label"], *rows]):
        size = min(19 if i == 0 else 16, int(line_h * 40), int((w - pad * 2) * 68 / _line_units(label)))
        if size < 11:
            raise InvalidParameterError("Increase panel size or use shorter menu labels")
        deck.text(
            slide,
            x + pad,
            y + line_h * (i + 0.16),
            w - pad * 2,
            line_h * 0.68,
            label,
            size=size,
            bold=not i,
            anchor="m",
            align="l" if rows else "c",
            color="F9F9FF" if rows else "201A34",
            name=f"panel_label_{stage.spec.slide_index}_{i}",
        )
        if rows and i:
            deck.rect(slide, x + pad, y + line_h * i, w - 2 * pad, 0.009, fill="928BA9", radius=0, alpha=60)


def link_panels(stages, plan):
    if plan.motion_intensity.value == "minimal":
        return
    for left, right, beat in zip(stages, stages[1:], plan.storyboard):
        p, q = left.content.ui_panel, right.content.ui_panel
        if not p or not q or p["id"] != q["id"] or left.content.must_be_static or right.content.must_be_static:
            continue
        actor = "!!panel_" + str(p["id"])
        if max(abs(a - b) for a, b in zip(left.boxes[actor], right.boxes[actor])) < 0.10:
            continue
        if beat.transition_kind != "morph" and beat.reason not in ("new_subject", "time_budget"):
            continue
        beat.persisting_actors.append(actor)
        if (
            not beat.handoff_actor
            or beat.handoff_actor not in left.boxes
            or left.boxes[beat.handoff_actor] == right.boxes.get(beat.handoff_actor)
        ):
            beat.handoff_actor = actor
            beat.transition_kind = "morph"
            beat.recommended_transition = "panel_expand" if q.get("rows") else "panel_collapse"
            beat.reason = "prism_panel"
            beat.duration_ms = 680 if plan.motion_intensity.value == "balanced" else 830


def cues(stage, timed):
    """Native staged text fragments and a focus pulse. Live pages stay build-free."""
    from .directed_slides import _line_units

    c, deck, slide = stage.content, stage.deck, stage.slide
    if c.ui_input is None and c.ui_tap is None:
        return
    x, y, w, h = stage.screen_box
    timeline = MotionTimeline(stage.spec.slide_index)
    animate = timed and not (deck.reduced_motion or c.must_be_static)
    hold = round(stage.spec.estimated_hold_sec * 1000)
    if c.ui_input:
        parts = c.ui_input["parts"]
        a, b, u, v = c.ui_input["box"]
        weights = [_line_units(s) for s in parts]
        pt = min(int(u * w * 65 / sum(weights)), int(v * h * 48))
        if pt < 12:
            raise InvalidParameterError("Enlarge the input field or shorten the fragments")
        left = x + a * w
        for i, (part, weight) in enumerate(zip(parts, weights)):
            width = weight * pt / 73
            shape = deck.text(
                slide,
                left,
                y + b * h,
                width,
                v * h,
                part,
                size=pt,
                color=c.ui_input.get("color", "FFFFFF"),
                anchor="m",
                name=f"input_{i}",
            )
            shape.text_frame.word_wrap = False
            timeline.add_action(
                TimelineAction(
                    shape.shape_id,
                    delay=75 if i == 0 else 0,
                    stagger_interval=round(
                        (
                            85
                            + min(115, weight * 21)
                            + (80 if i and parts[i - 1].rstrip().endswith(("。", "，", ",", ".")) else 0)
                        )
                        / c.ui_pace
                    ),
                    direction="none",
                    duration=round(165 / c.ui_pace),
                )
            )
            left += width
    pulse_ms = round(335 / c.ui_pace)
    if c.ui_tap is not None and animate and hold >= max(650, timeline.total_duration_ms() + pulse_ms + 310):
        u, v = c.ui_tap
        diameter = min(0.34, w * 0.12, h * 0.12, 2 * w * min(u, 1 - u), 2 * h * min(v, 1 - v))
        pulse = deck.rect(
            slide,
            x + u * w - diameter / 2,
            y + v * h - diameter / 2,
            diameter,
            diameter,
            shape=MSO_SHAPE.OVAL,
            fill="FFFFFF",
            alpha=25,
            line="FFFFFF",
            lw=1.6,
            name="prism_focus",
        )
        timeline.add_action(
            TimelineAction(
                pulse.shape_id,
                relation=TimingRelation.DELAYED_START,
                delay=hold - pulse_ms - 160,
                duration=pulse_ms,
                easing=EasingCurve.SPRING,
                direction="none",
                scale_cue=1.18,
            )
        )
    if animate and timeline.total_duration_ms() < hold:
        timeline.apply_to_slide(slide)
