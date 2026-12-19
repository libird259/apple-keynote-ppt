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
