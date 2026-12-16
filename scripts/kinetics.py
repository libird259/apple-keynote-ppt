"""Native kinetic type and monotone velocity-matched handoffs in PowerPoint."""

from __future__ import annotations

import math

from pptx.util import Inches

from .exceptions import InvalidParameterError
from .morph_engine import inspect_transition, set_slide_dwell
from .motion_timeline import EasingCurve, MotionTimeline, TimelineAction, TimingRelation


def spring(t: float) -> float:
    """Progress of a damped oscillator from rest, settling just past the first crest."""
    return 1 - math.exp(-6.2 * t) * (math.cos(6 * t) + 6.2 / 6 * math.sin(6 * t))


def progress_keys(curve):
    """Build native key times, with exact endpoint constraints."""
    fn = spring if curve == EasingCurve.SPRING else lambda t: t**3 * (10 - 15 * t + 6 * t * t)
    return tuple((i / 24, fn(i / 24) if i < 24 else 1.0) for i in range(25))


def kinetic_title(
    deck, page, lines, *, box=None, size=60, style="cascade", duration_ms=680, stagger_ms=88, align="c", accent=None
):
    """Add editable line builds, or a tracking reveal for one short CJK line."""
    if isinstance(lines, str):
        lines = lines.splitlines()
    if not lines or any(not line.strip() for line in lines) or style not in ("cascade", "spring", "tracking"):
        raise InvalidParameterError("Use nonempty lines with cascade, spring or tracking")
    if duration_ms < 160 or stagger_ms < 0:
        raise InvalidParameterError("Invalid title timing")
    if page._element.xpath("./p:timing") and not deck.reduced_motion:
        raise InvalidParameterError("Use a dedicated title slide or compose a MotionTimeline")
    x, y, w, h = box or (0.08 * deck.sw, 0.17 * deck.sh, 0.84 * deck.sw, 0.66 * deck.sh)
    split = style == "tracking" and not deck.reduced_motion
    if split:
        import unicodedata

        if (
            len(lines) != 1
            or len(lines[0]) > 12
            or any(
                unicodedata.east_asian_width(c) not in "WF" or unicodedata.category(c)[0] not in "LN" for c in lines[0]
            )
        ):
            raise InvalidParameterError("Tracking needs one line of full-width letters. Use cascade for mixed scripts.")
        lines = list(lines[0])
    count = len(lines)
    shapes = []
    timeline = MotionTimeline(deck._slide_num(page))
    for i, line in enumerate(lines):
        if split:
            pitch = min(size * 1.16 / 72, w / count)
            bounds = (x + w / 2 + (i - count / 2) * pitch, y, pitch, h)
            pt = min(size, pitch * 67, h * 48)
        else:
            from .directed_slides import _fit_size

            bounds = (x, y + i * h / count, w, h / count)
            pt = _fit_size(line, w, h / count, int(size))
        shape = deck.text(
            page,
            *bounds,
            line,
            size=pt,
            bold=True,
            align="c" if split else align,
            color=accent if i == count - 1 else None,
            anchor="m",
            name=f"kinetic_{i}",
        )
        shapes.append(shape)
        delta = (i - (count - 1) / 2) * 0.007
        timeline.add_action(
            TimelineAction(
                shape.shape_id,
                relation=TimingRelation.STAGGER,
                stagger_interval=stagger_ms if i else 0,
                duration=duration_ms,
                direction=("left" if delta >= 0 else "right") if split else "up",
                distance=abs(delta) if split else 0.044,
                easing=EasingCurve.SPRING if style == "spring" else EasingCurve.MINIMUM_JERK,
            )
        )
    if not deck.reduced_motion:
        timeline.apply_to_slide(page)
    return shapes


def travel_keys(positions, durations):
    """Piecewise cubic with a common velocity on both sides of each cut.

    Positions are fractions of the canvas. Return offsets from the final pose.
    Interior slopes are harmonic means, forced to zero at reversals.
    """
    if len(positions) != len(durations) + 1 or not durations or any(d <= 0 for d in durations):
        raise InvalidParameterError("Provide one positive duration per interval")
    if not all(math.isfinite(x) for x in (*positions, *durations)):
        raise InvalidParameterError("Positions and timings must be finite")
    slopes = [(b - a) / ms for a, b, ms in zip(positions, positions[1:], durations)]
    speed = [0.0] + [2 * a * b / (a + b) if a * b > 0 else 0.0 for a, b in zip(slopes, slopes[1:])] + [0.0]
    paths = []
    for i, (a, b, ms) in enumerate(zip(positions, positions[1:], durations)):
        keys = []
        for j in range(41):
            t = j / 40
            offset = (a - b) * (1 - 3 * t * t + 2 * t**3) + ms * t * (1 - t) * ((1 - t) * speed[i] - t * speed[i + 1])
            keys.append((t, offset))
        paths.append(tuple(keys))
    return paths


def sweep(deck, page, shape, via, durations_ms, *, delay_ms=0, highlights=(), color="FF933C"):
    """A continuous single-slide path, from the first left edge in inches to the placed shape."""
    if not any(shape._element is item._element for item in page.shapes) or page._element.xpath("./p:timing"):
        raise InvalidParameterError("Use an object on a slide without prior builds")
    if delay_ms < 0 or any(ms < 200 for ms in durations_ms):
        raise InvalidParameterError("Use a nonnegative delay and 200 ms per leg")
    positions = [x / deck.sw for x in via] + [shape.left / Inches(deck.sw)]
    legs = travel_keys(positions, durations_ms)
    if deck.reduced_motion:
        return
    elapsed = 0
    keys = []
    for i, (ms, leg) in enumerate(zip(durations_ms, legs)):
        for t, d in leg[int(i > 0) :]:
            keys.append(((elapsed + ms * t) / sum(durations_ms), d + (positions[i + 1] - positions[-1])))
        elapsed += ms
    tl = MotionTimeline(deck._slide_num(page))
    tl.add_action(
        TimelineAction(
            shape.shape_id,
            duration=elapsed,
            delay=delay_ms,
            relation=TimingRelation.WITH_PREVIOUS,
            direction="left",
            easing=EasingCurve.LINEAR,
            travel=tuple(keys),
        )
    )
    # Use the same sampled path as PowerPoint, including nonlinear acceleration.
    last_ms = delay_ms
    marks = []
    members = {item._element for item in page.shapes}
    for bar in highlights:
        if bar._element not in members:
            raise InvalidParameterError("Highlight shapes must be on the same slide")
        x = (bar.left + bar.width / 2 - shape.width / 2 - shape.left) / Inches(deck.sw)
        for (t0, x0), (t1, x1) in zip(keys, keys[1:]):
            if min(x0, x1) <= x <= max(x0, x1) and x0 != x1:
                t = t0 + (t1 - t0) * (x - x0) / (x1 - x0)
                marks.append((delay_ms + round(t * elapsed), bar.shape_id))
                break
    for when, identity in sorted(marks):
        tl.add_action(
            TimelineAction(
                identity, relation=TimingRelation.WITH_PREVIOUS, delay=when - last_ms, duration=92, fill_to=color
            )
        )
        last_ms = when
    tl.apply_to_slide(page)


def carry_across(deck, pages, actor, durations_ms, *, settle_ms=650):
    """Join horizontal poses across contiguous, otherwise unanimated slides."""
    if len(pages) < 3 or len(durations_ms) != len(pages) - 1 or min(durations_ms) < 200 or settle_ms < 0:
        raise InvalidParameterError("Use at least three poses and 200 ms per leg")
    order = list(deck.prs.slides)
    start = order.index(pages[0])
    if order[start : start + len(pages)] != list(pages):
        raise InvalidParameterError("Poses must be adjacent")
    name = "!!" + actor.lstrip("!")
    shapes = []
    for page in pages:
        matches = [s for s in page.shapes if s.name == name]
        if len(matches) != 1:
            raise InvalidParameterError("Each pose must contain the same single named actor")
        shapes.append(matches[0])
    first = shapes[0]
    if any(
        (s.top, s.width, s.height, s.rotation) != (first.top, first.width, first.height, first.rotation) for s in shapes
    ):
        raise InvalidParameterError("Only the horizontal position may change")
    if any(s._element.xpath("./p:timing") or inspect_transition(s).present for s in pages[1:]):
        raise InvalidParameterError("Destination poses must have no existing animations or transitions")
    if deck.reduced_motion:
        return
    paths = travel_keys([s.left / Inches(deck.sw) for s in shapes], durations_ms)
    for i, (page, shape, ms, keys) in enumerate(zip(pages[1:], shapes[1:], durations_ms, paths)):
        tl = MotionTimeline(deck._slide_num(page))
        tl.add_action(
            TimelineAction(
                shape.shape_id,
                duration=ms,
                relation=TimingRelation.WITH_PREVIOUS,
                direction="left",
                easing=EasingCurve.LINEAR,
                travel=keys,
            )
        )
        tl.apply_to_slide(page)
        set_slide_dwell(page, ms + (settle_ms if i == len(paths) - 1 else 0))
