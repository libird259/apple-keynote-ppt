"""Shared Morph review. Intersect visible bounds at the same progress, not whole path segments."""

from __future__ import annotations

import math
import re
from collections import defaultdict
from itertools import combinations

from .morph_engine import are_composite_siblings


def _split_rows(names, start, end):
    """Recognize two copies of one ordered row opening into separate rows."""
    rows = defaultdict(list)
    for n in names:
        m = re.fullmatch(r"(.+?)(\d+)", n)
        if m and max(start[n].w, end[n].w) < 0.24:
            rows[m[1]].append((int(m[2]), n))
    rows = {k: sorted(r) for k, r in rows.items() if len(r) >= 4}
    split = set()
    for a, b in combinations(rows, 2):
        if [i for i, _ in rows[a]] != [i for i, _ in rows[b]]:
            continue
        x = [k for _, k in rows[a]]
        y = [k for _, k in rows[b]]
        if any(math.dist(start[i].center, start[j].center) > 0.01 for i, j in zip(x, y)):
            continue
        if not all(
            all(p[u].obb_x1 <= p[v].obb_x0 + 1e-5 for u, v in zip(row, row[1:]))
            and max(p[k].center[1] for k in row) - min(p[k].center[1] for k in row) < 0.02
            for row in (x, y)
            for p in (start, end)
        ):
            continue
        if end[x[-1]].obb_x1 <= end[y[0]].obb_x0 or end[y[-1]].obb_x1 <= end[x[0]].obb_x0:
            split.update((i, j) for i in x for j in y)
    return split


def _overlap_window(a, b, c, d):
    """Solve four linear separation inequalities for a→b versus c→d."""
    lo, hi = 0.0, 1.0
    for axis in (0, 1):
        for first, last in (
            (a[axis + 2] - c[axis], b[axis + 2] - d[axis]),
            (c[axis + 2] - a[axis], d[axis + 2] - b[axis]),
        ):
            if max(first, last) <= 1e-6:
                return None
            if first <= 0:
                lo = max(lo, -first / (last - first))
            if last <= 0:
                hi = min(hi, first / (first - last))
            if lo >= hi:
                return None
    # Existing overlap at either pose belongs to the layout audit.
    return (lo, hi) if lo > 0 and hi < 1 else None


def _reads_bar(cursor, bar, start, end):
    """A declared playhead may sweep its own bars. No exemption for captions or other objects."""
    family = cursor.removeprefix("!!playhead::")
    if family == cursor or not re.fullmatch("!!" + re.escape(family) + r"\d+", bar):
        return False
    for shapes in (start, end):
        line, sample = shapes[cursor], shapes[bar]
        if (
            sample.is_text
            or sample.is_picture
            or max(line.w, sample.w) > 0.16
            or line.h < sample.h
            or abs(line.center[1] - sample.center[1]) > 0.06
        ):
            return False
    return True


def trajectory_conflicts(start, end, names, width, height):
    """Return review candidates for a common easing curve, grouped by object family."""
    names = sorted(names)
    split = _split_rows(names, start, end)
    groups = defaultdict(list)
    viewport = (0.0, 0.0, width, height)
    for i, j in combinations(names, 2):
        if (i, j) in split or (j, i) in split:
            continue
        a, b, c, d = start[i], end[i], start[j], end[j]
        if max(math.dist(a.center, b.center), math.dist(c.center, d.center)) < 0.01:
            continue
        span = _overlap_window(a.obb, b.obb, c.obb, d.obb)
        numbered = re.sub(r"\d+$", "#", i) == re.sub(r"\d+$", "#", j)
        if not span or (not numbered and are_composite_siblings(i, j, a.obb, c.obb, b.obb, d.obb)):
            continue
        if _reads_bar(i, j, start, end) or _reads_bar(j, i, start, end):
            continue
        t = sum(span) / 2
        boxes = [[u + t * (v - u) for u, v in zip(s.obb, e.obb)] for s, e in ((a, b), (c, d))]
        if any(
            max(viewport[k], *(box[k] for box in boxes)) >= min(viewport[k + 2], *(box[k + 2] for box in boxes))
            for k in (0, 1)
        ):
            continue
        family = tuple(re.sub(r"\d+$", "#", n) for n in (i, j))
        groups[family].append({"objects": [i, j], "progress": round(t, 4)})
    return [{"families": list(key), "pairs": pairs} for key, pairs in groups.items()]
