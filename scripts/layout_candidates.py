"""Pure in-memory multi-candidate layout generation and 3-slide joint DP selection.

Generates 2-3 genuinely renderable layout candidates for every flexible slide,
filters out infeasible layouts via exact typography/table/bounds checks (without
adding any shapes to the formal canvas or mutating caches), scores adjacent
3-slide windows for visual hierarchy, rhythm diversity, coordinate stability,
and non-crossing motion paths (at 0/25/50/75/100%), and records the full
selection/elimination audit trail.
"""

from __future__ import annotations

import math
import re
import unicodedata
from dataclasses import dataclass, field
from typing import Any

from .semantic_relay import protected_tokens
from .trajectory import _overlap_window


def _line_units(text: str) -> float:
    return sum(1.04 if unicodedata.east_asian_width(c) in "WF" else 0.61 for c in (text or ""))


def _text_height(lengths: list[float], width: float, pt: float) -> float:
    if width <= 0:
        return 1e9
    lines = sum(max(1, math.ceil(n * pt / (width * 70))) for n in lengths)
    return lines * pt * 1.4 / 72


def _required_height(text: str, width: float, pt: float = 12.0) -> float:
    return _text_height([_line_units(line) for line in (text or "").split("\n")], width, pt)


def _fits_box(text: str, w: float, h: float, min_pt: int = 12) -> bool:
    if not text:
        return True
    return _required_height(text, w, min_pt) <= h + 1e-8


def _token_intact_in_width(text: str, w: float, pt: float) -> bool:
    """Reject narrow boxes that would force a numeric-unit pair or formula to wrap mid-token."""
    if w <= 0:
        return False
    for tok in protected_tokens(text):
        if _line_units(tok) * pt > w * 70 + 1.0:
            return False
    return True


_NUMERIC_HERO_RE = re.compile(
    r"^\s*[+-]?\d+(?:\.\d+)?\s*"
    r"(?:%|％|℃|°[CFK]|ms|s|min|hr|h|kW|MW|GW|mW|W|mA|A|kV|mV|V|Hz|kHz|MHz|GHz|"
    r"TB|GB|MB|KB|km|cm|mm|m|kg|mg|g|dB|RPM|rpm|x|×|倍|秒|毫秒|分钟|小时|天|年|次|个|项|层|份|枚|台|页|米|吨|升|斗)?\s*$"
)

_ORDINAL_PREFIX_RE = re.compile(
    r"^\s*(?:"
    r"(第\s*[一二三四五六七八九十\d]+\s*(?:阶段|步|项|条|段))|"
    r"((?:Step|Phase|Stage)\s*\d+)|"
    r"(\d{1,2})(?:\.(?!\d)|[、)])|"
    r"([①②③④⑤⑥⑦⑧⑨⑩])|"
    r"(首先|其次|再次|然后|最后)"
    r")[\s:：、.，,]*([^\n]+)$",
    re.IGNORECASE,
)

_LEAD_DETAIL_COLON_RE = re.compile(r"^([^：\n:]{1,18})([：:])\s*(.+)$")

_STRUCTURAL_FAMILY: dict[str, str] = {
    "split_feature": "left_right_split",
    "metric_callout": "left_right_split",
    "table_split": "left_right_split",
    "parallel_columns": "horizontal_columns",
    "contrast_pair": "horizontal_columns",
    "split_columns": "horizontal_columns",
    "column_trio": "horizontal_columns",
    "ordered_steps": "horizontal_columns",
    "numbered_steps": "horizontal_columns",
    "metric_compare": "horizontal_columns",
    "step_grid": "grid_matrix",
    "summary_grid": "grid_matrix",
    "stacked_copy": "vertical_stack",
    "technical_specification": "vertical_stack",
    "table_focus": "vertical_stack",
    "metric_strip": "vertical_stack",
    "hero_cover": "editorial_hero",
    "centered_title": "editorial_hero",
    "centered_close": "editorial_hero",
    "giant_metric": "editorial_hero",
    "editorial_statement": "editorial_hero",
    "photo_hero_product": "photo_right",
    "photo_device_showcase": "photo_right",
    "photo_feature_spotlight": "photo_left",
    "photo_macro_detail": "photo_left",
    "photo_full_bleed": "photo_bleed",
}


def structural_family_for(render_path: str) -> str:
    """Return the coarse spatial geometry family for anti-repetition scoring."""
    return _STRUCTURAL_FAMILY.get(render_path, render_path)


def is_numeric_hero_title(si: Any) -> bool:
    """True when a slide's title itself is a standalone numeric/unit hero (e.g. '12 分钟', '94%')."""
    if (
        si.metrics
        or si.points
        or si.specs
        or si.series
        or si.assets
        or si.table
    ):
        return False
    title = (si.title or "").strip()
    if not title or "\n" in title or len(title) > 16:
        return False
    if not _NUMERIC_HERO_RE.match(title):
        return False
    if si.summary and (_required_height(si.summary, 9.8, 24) > 2.2):
        return False
    return True


def parse_ordered_steps(points: list[str] | tuple[str, ...]) -> list[tuple[str, str]] | None:
    """Return ``[(badge, body), ...]`` only when ALL points carry genuine sequential markers."""
    n = len(points or ())
    if not (2 <= n <= 4):
        return None
    parsed: list[tuple[str, str]] = []
    for i, raw in enumerate(points):
        if not isinstance(raw, str) or "\n" in raw:
            return None
        m = _ORDINAL_PREFIX_RE.match(raw.strip())
        if not m:
            return None
        zh_step, en_step, num_step, circled, seq_word, body = m.groups()
        body = (body or "").strip()
        if not body:
            return None
        if zh_step:
            badge = re.sub(r"\s+", "", zh_step)
        elif en_step:
            badge = en_step.strip()
        elif num_step:
            badge = raw.strip()[:m.end(3) + 1]
        elif circled:
            badge = circled
        else:
            badge = seq_word or f"{i + 1:02d}"
        parsed.append((badge, body))
    return parsed


def parse_lead_detail_points(points: list[str] | tuple[str, ...]) -> list[tuple[str, str, str]] | None:
    """Parse ``Lead\\u3000Detail``, ``Lead：Detail``, or ``Lead: Detail`` points."""
    n = len(points or ())
    if not (2 <= n <= 4):
        return None
    parsed: list[tuple[str, str, str]] = []
    for raw in points:
        if not isinstance(raw, str) or "\n" in raw:
            return None
        if "\u3000" in raw:
            lead, body = raw.split("\u3000", 1)
            if 1 <= len(lead.strip()) <= 18 and body.strip():
                parsed.append((lead.strip(), "\u3000", body.strip()))
                continue
            return None
        m = _LEAD_DETAIL_COLON_RE.match(raw.strip())
        if m:
            lead, sep, body = m.groups()
            if 1 <= len(lead.strip()) <= 18 and body.strip():
                # Avoid splitting URLs or numeric ratios
                if lead.strip().lower() in ("http", "https") or lead.strip()[-1:].isdigit() and body[:1].isdigit():
                    return None
                parsed.append((lead.strip(), sep, body.strip()))
                continue
        return None
    return parsed


def _is_structured_points(si: Any) -> bool:
    n = len(si.points)
    if not (2 <= n <= 4 and (si.title or "").strip()) or si.summary or si.specs or si.metrics or si.series or si.assets or si.table:
        return False
    if parse_lead_detail_points(si.points) is not None:
        return True
    step_re = re.compile(r"^([①②③④⑤⑥⑦⑧⑨⑩]|\d{1,2}(?:\.(?!\d)|[、)]))(\s*)(.+)$", re.DOTALL)
    for raw in si.points:
        if "\n" in raw:
            return False
        if not step_re.match(raw):
            return False
    return True


def is_parallel_short_items(si: Any) -> bool:
    """True for 2-4 concise unordered parallel items (never slap fake 01-04 numbers on them)."""
    if not (2 <= len(si.points) <= 4 and (si.title or "").strip()):
        return False
    if si.summary or si.specs or si.metrics or si.series or si.assets or si.table:
        return False
    if parse_ordered_steps(si.points) is not None or parse_lead_detail_points(si.points) is not None:
        return False
    return all("\n" not in p and _line_units(p.strip()) <= 16.0 for p in si.points)


def is_contrast_pair(si: Any) -> bool:
    """True for exactly 2 medium-length statements suited to a balanced side-by-side pair."""
    if len(si.points) != 2 or not (si.title or "").strip():
        return False
    if si.summary or si.specs or si.metrics or si.series or si.assets or si.table:
        return False
    if parse_ordered_steps(si.points) is not None or parse_lead_detail_points(si.points) is not None:
        return False
    return all("\n" not in p and _line_units(p.strip()) <= 38.0 for p in si.points)


def is_hero_cover(si: Any, idx: int) -> bool:
    """True for a pure-text cover slide accompanied by 2-4 concise tags/items."""
    if idx != 1:
        return False
    if si.assets or si.table or si.specs or si.series or si.metrics:
        return False
    title = (si.title or "").strip()
    if not title or _required_height(title, 11.333, 42) > 2.15:
        return False
    if si.summary and _line_units(si.summary.strip()) > 45.0:
        return False
    if not (2 <= len(si.points) <= 4 and all("\n" not in p and _line_units(p.strip()) <= 18.0 for p in si.points)):
        return False
    return True


def _compatible_units_for_compare(metrics: list[str]) -> bool:
    """Allow side-by-side metric comparison cards (never bars with mixed units)."""
    return len(metrics) >= 2


@dataclass
class LayoutCandidate:
    """One evaluated renderable layout candidate for a single slide."""

    render_path: str
    feasible: bool
    base_score: float = 0.0
    elimination_reason: str = ""
    anchor_box: tuple[float, float, float, float] = (0.97, 0.55, 11.4, 1.0)
    metric_box: tuple[float, float, float, float] | None = None
    is_comparison: bool = False
    score_breakdown: dict[str, float] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return {
            "render_path": self.render_path,
            "feasible": self.feasible,
            "base_score": round(self.base_score, 3),
            "elimination_reason": self.elimination_reason,
            "is_comparison": self.is_comparison,
            "score_breakdown": {k: round(v, 3) for k, v in self.score_breakdown.items()},
        }


def _check_table_feasible(table: list[list[str]], w: float, h: float, min_pt: int = 12) -> tuple[bool, str]:
    if not table or not any(table):
        return False, "empty_table"
    n_rows = len(table)
    n_cols = max(len(r) for r in table)
    if n_cols < 1 or n_rows < 1:
        return False, "degenerate_table"
    col_w = w / n_cols
    if col_w < 1.35:
        return False, f"table_column_too_narrow({col_w:.2f}in)"
    # Check total required height at min_pt across all rows using worst cell per row
    pad_w = max(0.3, col_w - 0.18)
    for pt in range(16, min_pt - 1, -1):
        row_hs = []
        for row in table:
            cells = [str(row[c]) if c < len(row) else "" for c in range(n_cols)]
            rh = max((_required_height(txt, pad_w, pt) + 0.16) for txt in cells)
            row_hs.append(max(0.42, rh))
        if sum(row_hs) <= h + 1e-6:
            return True, ""
    return False, f"table_overflows_height(rows={n_rows}, cols={n_cols}, h={h:.2f}in)"


def _check_candidate(
    path: str,
    si: Any,
    *,
    sw: float,
    sh: float,
    has_shared_prev_pic: bool,
    has_phrase_actor: bool,
) -> LayoutCandidate:
    """Evaluate hard layout constraints purely in memory (zero PPTX/cache side effects)."""
    title = (si.title or "").strip()
    summary = (si.summary or "").strip()
    points = list(si.points or ())
    metrics = list(si.metrics or ())
    specs = list(si.specs or ())
    table = list(si.table or ())
    assets = list(si.assets or ())
    n_pts = len(points)
    n_met = len(metrics)

    # --- Native table layouts ---
    if path == "table_focus":
        head_h = 0.95 if title else 0.0
        intro_h = (_required_height(summary, 11.4, 16) + 0.14) if summary else 0.0
        met_h = 0.72 if metrics else 0.0
        if title and not _fits_box(title, 11.4, head_h, 20):
            return LayoutCandidate(path, False, elimination_reason="title_overflow_table_focus")
        if summary and not _fits_box(summary, 11.4, 1.5, 13):
            return LayoutCandidate(path, False, elimination_reason="summary_overflow_table_focus")
        footer = "  ·  ".join(points + [f"{a}    {b}" for a, b in specs])
        foot_h = _required_height(footer, 11.4, 12) + 0.34 if footer else 0.42
        tbl_h = sh - 0.45 - head_h - intro_h - met_h - foot_h
        ok, reason = _check_table_feasible(table, 11.4, tbl_h)
        if not ok:
            return LayoutCandidate(path, False, elimination_reason=reason)
        return LayoutCandidate(
            path, True, base_score=0.92,
            anchor_box=(0.97, 0.45, 11.4, max(0.6, head_h)),
            metric_box=(0.97, 0.45 + head_h + intro_h, 11.4, 0.68) if metrics else None,
            is_comparison=True,
            score_breakdown={"clarity": 0.92, "readability": 0.95},
        )

    if path == "table_split":
        n_cols = max((len(r) for r in table), default=0)
        if n_cols > 3:
            return LayoutCandidate(path, False, elimination_reason=f"too_many_cols_for_split({n_cols})")
        left_w, right_w = 4.35, 7.20
        if title and not _fits_box(title, left_w, 1.8, 18):
            return LayoutCandidate(path, False, elimination_reason="title_overflow_table_split")
        extra_lines = ([summary] if summary else []) + points + [f"{a}    {b}" for a, b in specs]
        if extra_lines and not _fits_box("\n".join(extra_lines), left_w, 2.75, 12):
            return LayoutCandidate(path, False, elimination_reason="copy_overflow_table_split")
        if metrics and not all(_token_intact_in_width(m, left_w, 28) for m in metrics):
            return LayoutCandidate(path, False, elimination_reason="metric_token_wrap_table_split")
        ok, reason = _check_table_feasible(table, right_w, sh - 1.40)
        if not ok:
            return LayoutCandidate(path, False, elimination_reason=reason)
        return LayoutCandidate(
            path, True, base_score=0.96 if metrics else 0.88,
            anchor_box=(0.78, 0.68, left_w, 1.4),
            metric_box=(0.78, 2.15, left_w, 1.35) if metrics else None,
            is_comparison=True,
            score_breakdown={"clarity": 0.96 if metrics else 0.88, "hierarchy": 0.95},
        )

    # --- Metric + narrative layouts ---
    if path == "metric_callout":
        if n_met != 1:
            return LayoutCandidate(path, False, elimination_reason="metric_callout_needs_single_metric")
        left_w, right_w = 4.4, 6.7
        if not _token_intact_in_width(metrics[0], left_w, 48):
            return LayoutCandidate(path, False, elimination_reason="metric_token_too_wide")
        head_h = 1.05 if title else 0.0
        if title and not _fits_box(title, 11.4, head_h, 22):
            return LayoutCandidate(path, False, elimination_reason="title_overflow_metric_callout")
        body_lines = ([summary] if summary else []) + points + [f"{a} {b}" for a, b in specs]
        if body_lines and sum(_required_height(ln, right_w, 15) + 0.14 for ln in body_lines) > 4.6:
            return LayoutCandidate(path, False, elimination_reason="body_overflow_metric_callout")
        return LayoutCandidate(
            path, True, base_score=0.94,
            anchor_box=(0.97, 0.68, 11.4, head_h),
            metric_box=(0.97, 2.35, left_w, 2.4),
            score_breakdown={"clarity": 0.94, "hierarchy": 0.96},
        )

    if path == "metric_compare":
        if not _compatible_units_for_compare(metrics):
            return LayoutCandidate(path, False, elimination_reason="metric_compare_needs_2plus_metrics")
        col_gap = 0.48
        col_w = (11.4 - col_gap * (n_met - 1)) / n_met
        if col_w < 2.2:
            return LayoutCandidate(path, False, elimination_reason="metric_compare_cols_too_narrow")
        if any(not _token_intact_in_width(m, col_w - 0.16, 36) for m in metrics):
            return LayoutCandidate(path, False, elimination_reason="metric_token_wrap_compare")
        if title and not _fits_box(title, 11.4, 1.0, 22):
            return LayoutCandidate(path, False, elimination_reason="title_overflow_metric_compare")
        body_lines = ([summary] if summary else []) + points + [f"{a}    {b}" for a, b in specs]
        if body_lines and sum(_required_height(ln, 11.4, 15) + 0.10 for ln in body_lines) > 2.8:
            return LayoutCandidate(path, False, elimination_reason="body_overflow_metric_compare")
        return LayoutCandidate(
            path, True, base_score=0.95,
            anchor_box=(0.97, 0.56, 11.4, 0.96),
            metric_box=(0.97, 1.78, 11.4, 1.65),
            is_comparison=True,
            score_breakdown={"clarity": 0.95, "comparison_axis": 0.95},
        )

    if path == "metric_strip":
        if not metrics:
            return LayoutCandidate(path, False, elimination_reason="metric_strip_needs_metrics")
        if title and not _fits_box(title, 11.4, 1.0, 22):
            return LayoutCandidate(path, False, elimination_reason="title_overflow_metric_strip")
        col_w = (11.4 - 0.35 * max(0, n_met - 1)) / max(1, n_met)
        if col_w < 2.0 or any(not _token_intact_in_width(m, col_w, 28) for m in metrics):
            return LayoutCandidate(path, False, elimination_reason="metric_strip_token_overflow")
        body_lines = ([summary] if summary else []) + points + [f"{a} {b}" for a, b in specs]
        if body_lines and sum(_required_height(ln, 11.4, 15) + 0.10 for ln in body_lines) > 3.55:
            return LayoutCandidate(path, False, elimination_reason="body_overflow_metric_strip")
        return LayoutCandidate(
            path, True, base_score=0.89,
            anchor_box=(0.97, 0.58, 11.4, 0.95),
            metric_box=(0.97, 5.20, 11.4, 1.25),
            score_breakdown={"clarity": 0.89, "rhythm": 0.85},
        )

    if path == "giant_metric":
        if is_numeric_hero_title(si):
            return LayoutCandidate(
                path, True, base_score=0.98,
                anchor_box=(0.85, 1.55, 11.63, 2.55),
                metric_box=(0.85, 1.55, 11.63, 2.55),
                score_breakdown={"clarity": 0.99, "hierarchy": 0.98},
            )
        if n_met != 1 or points or specs or assets or table:
            return LayoutCandidate(path, False, elimination_reason="giant_metric_not_pure_single_metric")
        if _required_height(summary, 10.41) > 1.3 or _required_height(title, 11.63) > 1.27:
            return LayoutCandidate(path, False, elimination_reason="giant_metric_text_overflow")
        return LayoutCandidate(
            path, True, base_score=0.95,
            anchor_box=(0.85, 0.88, 11.63, 1.27),
            metric_box=(0.55, 2.14, 12.23, 2.91),
            score_breakdown={"clarity": 0.97, "hierarchy": 0.95},
        )

    # --- Single-photo layouts ---
    if path in ("photo_hero_product", "photo_feature_spotlight", "photo_full_bleed", "photo_macro_detail"):
        if len(assets) != 1:
            return LayoutCandidate(path, False, elimination_reason="photo_layout_needs_single_asset")
        if path == "photo_macro_detail" and not has_shared_prev_pic:
            return LayoutCandidate(path, False, elimination_reason="macro_detail_without_shared_source")
        text_w = 11.9 if path == "photo_full_bleed" else (4.57 if path == "photo_macro_detail" else 4.65)
        text_h = 2.22 if path == "photo_full_bleed" else 6.18
        total_lines = ([title] if title else []) + ([summary] if summary else []) + points + metrics
        if total_lines and sum(_required_height(ln, text_w, 12) + 0.08 for ln in total_lines) > text_h + 0.15:
            return LayoutCandidate(path, False, elimination_reason=f"text_overflow_{path}")
        anchor = (0.72, 0.12, 11.9, 1.0) if path == "photo_full_bleed" else (
            (8.0, 0.63, 4.65, 1.2) if path in ("photo_feature_spotlight", "photo_macro_detail") else (0.78, 0.66, 4.86, 1.2)
        )
        base = {"photo_full_bleed": 0.84, "photo_hero_product": 0.90, "photo_feature_spotlight": 0.89, "photo_macro_detail": 0.95}[path]
        return LayoutCandidate(path, True, base_score=base, anchor_box=anchor, score_breakdown={"clarity": base})

    # --- Structured & prose text layouts ---
    if path == "hero_cover":
        if assets or table or specs or metrics:
            return LayoutCandidate(path, False, elimination_reason="hero_cover_not_pure_text")
        if not title or _required_height(title, 11.333, 42) > 2.15:
            return LayoutCandidate(path, False, elimination_reason="hero_cover_title_too_long")
        if summary and _line_units(summary) > 45.0:
            return LayoutCandidate(path, False, elimination_reason="hero_cover_summary_too_long")
        if not (2 <= n_pts <= 4 and all("\n" not in p and _line_units(p.strip()) <= 18.0 for p in points)):
            return LayoutCandidate(path, False, elimination_reason="hero_cover_points_not_concise")
        return LayoutCandidate(
            path, True, base_score=0.96,
            anchor_box=(1.0, 1.55, 11.333, 2.1),
            score_breakdown={"clarity": 0.96, "balance": 0.97},
        )

    if path == "parallel_columns":
        if not is_parallel_short_items(si) or has_phrase_actor:
            return LayoutCandidate(path, False, elimination_reason="not_parallel_short_items")
        if _required_height(title, 11.4, 42) > 1.25:
            return LayoutCandidate(path, False, elimination_reason="parallel_title_overflow")
        return LayoutCandidate(
            path, True, base_score=0.95,
            anchor_box=(0.97, 0.72, 11.4, 1.15),
            is_comparison=True,
            score_breakdown={"clarity": 0.95, "hierarchy": 0.95},
        )

    if path == "contrast_pair":
        if not is_contrast_pair(si) or has_phrase_actor:
            return LayoutCandidate(path, False, elimination_reason="not_contrast_pair")
        if _required_height(title, 11.4, 42) > 1.25:
            return LayoutCandidate(path, False, elimination_reason="contrast_title_overflow")
        return LayoutCandidate(
            path, True, base_score=0.95,
            anchor_box=(0.97, 0.68, 11.4, 1.15),
            is_comparison=True,
            score_breakdown={"clarity": 0.95, "comparison_axis": 0.96},
        )

    if path == "ordered_steps":
        parsed_ord = parse_ordered_steps(points)
        if not parsed_ord or specs or metrics or table or assets or not title or has_phrase_actor:
            return LayoutCandidate(path, False, elimination_reason="not_ordered_steps")
        width = (11.4 - 0.44 * (len(parsed_ord) - 1)) / len(parsed_ord)
        if (not _fits_box(summary, 11.4, 0.78, 16)
                or any(not _fits_box(body, width, 1.95, 16) or not _fits_box(badge, width, 0.78, 18)
                       for badge, body in parsed_ord)):
            return LayoutCandidate(path, False, elimination_reason="ordered_steps_copy_overflow")
        if _required_height(title, 11.4, 40) > 1.10:
            return LayoutCandidate(path, False, elimination_reason="ordered_steps_title_overflow")
        return LayoutCandidate(
            path, True, base_score=0.96,
            anchor_box=(0.97, 0.60, 11.4, 1.10),
            is_comparison=True,
            score_breakdown={"clarity": 0.96, "hierarchy": 0.97},
        )

    if path in ("technical_specification",):
        if len(specs) < 2 or metrics or points or any(not a.strip() or not b.strip() for a, b in specs):
            return LayoutCandidate(path, False, elimination_reason="spec_rows_incompatible")
        label_w = min(3.85, max(1.95, max(_line_units(a) for a, _ in specs) * 24 / 70 + 0.16))
        value_w = 11.39 - label_w - 0.36
        head = 1.06 if title else 0
        if title and _required_height(title, 11.39) > head:
            return LayoutCandidate(path, False, elimination_reason="spec_title_overflow")
        fits = False
        max_pt = 24 if len(specs) <= 4 else 21
        for pt in range(max_pt, 16, -1):
            intro = _required_height(summary, 11.39, pt) + 0.20 if summary else 0
            rows = [max(_required_height(a, label_w, pt), _required_height(b, value_w, pt)) + 0.12 for a, b in specs]
            if 6.48 - head - intro - sum(rows) >= 0:
                fits = True
                break
        if not fits:
            return LayoutCandidate(path, False, elimination_reason="spec_rows_overflow")
        return LayoutCandidate(path, True, base_score=0.94, anchor_box=(0.97, 0.51, 11.39, head), is_comparison=True, score_breakdown={"clarity": 0.94})

    if path in ("split_columns", "column_trio", "step_grid"):
        if not _is_structured_points(si) or has_phrase_actor:
            return LayoutCandidate(path, False, elimination_reason="not_structured_points")
        want_n = {"split_columns": 2, "column_trio": 3, "step_grid": 4}[path]
        if n_pts != want_n:
            return LayoutCandidate(path, False, elimination_reason=f"needs_{want_n}_points")
        if _required_height(title, 11.4, 38) > 0.96:
            return LayoutCandidate(path, False, elimination_reason="structured_title_overflow")
        return LayoutCandidate(path, True, base_score=0.92, anchor_box=(0.97, 0.55, 11.4, 0.96), is_comparison=True, score_breakdown={"clarity": 0.92})

    if path in ("numbered_steps", "summary_grid", "split_feature", "centered_close"):
        if path in ("numbered_steps", "summary_grid"):
            if not (2 <= n_pts <= 4 and title) or specs or metrics or table or assets:
                return LayoutCandidate(path, False, elimination_reason="point_layout_incompatible")
            if any(len(t) > 48 or "\n" in t for t in [title, summary, *points]):
                return LayoutCandidate(path, False, elimination_reason="point_text_too_long")
            if path == "numbered_steps" and parse_ordered_steps(points) is None:
                return LayoutCandidate(path, False, elimination_reason="unordered_items_no_fake_numbers")
            return LayoutCandidate(path, True, base_score=0.88 if path == "numbered_steps" else 0.87, anchor_box=(0.86, 0.58, 11.7, 1.2), score_breakdown={"clarity": 0.87})
        if path == "split_feature":
            if (points or metrics) and not specs and not assets and not table:
                if any(len(p) > 48 for p in points):
                    return LayoutCandidate(path, False, elimination_reason="split_feature_long_points")
                if _line_units(title) * 28 > 4.8 * 67:
                    return LayoutCandidate(path, False, elimination_reason="split_feature_title_too_long")
                rows = ([summary] if summary else []) + points + metrics
                if rows and any(not _fits_box(ln, 6.3, min(1.42, 5.6 / len(rows)), 15) for ln in rows):
                    return LayoutCandidate(path, False, elimination_reason="split_feature_body_overflow")
                return LayoutCandidate(path, True, base_score=0.89, anchor_box=(0.86, 1.15, 4.8, 2.2), metric_box=(6.18, 4.2, 6.3, 1.2) if metrics else None, score_breakdown={"clarity": 0.89})
            if _line_units(title) * 34 <= 4.8 * 67 and summary and _required_height(summary, 6.3, 21) <= 5.6 and not (specs or table or assets):
                # Prefer split_feature for punchy short headings paired with substantial prose
                is_short_head = _line_units(title) <= 6.5 and _line_units(summary) > 45
                score = 0.94 if is_short_head else 0.85
                return LayoutCandidate(path, True, base_score=score, anchor_box=(0.86, 1.15, 4.8, 2.2), score_breakdown={"clarity": score})
            return LayoutCandidate(path, False, elimination_reason="split_feature_overflow_or_incompatible")
        if path == "centered_close":
            return LayoutCandidate(path, True, base_score=0.93, anchor_box=(1.1, 1.2, 11.13, 2.0), score_breakdown={"clarity": 0.93})

    if path == "editorial_statement":
        if specs or table or assets or metrics or points or _line_units(summary) < 18:
            return LayoutCandidate(path, False, elimination_reason="editorial_needs_prose_only")
        if not title or len(title.splitlines()) != 1:
            return LayoutCandidate(path, False, elimination_reason="editorial_title_multiline")
        if _required_height(title, 11.39, 44) > 1.35 or _required_height(summary, 10.2, 22) > 3.8:
            return LayoutCandidate(path, False, elimination_reason="editorial_overflow")
        return LayoutCandidate(path, True, base_score=0.91, anchor_box=(0.97, 1.75, 11.39, 1.15), score_breakdown={"clarity": 0.91})

    if path == "centered_title":
        if points:
            return LayoutCandidate(path, False, elimination_reason="centered_title_not_for_bullets")
        score = 0.90 if _line_units(summary) <= 24.0 else 0.82
        return LayoutCandidate(path, True, base_score=score, anchor_box=(0.86, 0.8, 11.61, 1.6), score_breakdown={"clarity": score})

    if path == "stacked_copy":
        # Universal editable fallback: verify content fits at >= 12pt
        rows = ([summary] if summary else []) + points + [f"{a}    {b}" for a, b in specs] + metrics
        if rows and sum(_required_height(ln, 11.39, 12) for ln in rows) > 5.8:
            return LayoutCandidate(path, False, elimination_reason="stacked_copy_overflow")
        return LayoutCandidate(path, True, base_score=0.72, anchor_box=(0.97, 0.48, 11.39, 1.2), score_breakdown={"clarity": 0.72})

    return LayoutCandidate(path, False, elimination_reason=f"unknown_candidate({path})")


def _propose_names(si: Any, idx: int, total: int, prev_si: Any, next_si: Any, base_layout: str) -> list[str]:
    """Propose up to 3-4 genuinely distinct layout candidates for one flexible slide."""
    if si.table:
        return ["table_split", "table_focus"]
    if len(si.assets) == 1:
        names = []
        if prev_si is not None and prev_si.assets and prev_si.assets[0] == si.assets[0]:
            names.append("photo_macro_detail")
        names.extend(["photo_hero_product", "photo_feature_spotlight", "photo_full_bleed"])
        return names[:3] if len(names) <= 3 else [names[0], names[1], names[2]]
    if is_numeric_hero_title(si):
        return ["giant_metric", "editorial_statement", "centered_title"]
    if si.metrics:
        if len(si.metrics) == 1 and not (si.points or si.specs):
            return ["giant_metric", "metric_callout", "stacked_copy"]
        if len(si.metrics) >= 2:
            return ["metric_compare", "metric_strip", "stacked_copy"]
        return ["metric_callout", "metric_strip", "split_feature", "stacked_copy"]
    if len(si.specs) >= 2 and not si.points:
        return ["technical_specification", "stacked_copy"]
    if is_hero_cover(si, idx):
        return ["hero_cover", "centered_title"]
    if idx == total and not (si.points or si.specs or si.metrics):
        return ["centered_close", "editorial_statement", "centered_title"]
    if _is_structured_points(si):
        n_pts = len(si.points)
        primary = {2: "split_columns", 3: "column_trio", 4: "step_grid"}[n_pts]
        return [primary, "summary_grid", "stacked_copy"]
    if parse_ordered_steps(si.points) is not None and not si.specs and not si.metrics and not si.table and not si.assets:
        return ["ordered_steps", "summary_grid", "split_feature", "stacked_copy"]
    if is_contrast_pair(si):
        return ["contrast_pair", "split_feature", "stacked_copy"]
    if is_parallel_short_items(si):
        return ["parallel_columns", "summary_grid", "split_feature"]
    if idx == total:
        return ["centered_close", "split_feature", "stacked_copy"]
    if 2 <= len(si.points) <= 4:
        if any(len(p) > 48 for p in si.points):
            return ["stacked_copy", "split_feature", "centered_title"]
        return ["summary_grid", "split_feature", "stacked_copy"]
    if si.summary and not si.points:
        return ["editorial_statement", "split_feature", "centered_title"]
    return ["centered_title", "stacked_copy", "split_feature"]


def _midpoint_path_penalty(c_left: LayoutCandidate, c_right: LayoutCandidate, match: Any) -> float:
    """Penalize transitions where heading and metric trajectories collide at t in (0, 1)."""
    if match is None or match.kind != "quantity":
        return 0.0
    if not (c_left.metric_box and c_right.metric_box):
        return 0.0
    # Convert (x, y, w, h) -> (x0, y0, x1, y1)
    def obb(b):
        return (b[0], b[1], b[0] + b[2], b[1] + b[3])

    span = _overlap_window(obb(c_left.anchor_box), obb(c_right.anchor_box), obb(c_left.metric_box), obb(c_right.metric_box))
    return -0.25 if span is not None else 0.12


def _pair_score(
    c_left: LayoutCandidate,
    c_right: LayoutCandidate,
    match: Any,
) -> float:
    score = 0.0
    fam_l = structural_family_for(c_left.render_path)
    fam_r = structural_family_for(c_right.render_path)
    # Reward genuine structural variation on non-comparison adjacent slides
    if c_left.render_path != c_right.render_path:
        score += 0.24 if fam_l != fam_r else 0.06
    else:
        # Repeat is acceptable only when both pages share comparable data/table axes
        if c_left.is_comparison and c_right.is_comparison:
            score += 0.04
        else:
            score -= 0.40
    # Reward metric/comparison coordinate stability when quantity relays across boundary
    if match is not None and match.kind == "quantity":
        if c_left.metric_box and c_right.metric_box:
            score += 0.22
        score += _midpoint_path_penalty(c_left, c_right, match)
    return score


def select_deck_layouts(
    items: list[Any],
    plan_slides: list[Any],
    matches: list[Any],
    *,
    sw: float = 13.333,
    sh: float = 7.5,
    reduced_motion: bool = False,
) -> list[tuple[str | None, list[dict[str, Any]], str]]:
    """Select feasible render paths across the deck via deterministic 3-slide window DP.

    Returns one tuple per slide: ``(preferred_render_path_or_None, candidate_audit_list, note)``.
    Returns ``None`` as preferred path for slides that are explicitly locked to legacy paths
    (assets > 1, series charts, kinetic text_motion, relay_*, ui_*, or explicit content_kind
    other than ``auto`` when no table/metric override applies).
    """
    n = len(items)
    cand_lists: list[list[LayoutCandidate]] = []
    locked_mask: list[bool] = []

    for i, (si, spec) in enumerate(zip(items, plan_slides)):
        idx = i + 1
        prev_si = items[i - 1] if i > 0 else None
        next_si = items[i + 1] if i + 1 < n else None
        explicit_kind = (si.content_kind or "auto").lower().strip()
        is_locked = bool(
            (reduced_motion and not si.table)
            or si.series
            or si.text_motion
            or si.relay_scan is not None
            or si.relay_turn is not None
            or si.ui_region is not None
            or si.ui_lens is not None
            or si.ui_panel is not None
            or si.ui_input is not None
            or si.ui_tap is not None
            or si.ui_nodes is not None
            or len(si.assets) > 1
            or (explicit_kind not in ("auto", "") and not si.table)
            or (si.must_be_static and not si.table and not si.metrics)
        )
        locked_mask.append(is_locked)
        if is_locked:
            cand_lists.append([])
            continue

        has_shared_prev_pic = bool(
            i > 0 and matches and i - 1 < len(matches) and getattr(matches[i - 1], "kind", "") == "same_picture"
        )
        names = _propose_names(si, idx, n, prev_si, next_si, spec.layout)
        # Preserve deterministic ordering, deduplicate
        seen: set[str] = set()
        uniq = [nm for nm in names if not (nm in seen or seen.add(nm))]
        evaluated = [
            _check_candidate(
                nm,
                si,
                sw=sw,
                sh=sh,
                has_shared_prev_pic=has_shared_prev_pic,
                has_phrase_actor=bool(spec.phrase_actors),
            )
            for nm in uniq
        ]
        feasible = [c for c in evaluated if c.feasible]
        if not feasible:
            # Always fall back cleanly to stacked_copy or None (existing _Stage.draw() handles it)
            cand_lists.append(evaluated)
        else:
            cand_lists.append(evaluated)

    # Greedy-windowed 3-slide exact joint optimization (<= 27 combinations per window)
    chosen_idx: list[int] = [-1] * n
    for i in range(n):
        if locked_mask[i]:
            continue
        feas_i = [k for k, c in enumerate(cand_lists[i]) if c.feasible]
        if not feas_i:
            continue
        if len(feas_i) == 1:
            chosen_idx[i] = feas_i[0]
            continue

        # Look ahead up to 2 unlocked neighbors (total <= 3 slides = max 27 combos)
        prev_c = cand_lists[i - 1][chosen_idx[i - 1]] if (i > 0 and chosen_idx[i - 1] >= 0) else None
        prev_prev = cand_lists[i - 2][chosen_idx[i - 2]].render_path if (i > 1 and chosen_idx[i - 2] >= 0) else None
        match_prev = matches[i - 1] if (i > 0 and i - 1 < len(matches)) else None

        feas_j = [k for k, c in enumerate(cand_lists[i + 1]) if c.feasible] if (i + 1 < n and not locked_mask[i + 1]) else []
        feas_k = [k for k, c in enumerate(cand_lists[i + 2]) if c.feasible] if (i + 2 < n and not locked_mask[i + 2]) else []
        match_ij = matches[i] if i < len(matches) else None
        match_jk = matches[i + 1] if (i + 1 < len(matches)) else None

        best_val = -1e9
        best_i = feas_i[0]
        for ci in feas_i[:3]:
            ca = cand_lists[i][ci]
            sa = ca.base_score
            if prev_c is not None:
                sa += _pair_score(prev_c, ca, match_prev)
            if prev_prev is not None and prev_c is not None:
                fa, fp, fpp = structural_family_for(ca.render_path), structural_family_for(prev_c.render_path), structural_family_for(prev_prev)
                if fa == fp == fpp and not (ca.is_comparison and prev_c.is_comparison):
                    sa -= 0.55
            if not feas_j:
                if sa > best_val:
                    best_val, best_i = sa, ci
                continue
            for cj in feas_j[:3]:
                cb = cand_lists[i + 1][cj]
                sab = sa + cb.base_score * 0.55 + _pair_score(ca, cb, match_ij) * 0.8
                if not feas_k:
                    if sab > best_val:
                        best_val, best_i = sab, ci
                    continue
                for ck in feas_k[:3]:
                    cc = cand_lists[i + 2][ck]
                    sabc = sab + cc.base_score * 0.35 + _pair_score(cb, cc, match_jk) * 0.55
                    if prev_c is None:
                        fa, fb, fc = structural_family_for(ca.render_path), structural_family_for(cb.render_path), structural_family_for(cc.render_path)
                        if fa == fb == fc and not (ca.is_comparison and cb.is_comparison and cc.is_comparison):
                            sabc -= 0.55
                    if sabc > best_val:
                        best_val, best_i = sabc, ci
        chosen_idx[i] = best_i

    results: list[tuple[str | None, list[dict[str, Any]], str]] = []
    for i in range(n):
        if locked_mask[i] or chosen_idx[i] < 0:
            note = "locked_explicit_or_special_slide" if locked_mask[i] else "fallback_default_renderer"
            results.append((None, [c.to_dict() for c in cand_lists[i]], note))
            continue
        selected = cand_lists[i][chosen_idx[i]]
        audit_rows = []
        for idx_c, c in enumerate(cand_lists[i]):
            row = c.to_dict()
            row["selected"] = idx_c == chosen_idx[i]
            audit_rows.append(row)
        note = f"selected:{selected.render_path}"
        if i > 0 and chosen_idx[i - 1] >= 0 and cand_lists[i - 1][chosen_idx[i - 1]].render_path == selected.render_path:
            note += ";repeat_reason=" + ("comparison_coordinate_stability" if selected.is_comparison else "only_feasible_or_best_fit")
        results.append((selected.render_path, audit_rows, note))
    return results


def distance_paced_duration_ms(
    base_kind: str,
    left_box: tuple[float, float, float, float] | None,
    right_box: tuple[float, float, float, float] | None,
    *,
    slide_w: float = 13.333,
    slide_h: float = 7.5,
) -> int:
    """Compute a grounded transition duration from travel distance and scale ratio."""
    if not left_box or not right_box:
        return {"local_metric_relay": 760, "entity_relay": 820, "dual_photo_handoff": 980, "crop_zoom": 1080, "canvas_pan": 960, "closing_settle": 900}.get(base_kind, 880)
    lcx, lcy = left_box[0] + left_box[2] / 2, left_box[1] + left_box[3] / 2
    rcx, rcy = right_box[0] + right_box[2] / 2, right_box[1] + right_box[3] / 2
    diag = math.hypot(slide_w, slide_h)
    dist_ratio = min(1.5, math.hypot(rcx - lcx, rcy - lcy) / max(1.0, diag))
    l_area = max(0.05, left_box[2] * left_box[3])
    r_area = max(0.05, right_box[2] * right_box[3])
    scale_ratio = max(l_area / r_area, r_area / l_area)
    scale_bump = min(220, int(round(max(0.0, math.log(scale_ratio)) * 110)))

    if base_kind == "local_metric_relay":
        raw = 680 + round(dist_ratio * 210) + scale_bump // 2
        return max(660, min(950, round(raw / 10) * 10))
    if base_kind == "entity_relay":
        raw = 740 + round(dist_ratio * 220) + scale_bump // 2
        return max(700, min(1020, round(raw / 10) * 10))
    if base_kind == "crop_zoom":
        raw = 960 + round(dist_ratio * 180) + scale_bump
        return max(920, min(1350, round(raw / 10) * 10))
    if base_kind == "dual_photo_handoff":
        raw = 920 + round(dist_ratio * 180)
        return max(880, min(1200, round(raw / 10) * 10))
    raw = 860 + round(dist_ratio * 240)
    return max(780, min(1180, round(raw / 10) * 10))
