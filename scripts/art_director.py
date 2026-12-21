"""Content-driven Art Direction planner for apple-keynote-ppt v3.3.1."""

from __future__ import annotations

import hashlib
import math
from dataclasses import dataclass, field, replace
from os import PathLike
from typing import Any

from .animation_engine import MotionLevel
from .exceptions import InvalidParameterError
from .narrative_engine import CopyMode
from .theme_engine import ThemeSpec, get_theme
from .transition_planner import MotionIntensity, StoryboardBeat, TransitionPlanner


@dataclass
class SlideInput:
    """Actual user slide content fed to ArtDirector for layout & pacing decisions."""

    title: str
    summary: str = ""
    points: list[str] = field(default_factory=list)
    metrics: list[str] = field(default_factory=list)
    specs: list[tuple[str, str]] = field(default_factory=list)
    assets: list[str] = field(default_factory=list)
    content_kind: str = "auto"  # auto | cover | problem | mechanism | architecture | data | specs | device | comparison | timeline | summary | closing
    must_be_static: bool = False
    speaker_notes: str = ""
    series: list[tuple[str, float]] = field(default_factory=list)
    unit: str = ""
    focus: tuple[float, float] = (0.5, 0.5)
    detail_zoom: float = 1.45
    metric_label: str = ""
    text_motion: str = ""
    min_hold_sec: float = 0.0

    ui_region: tuple[float, float, float, float] | None = None
    ui_tap: tuple[float, float] | None = None
    ui_input: dict[str, Any] | None = None
    ui_panel: dict[str, Any] | None = None
    ui_lens: dict[str, Any] | None = None
    ui_nodes: list[dict[str, Any]] | None = None
    ui_pace: float = 1.0
    relay_scan: tuple[float, float, float, float] | None = None  # normalized x, y, width, height
    relay_turn: tuple[float, float] | None = None  # native yaw, pitch in degrees

    table: list[list[str]] = field(default_factory=list)

    def _normalized(self, index):
        """Clean pasted line endings without modifying the caller's data."""
        def text(value, field):
            if not isinstance(value, str):
                raise InvalidParameterError(f"Slide {index}: {field} requires text")
            return value.replace("\r\n", "\n").replace("\r", "\n")

        def lines(value, field):
            values = [value] if isinstance(value, str) else value
            if not isinstance(values, (list, tuple)):
                raise InvalidParameterError(f"Slide {index}: {field} needs text or a list of strings")
            return [s for s in (text(line, field) for line in values) if s.strip()]

        if not isinstance(self.assets, (list, tuple)) or not all(isinstance(a, (str, PathLike)) for a in self.assets):
            raise InvalidParameterError(f"Slide {index}: assets must be a list of image paths")
        if not isinstance(self.specs, (list, tuple)) or not all(
            isinstance(pair, (tuple, list)) and len(pair) == 2 for pair in self.specs
        ):
            raise InvalidParameterError(f"Slide {index}: specs must contain label/value pairs")
        if not isinstance(self.series, (list, tuple)) or not all(
            isinstance(pair, (tuple, list)) and len(pair) == 2 and isinstance(pair[1], (int, float))
            for pair in self.series
        ):
            raise InvalidParameterError(f"Slide {index}: series must contain label/number pairs")
        if not isinstance(self.table, (list, tuple)) or not all(
            isinstance(row, (list, tuple)) for row in self.table
        ):
            raise InvalidParameterError(f"Slide {index}: table must be a list of string rows")
        norm_table = [[text(str(cell), "table") for cell in row] for row in self.table]
        if norm_table and not any(v.strip() for row in norm_table for v in row):
            raise InvalidParameterError(f"Slide {index}: table needs nonempty cells")
        if norm_table and (self.series or self.assets or self.text_motion):
            raise InvalidParameterError(f"Slide {index}: put the table and pictures, chart or animated title on separate slides")
        return replace(
            self,
            series=[(text(k, "series"), v) for k, v in self.series],
            content_kind=text(self.content_kind, "content_kind"),
            metric_label=text(self.metric_label, "metric_label"),
            unit=text(self.unit, "unit"),
            title=text(self.title, "title"),
            summary=text(self.summary, "summary"),
            points=lines(self.points, "points"),
            metrics=lines(self.metrics, "metrics"),
            specs=[(text(k, "specs"), text(v, "specs")) for k, v in self.specs],
            table=norm_table,
            speaker_notes=text(self.speaker_notes, "speaker_notes"),
        )

    def series_text(self):
        return [f"{value} {self.unit}".strip() for _, value in self.series]

    def value_names(self):
        # A repeated number alone cannot establish which row it came from.
        fields = [(self.metric_label or self.title, v) for v in self.metrics]
        fields.extend((label, text) for (label, _), text in zip(self.series, self.series_text()))
        return subject_names([f"{label}\n{text}" for label, text in fields], "value")


@dataclass
class PresentationBrief:
    """Structured input brief driving ArtDirectionPlan before any slide is rendered."""

    goal: str
    occasion: str = "product_launch"  # product_launch | academic_defense | technical_talk | pitch | competition
    duration_min: float = 5.0
    target_slides: int = 10
    audience: str = "general"
    complexity: str = "medium"  # low | medium | high
    product_type: str = "software"  # hardware | software | hybrid | research
    available_assets: list[str] = field(default_factory=list)
    preferred_style: str | None = None
    copy_mode: CopyMode | str | None = None
    language: str = "zh"
    reduced_motion: bool = False
    motion_intensity: MotionIntensity | str = MotionIntensity.BALANCED
    allow_bridge_slides: bool = True
    strict_slide_count: bool = False
    slides_input: list[SlideInput] = field(default_factory=list)


@dataclass
class SlidePlan:
    """Design contract for one slide within an ArtDirectionPlan."""

    slide_index: int
    act: str
    layout: str
    visual_hero: str
    core_message: str
    motion_level: MotionLevel
    camera_move: str | None = None
    transition_kind: str = "morph"  # morph | fade_black | fade
    asset_needs: list[str] = field(default_factory=list)
    spatial_relation_prev: str = "none"
    estimated_hold_sec: float = 25.0
    speaker_notes: str = ""
    subjects: list[str] = field(default_factory=list)
    must_be_static: bool = False
    reading_weight: float = 1.0
    text_motion: str = ""
    min_hold_sec: float = 0.0
    phrase_actors: dict[str, str] = field(default_factory=dict)
    layout_candidates: list[dict[str, Any]] = field(default_factory=list)
    rendered_layout: str = ""
    layout_selection_note: str = ""


@dataclass
class ArtDirectionPlan:
    """Complete pre-production visual, rhythmic, and continuity blueprint for a deck."""

    theme: ThemeSpec
    copy_mode: CopyMode
    motion_intensity: MotionIntensity
    target_slides: int
    estimated_duration_min: float
    visual_direction: str
    color_strategy: str
    typography_strategy: str
    rhythm_summary: str
    slides: list[SlidePlan] = field(default_factory=list)
    storyboard: list[StoryboardBeat] = field(default_factory=list)
    open_canvas_ratio: float = 0.0
    layout_diversity_score: float = 0.0
    # G4: layouts actually taken by the renderer, one entry per slide. The planned
    # ``slides[*].layout`` values above are proposals; these record the dispatch
    # branch that produced each page (e.g. photo_full_bleed, chart_bars,
    # stacked_copy), so diversity claims can cite rendered evidence.
    rendered_layouts: list[str] = field(default_factory=list)
    rendered_layout_diversity_score: float = 0.0
    prism_matches: list[dict[str, Any]] = field(default_factory=list)
    prism_enabled: bool = False
    prism_lenses: list[dict[str, Any]] = field(default_factory=list)

    def balance_timing(self) -> None:
        """Reserve time for actual transitions, then distribute the remaining dwell."""
        total = round(self.estimated_duration_min * 60000)
        if any(not math.isfinite(s.min_hold_sec) or s.min_hold_sec < 0 for s in self.slides):
            raise InvalidParameterError("min_hold_sec must be finite and nonnegative")
        minimum = [max(1, math.ceil(s.min_hold_sec * 1000)) for s in self.slides]
        if total < sum(minimum):
            raise InvalidParameterError("Duration must allow at least one millisecond per slide and all minimum holds")
        requested = sum(b.duration_ms for b in self.storyboard)
        budget = min(total - sum(minimum), round(total * 0.35))
        if requested > budget:
            durations = _allocate(budget, [beat.duration_ms for beat in self.storyboard])
            for b, ms in zip(self.storyboard, durations):
                b.duration_ms = ms
                if ms < 100 and b.transition_kind != "none":
                    b.duration_ms = 0
                    b.transition_kind = b.recommended_transition = "none"
                    b.handoff_actor, b.reason = "", "time_budget"
                elif ms < 350 and b.transition_kind == "morph":
                    b.transition_kind = b.recommended_transition = "fade"
                    b.handoff_actor, b.reason = "", "time_budget"
                if b.reason == "time_budget":
                    b.resolved_path = b.transition_kind
                    b.motion_family = "cut_or_fade"
                    b.lead_actor = b.eye_path = ""
                    b.local_anchor = b.target_local_anchor = None
                    b.fallback_reason = b.reason
        for beat in self.storyboard:
            beat.intended_pace = f"{self.motion_intensity.value}:{beat.duration_ms}ms"
        motion_ms = sum(b.duration_ms for b in self.storyboard)
        holds = _allocate(total - motion_ms - sum(minimum), [s.reading_weight for s in self.slides])
        for i, (si, hold) in enumerate(zip(self.slides, holds)):
            si.estimated_hold_sec = (hold + minimum[i]) / 1000
            beat = self.storyboard[i - 1] if i else None
            si.transition_kind = beat.transition_kind if beat else "none"
            si.camera_move = beat.recommended_transition if si.transition_kind == "morph" else None
            si.spatial_relation_prev = (beat.handoff_actor or beat.reason) if beat else "opening_anchor"
        self.rhythm_summary = (
            f"{len(self.slides)} slides, {motion_ms / 1000:.3f}s transitions, "
            f"{(total - motion_ms) / 1000:.3f}s reading time."
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "theme": self.theme.name,
            "copy_mode": self.copy_mode.value,
            "motion_intensity": self.motion_intensity.value,
            "target_slides": self.target_slides,
            "estimated_duration_min": self.estimated_duration_min,
            "visual_direction": self.visual_direction,
            "color_strategy": self.color_strategy,
            "typography_strategy": self.typography_strategy,
            "rhythm_summary": self.rhythm_summary,
            "open_canvas_ratio": round(self.open_canvas_ratio, 3),
            "layout_diversity_score": round(self.layout_diversity_score, 3),
            "prism_matches": self.prism_matches,
            "prism_lenses": self.prism_lenses,
            "rendered_layouts": list(self.rendered_layouts),
            "rendered_layout_diversity_score": round(self.rendered_layout_diversity_score, 3),
            "slides": [
                {
                    "slide_index": s.slide_index,
                    "act": s.act,
                    "layout": s.layout,
                    "visual_hero": s.visual_hero,
                    "core_message": s.core_message,
                    "motion_level": s.motion_level.value,
                    "camera_move": s.camera_move,
                    "transition_kind": s.transition_kind,
                    "spatial_relation_prev": s.spatial_relation_prev,
                    "estimated_hold_sec": s.estimated_hold_sec,
                    "min_hold_sec": s.min_hold_sec,
                    "must_be_static": s.must_be_static,
                    "text_motion": s.text_motion,
                    "subjects": s.subjects,
                    "rendered_layout": s.rendered_layout,
                    "layout_selection_note": s.layout_selection_note,
                    "layout_candidates": s.layout_candidates,
                }
                for s in self.slides
            ],
            "storyboard": [b.to_dict() for b in self.storyboard],
        }


OPEN_CANVAS_LAYOUTS = {
    "hero_product",
    "macro_detail",
    "giant_typography",
    "giant_metric",
    "full_bleed",
    "cinematic_split",
    "ambient_minimal",
    "closing_statement",
    "section_divider",
}


def subject_names(values: list[str], kind: str) -> list[str]:
    """Stable Morph names by content. Distinguish duplicate values within one slide."""
    names, seen = [], {}
    for value in values:
        key = hashlib.sha256(str(value).strip().encode("utf8")).hexdigest()[:16]
        seen[key] = seen.get(key, 0) + 1
        names.append(f"!!{kind}_{key}_{seen[key]}")
    return names


def _link_phrases(inputs, slides):
    """Link a unique point to its headline, in either direction, across one boundary."""
    for i, (a, b) in enumerate(zip(inputs, inputs[1:])):
        left, right = slides[i], slides[i + 1]
        if any(s.must_be_static or s.text_motion or s.specs or s.series for s in (a, b)):
            continue
        if right.layout == "technical_specification" or set(left.subjects) & set(right.subjects):
            continue
        candidates = [s.title for s, t in ((a, b), (b, a)) if s.title in t.points]
        if len(candidates) != 1:
            continue
        phrase = candidates[0]
        if not (2 <= len(phrase) <= 36 and phrase.strip() == phrase and len(phrase.splitlines()) == 1):
            continue
        if not any(c.isalpha() for c in phrase) or any(c.isdigit() for c in phrase):
            continue
        if any([s.title, s.summary, *s.points, *s.metrics].count(phrase) != 1 for s in (a, b)):
            continue
        # Use a separate identity when a later, unrelated pair repeats the phrase.
        key = left.phrase_actors.get(phrase) or subject_names([f"{i}\n{phrase}"], "phrase")[0]
        for spec in (left, right):
            spec.phrase_actors[phrase] = key
            if key not in spec.subjects:
                spec.subjects.append(key)


def _profile(brief):
    if brief.occasion.lower().strip() in ("academic_defense", "defense") or brief.product_type == "research":
        return "research"
    return brief.product_type.lower().strip()


_OUTLINES = {
    "hardware": (
        "cover",
        "detail",
        "architecture",
        "mechanism",
        "product",
        "metric",
        "data",
        "specs",
        "summary",
        "closing",
    ),
    "software": (
        "cover",
        "problem",
        "device",
        "screen",
        "feature",
        "device",
        "comparison",
        "metric",
        "summary",
        "closing",
    ),
    "research": (
        "cover",
        "problem",
        "mechanism",
        "timeline",
        "feature",
        "data",
        "metric",
        "comparison",
        "specs",
        "closing",
    ),
    "hybrid": (
        "cover",
        "architecture",
        "product",
        "device",
        "screen",
        "feature",
        "comparison",
        "data",
        "summary",
        "closing",
    ),
}


def _outline(brief, n):
    roles = _OUTLINES.get(_profile(brief), _OUTLINES["hybrid"])
    for i in range(n):
        if i == 0:
            role = "cover"
        elif i == n - 1:
            role = "closing"
        else:
            role = roles[1 + ((i - 1) * (len(roles) - 2)) // (n - 2)]
        yield SlideInput(title=brief.goal, content_kind=role)


def _allocate(total: int, weights: list[float]) -> list[int]:
    """Integer ms apportioned by cumulative rounding, with no drift on long decks."""
    if not weights:
        return []
    scale = total / sum(weights)
    cumulative, used, result = 0.0, 0, []
    for weight in weights:
        cumulative += weight
        boundary = round(scale * cumulative)
        result.append(boundary - used)
        used = boundary
    return result


class ArtDirector:
    """Content-driven ArtDirector synthesizing layout, dwell time, and storyboard continuity."""

    def select_theme(self, brief: PresentationBrief) -> ThemeSpec:
        if brief.preferred_style:
            return get_theme(brief.preferred_style)
        occ = brief.occasion.lower().strip()
        ptype = brief.product_type.lower().strip()
        if occ in ("academic_defense", "defense"):
            return get_theme("education")
        if ptype == "hardware":
            return get_theme("pro_titanium")
        if ptype == "software" and occ == "technical_talk":
            return get_theme("wwdc_developer")
        if ptype == "software":
            return get_theme("liquid_glass")
        if occ == "pitch":
            return get_theme("keynote_light")
        return get_theme("keynote_dark")

    def select_copy_mode(self, brief: PresentationBrief) -> CopyMode:
        if brief.copy_mode is not None:
            return brief.copy_mode if isinstance(brief.copy_mode, CopyMode) else CopyMode(str(brief.copy_mode).lower())
        occ = brief.occasion.lower().strip()
        if occ in ("academic_defense", "defense"):
            return CopyMode.ACADEMIC_DEFENSE
        if occ in ("technical_talk", "engineering"):
            return CopyMode.TECHNICAL_PRESENTATION
        return CopyMode.PRODUCT_LAUNCH

    @staticmethod
    def _infer_layout_for_input(
        si: SlideInput, idx: int, total: int, brief: PresentationBrief, prev_layout: str | None
    ) -> str:
        kind = si.content_kind.lower().strip()
        kind_map = {
            "cover": "hero_product" if brief.product_type in ("hardware", "hybrid") else "ambient_minimal",
            "problem": "cinematic_split",
            "product": "hero_product",
            "assembly": "hero_product",
            "handoff": "picture_handoff",
            "feature": "feature_spotlight",
            "screen": "full_bleed",
            "interface": "interface",
            "detail": "macro_detail",
            "metric": "giant_metric",
            "gallery": "gallery",
            "mechanism": "process_flow",
            "architecture": "exploded_view",
            "data": "data_visualization",
            "specs": "technical_specification",
            "device": "device_showcase",
            "comparison": "product_comparison" if len(si.points) >= 3 else "before_after",
            "timeline": "timeline",
            "summary": "bento_grid",
            "closing": "closing_statement",
        }
        if kind in kind_map:
            return kind_map[kind]

        if si.series:
            return "data_visualization"
        # Auto-infer from actual slide content, metrics, specs, and assets
        if idx == 1:
            return "hero_product" if (si.assets or brief.product_type in ("hardware", "hybrid")) else "ambient_minimal"
        if idx == total:
            return "closing_statement"
        if si.table:
            return "technical_specification"
        if len(si.specs) >= 4:
            return "technical_specification"
        if len(si.metrics) == 1 and len(si.points) <= 1 and not si.assets:
            return "giant_metric"
        if len(si.metrics) >= 2:
            return "data_visualization"
        if any(
            str(a).lower().endswith((".png", ".jpg", ".jpeg"))
            and any(word in str(a).lower().replace("\\", "/").split("/")[-1] for word in ("phone", "ui", "app"))
            for a in si.assets
        ):
            return "device_showcase"
        if si.assets and len(si.points) >= 2:
            return "cinematic_split" if prev_layout != "cinematic_split" else "feature_spotlight"
        if si.assets:
            return "macro_detail" if prev_layout == "hero_product" else "gallery"
        if len(si.points) >= 4:
            return "process_flow" if prev_layout != "process_flow" else "product_comparison"
        if len(si.points) == 0 and len(si.title) <= 40:
            return "giant_typography"
        return "feature_spotlight" if prev_layout != "feature_spotlight" else "before_after"

    @staticmethod
    def _estimate_reading_weight(layout: str, si: SlideInput | None) -> float:
        base_weights = {
            "technical_specification": 1.65,
            "data_visualization": 1.55,
            "product_comparison": 1.45,
            "exploded_view": 1.35,
            "process_flow": 1.25,
            "bento_grid": 1.30,
            "cinematic_split": 1.15,
            "giant_metric": 0.85,
            "giant_typography": 0.70,
            "section_divider": 0.60,
            "closing_statement": 0.75,
        }
        w = base_weights.get(layout, 1.0)
        if si is not None:
            word_load = (
                len(si.title)
                + len(si.summary)
                + sum(len(p) for p in si.points)
                + sum(len(k) + len(v) + 12 for k, v in si.specs)
                + sum(len(c) + 4 for r in si.table for c in r)
                + sum(len(v) for v in si.metrics)
                + 12 * len(si.series)
            )
            w += min(0.65, word_load / 420.0)
        return w

    def design(self, brief: PresentationBrief) -> ArtDirectionPlan:
        n = len(brief.slides_input) if brief.slides_input else brief.target_slides
        if n < 1:
            raise InvalidParameterError("target_slides must be >= 1")
        if not math.isfinite(brief.duration_min) or brief.duration_min <= 0:
            raise InvalidParameterError("duration_min must be positive")

        theme = self.select_theme(brief)
        copy_mode = self.select_copy_mode(brief)
        intensity = (
            MotionIntensity.MINIMAL
            if brief.reduced_motion
            else (
                brief.motion_intensity
                if isinstance(brief.motion_intensity, MotionIntensity)
                else MotionIntensity(str(brief.motion_intensity).lower())
            )
        )

        # Build slide entries driven by real SlideInput when provided, or structured narrative stages
        inputs = list(brief.slides_input) or list(_outline(brief, n))
        raw_layouts: list[str] = []
        weights: list[float] = []
        prev_layout: str | None = None
        for idx, si in enumerate(inputs, start=1):
            lay = self._infer_layout_for_input(si, idx, n, brief, prev_layout)
            raw_layouts.append(lay)
            weights.append(self._estimate_reading_weight(lay, si))
            prev_layout = lay

        slides: list[SlidePlan] = []
        for idx, (si, lay, wt) in enumerate(zip(inputs, raw_layouts, weights), start=1):
            if brief.reduced_motion or si.must_be_static or intensity == MotionIntensity.MINIMAL:
                ml = (
                    MotionLevel.STATIC_READ
                    if (si.must_be_static or lay == "technical_specification")
                    else MotionLevel.SUBTLE_ENTRANCE
                )
                tr = "fade"
            elif lay in ("technical_specification", "data_visualization"):
                ml = MotionLevel.SUBTLE_ENTRANCE
                tr = "morph"
            elif lay in ("hero_product", "exploded_view", "bento_grid", "device_showcase"):
                ml = (
                    MotionLevel.HERO_LAUNCH
                    if intensity in (MotionIntensity.CINEMATIC, MotionIntensity.SHOWCASE)
                    else MotionLevel.FOCAL_REVEAL
                )
                tr = "morph"
            else:
                ml = MotionLevel.FOCAL_REVEAL if intensity == MotionIntensity.SHOWCASE else MotionLevel.STANDARD_SWITCH
                tr = "morph"

            core_msg = si.summary.strip() or si.title.strip() or brief.goal
            subjects = subject_names(si.assets, "asset") + si.value_names()
            hero_tag = subjects[0] if subjects else f"slide_{idx}"
            slides.append(
                SlidePlan(
                    slide_index=idx,
                    act=si.content_kind
                    if si.content_kind != "auto"
                    else ("opening" if idx == 1 else ("closing" if idx == n else "body")),
                    layout=lay,
                    visual_hero=hero_tag,
                    core_message=core_msg,
                    motion_level=ml,
                    must_be_static=si.must_be_static,
                    min_hold_sec=si.min_hold_sec,
                    subjects=subjects,
                    speaker_notes=si.speaker_notes,
                    transition_kind=tr,
                    asset_needs=list(si.assets),
                    spatial_relation_prev="opening_anchor" if idx == 1 else f"relay_from_s{idx - 1:02d}",
                    reading_weight=wt,
                )
            )

        # Scope picture actor names by maximal contiguous run so distinct runs
        # of the same image (e.g. ABA, BAAB, ABBA) never collide across offstage
        # handoffs, while keeping the first run's canonical name unchanged.
        run_counter: dict[str, int] = {}
        active_prev: set[str] = set()
        active_map: dict[str, str] = {}
        for spec in slides:
            asset_names = [nm for nm in spec.subjects if nm.startswith("!!asset_")]
            cur_set = set(asset_names)
            for base_nm in asset_names:
                if base_nm not in active_prev:
                    run_counter[base_nm] = run_counter.get(base_nm, 0) + 1
                    r = run_counter[base_nm]
                    active_map[base_nm] = base_nm if r == 1 else f"{base_nm}_r{r}"
            new_subjects = [active_map.get(nm, nm) if nm.startswith("!!asset_") else nm for nm in spec.subjects]
            if new_subjects != spec.subjects:
                if spec.visual_hero in active_map and spec.visual_hero.startswith("!!asset_"):
                    spec.visual_hero = active_map[spec.visual_hero]
                spec.subjects = new_subjects
            active_prev = cur_set

        profile = _profile(brief)
        if (brief.slides_input and intensity in (MotionIntensity.CINEMATIC, MotionIntensity.SHOWCASE)
                and profile != "research"):
            _link_phrases(inputs, slides)
        planner = TransitionPlanner(intensity=intensity)
        storyboard = planner.build_storyboard(slides, profile=profile, outline=not brief.slides_input)
        if brief.slides_input:
            from .semantic_relay import as_serializable_dict, match_adjacent_slides

            for left_si, right_si, beat in zip(inputs, inputs[1:], storyboard):
                beat.semantic_link = as_serializable_dict(match_adjacent_slides(left_si, right_si))
        open_count = sum(1 for s in slides if s.layout in OPEN_CANVAS_LAYOUTS)
        unique_layouts = len({s.layout for s in slides})
        plan = ArtDirectionPlan(
            prism_enabled=profile == "software" or (profile == "hybrid" and "interface" in raw_layouts),
            theme=theme,
            copy_mode=copy_mode,
            motion_intensity=intensity,
            target_slides=n,
            estimated_duration_min=brief.duration_min,
            visual_direction=f"{theme.display_name} ({theme.mode} canvas, {brief.product_type}, {intensity.value} motion)",
            color_strategy=f"Canvas #{theme.color('bg')} with primary accent #{theme.color('accent')}.",
            typography_strategy=f"{theme.fonts.latin_primary} + {theme.fonts.cjk_bold}; {theme.type_scale.slide_title:.0f}pt/{theme.type_scale.body:.0f}pt.",
            rhythm_summary="",
            slides=slides,
            storyboard=storyboard,
            open_canvas_ratio=open_count / max(1, n),
            layout_diversity_score=unique_layouts / max(1, n),
        )
        plan.balance_timing()
        return plan
