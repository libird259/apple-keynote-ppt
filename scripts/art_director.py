"""Content-driven Art Direction planner for apple-keynote-ppt v2.3.0."""
from __future__ import annotations

from dataclasses import dataclass, field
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
    def _infer_layout_for_input(si: SlideInput, idx: int, total: int, brief: PresentationBrief, prev_layout: str | None) -> str:
        kind = si.content_kind.lower().strip()
        kind_map = {
            "cover": "hero_product" if brief.product_type in ("hardware", "hybrid") else "ambient_minimal",
            "problem": "cinematic_split",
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

        # Auto-infer from actual slide content, metrics, specs, and assets
        if idx == 1:
            return "hero_product" if (si.assets or brief.product_type in ("hardware", "hybrid")) else "ambient_minimal"
        if idx == total:
            return "closing_statement"
        if len(si.specs) >= 4:
            return "technical_specification"
        if len(si.metrics) == 1 and len(si.points) <= 1 and not si.assets:
            return "giant_metric"
        if len(si.metrics) >= 2:
            return "data_visualization"
        if any(a.lower().endswith((".png", ".jpg", ".jpeg")) and ("phone" in a.lower() or "ui" in a.lower() or "app" in a.lower()) for a in si.assets):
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
            word_load = len(si.title) + len(si.summary) + sum(len(p) for p in si.points) + len(si.specs) * 18
            w += min(0.65, word_load / 420.0)
        return w

    def design(self, brief: PresentationBrief) -> ArtDirectionPlan:
        n = len(brief.slides_input) if brief.slides_input else brief.target_slides
        if n < 1:
            raise InvalidParameterError("target_slides must be >= 1")
        if brief.duration_min <= 0:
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
        inputs = list(brief.slides_input)
        if not inputs:
            # Synthesize content-meaningful semantic roles if only goal & count were provided
            default_kinds = ["cover", "problem", "mechanism", "architecture", "device", "data", "specs", "comparison", "summary", "closing"]
            for i in range(n):
                k = "cover" if i == 0 else ("closing" if i == n - 1 else default_kinds[min(len(default_kinds) - 2, 1 + ((i - 1) * (len(default_kinds) - 2)) // max(1, n - 2))])
                inputs.append(SlideInput(title=f"{brief.goal}", summary=f"{k.title()} focus for {brief.audience}", content_kind=k))

        raw_layouts: list[str] = []
        weights: list[float] = []
        prev_layout: str | None = None
        for idx, si in enumerate(inputs, start=1):
            lay = self._infer_layout_for_input(si, idx, n, brief, prev_layout)
            raw_layouts.append(lay)
            weights.append(self._estimate_reading_weight(lay, si))
            prev_layout = lay

        total_sec = brief.duration_min * 60.0
        sum_w = sum(weights) or 1.0

        slides: list[SlidePlan] = []
        for idx, (si, lay, wt) in enumerate(zip(inputs, raw_layouts, weights), start=1):
            hold = round(total_sec * (wt / sum_w), 1)
            if brief.reduced_motion or si.must_be_static or intensity == MotionIntensity.MINIMAL:
                ml = MotionLevel.STATIC_READ if (si.must_be_static or lay == "technical_specification") else MotionLevel.SUBTLE_ENTRANCE
                tr = "fade"
            elif lay in ("technical_specification", "data_visualization"):
                ml = MotionLevel.SUBTLE_ENTRANCE
                tr = "morph"
            elif lay in ("hero_product", "exploded_view", "bento_grid", "device_showcase"):
                ml = MotionLevel.HERO_LAUNCH if intensity in (MotionIntensity.CINEMATIC, MotionIntensity.SHOWCASE) else MotionLevel.FOCAL_REVEAL
                tr = "morph"
            else:
                ml = MotionLevel.FOCAL_REVEAL if intensity == MotionIntensity.SHOWCASE else MotionLevel.STANDARD_SWITCH
                tr = "morph"

            core_msg = si.summary.strip() or si.title.strip() or brief.goal
            hero_tag = si.assets[0] if si.assets else f"{lay}_subject"
            slides.append(
                SlidePlan(
                    slide_index=idx,
                    act=si.content_kind if si.content_kind != "auto" else ("opening" if idx == 1 else ("closing" if idx == n else "body")),
                    layout=lay,
                    visual_hero=hero_tag,
                    core_message=core_msg,
                    motion_level=ml,
                    camera_move=None if brief.reduced_motion else ("object_orbit" if lay == "hero_product" and brief.product_type == "hardware" else "parallax"),
                    transition_kind=tr,
                    asset_needs=list(si.assets),
                    spatial_relation_prev="opening_anchor" if idx == 1 else f"relay_from_s{idx - 1:02d}",
                    estimated_hold_sec=hold,
                )
            )

        planner = TransitionPlanner(intensity=intensity)
        storyboard = planner.build_storyboard(slides)
        for idx in range(len(storyboard)):
            slides[idx + 1].camera_move = storyboard[idx].recommended_transition

        open_count = sum(1 for s in slides if s.layout in OPEN_CANVAS_LAYOUTS)
        unique_layouts = len({s.layout for s in slides})
        return ArtDirectionPlan(
            theme=theme,
            copy_mode=copy_mode,
            motion_intensity=intensity,
            target_slides=n,
            estimated_duration_min=brief.duration_min,
            visual_direction=f"{theme.display_name} ({theme.mode} canvas, {brief.product_type}, {intensity.value} motion)",
            color_strategy=f"Canvas #{theme.color('bg')} with primary accent #{theme.color('accent')}.",
            typography_strategy=f"{theme.fonts.latin_primary} + {theme.fonts.cjk_bold}; {theme.type_scale.slide_title:.0f}pt/{theme.type_scale.body:.0f}pt.",
            rhythm_summary=f"{n} content slides weighted by reading complexity ({min(s.estimated_hold_sec for s in slides):.1f}s–{max(s.estimated_hold_sec for s in slides):.1f}s).",
            slides=slides,
            storyboard=storyboard,
            open_canvas_ratio=open_count / max(1, n),
            layout_diversity_score=unique_layouts / max(1, min(n, 10)),
        )
