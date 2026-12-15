"""Art Direction planner deciding theme, typography, rhythm, layouts, and spatial continuity."""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from .animation_engine import MotionLevel
from .exceptions import InvalidParameterError
from .narrative_engine import CopyMode
from .theme_engine import ThemeSpec, get_theme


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
    """Complete pre-production visual and rhythmic blueprint for a deck."""

    theme: ThemeSpec
    copy_mode: CopyMode
    target_slides: int
    estimated_duration_min: float
    visual_direction: str
    color_strategy: str
    typography_strategy: str
    rhythm_summary: str
    slides: list[SlidePlan] = field(default_factory=list)
    open_canvas_ratio: float = 0.0
    layout_diversity_score: float = 0.0

    def to_dict(self) -> dict[str, Any]:
        return {
            "theme": self.theme.name,
            "copy_mode": self.copy_mode.value,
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
    """Synthesizes an anti-card-fatigue ArtDirectionPlan from a PresentationBrief."""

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

    def design(self, brief: PresentationBrief) -> ArtDirectionPlan:
        if brief.target_slides < 1:
            raise InvalidParameterError("target_slides must be >= 1")
        if brief.duration_min <= 0:
            raise InvalidParameterError("duration_min must be positive")

        theme = self.select_theme(brief)
        copy_mode = self.select_copy_mode(brief)
        n = brief.target_slides
        sec_per_slide = (brief.duration_min * 60.0) / n

        # Curated sequence pool honoring product_type and occasion without forcing fixed counts or Bento spam
        if brief.product_type == "hardware":
            mid_pool = [
                "giant_typography",
                "macro_detail",
                "exploded_view",
                "feature_spotlight",
                "device_showcase",
                "before_after",
                "technical_specification",
                "bento_grid",
                "ambient_minimal",
            ]
        elif brief.occasion in ("academic_defense", "defense") or brief.product_type == "research":
            mid_pool = [
                "cinematic_split",
                "process_flow",
                "exploded_view",
                "technical_specification",
                "data_visualization",
                "product_comparison",
                "giant_metric",
                "timeline",
                "ambient_minimal",
            ]
        else:
            mid_pool = [
                "giant_typography",
                "device_showcase",
                "feature_spotlight",
                "layered_reveal" if False else "gallery",
                "before_after",
                "data_visualization",
                "product_comparison",
                "process_flow",
                "ambient_minimal",
            ]

        slides: list[SlidePlan] = []
        for idx in range(1, n + 1):
            if idx == 1:
                layout = "hero_product" if brief.product_type in ("hardware", "hybrid") else "ambient_minimal"
                act = "opening"
                ml = MotionLevel.HERO_LAUNCH if not brief.reduced_motion else MotionLevel.SUBTLE_ENTRANCE
                cam = "camera_push_in" if not brief.reduced_motion else None
                tr = "fade"
                rel = "opening_anchor"
            elif idx == n:
                layout = "closing_statement"
                act = "closing"
                ml = MotionLevel.SUBTLE_ENTRANCE
                cam = "match_cut" if not brief.reduced_motion else None
                tr = "morph"
                rel = "closing_anchor_resolve"
            else:
                layout = mid_pool[(idx - 2) % len(mid_pool)]
                # Avoid back-to-back identical layouts
                if slides and slides[-1].layout == layout:
                    layout = mid_pool[(idx - 1) % len(mid_pool)]
                act = "problem" if idx <= max(2, n // 3) else ("solution" if idx <= (2 * n) // 3 else "proof")
                if layout in ("technical_specification", "data_visualization"):
                    ml = MotionLevel.STATIC_READ if brief.reduced_motion else MotionLevel.SUBTLE_ENTRANCE
                    cam = "focus_shift"
                elif layout in ("exploded_view", "bento_grid", "device_showcase"):
                    ml = MotionLevel.SUBTLE_ENTRANCE if brief.reduced_motion else MotionLevel.FOCAL_REVEAL
                    cam = "product_disassembly" if layout == "exploded_view" else "device_screen_zoom"
                else:
                    ml = MotionLevel.SUBTLE_ENTRANCE if brief.reduced_motion else MotionLevel.STANDARD_SWITCH
                    cam = "parallax"
                tr = "morph" if not brief.reduced_motion else "fade"
                rel = f"morph_from_s{idx - 1:02d}"

            if brief.reduced_motion and ml != MotionLevel.STATIC_READ:
                ml = MotionLevel.SUBTLE_ENTRANCE

            slides.append(
                SlidePlan(
                    slide_index=idx,
                    act=act,
                    layout=layout,
                    visual_hero=f"{layout}_hero_s{idx:02d}",
                    core_message=f"{brief.goal} — Slide {idx}",
                    motion_level=ml,
                    camera_move=cam,
                    transition_kind=tr,
                    asset_needs=["product_render"] if layout in ("hero_product", "macro_detail", "exploded_view") else [],
                    spatial_relation_prev=rel,
                    estimated_hold_sec=round(sec_per_slide, 1),
                )
            )

        open_count = sum(1 for s in slides if s.layout in OPEN_CANVAS_LAYOUTS)
        unique_layouts = len({s.layout for s in slides})
        return ArtDirectionPlan(
            theme=theme,
            copy_mode=copy_mode,
            target_slides=n,
            estimated_duration_min=brief.duration_min,
            visual_direction=f"{theme.display_name} ({theme.mode} canvas, {brief.product_type} focus)",
            color_strategy=f"Canvas #{theme.color('bg')} with primary accent #{theme.color('accent')} and 1-accent-per-slide discipline.",
            typography_strategy=f"{theme.fonts.latin_primary} + {theme.fonts.cjk_bold}; scale {theme.type_scale.slide_title:.0f}pt title / {theme.type_scale.body:.0f}pt body.",
            rhythm_summary=f"{n} slides (~{sec_per_slide:.1f}s/slide), {'reduced-motion safe' if brief.reduced_motion else 'alternating high-impact Morph & calm legibility beats'}.",
            slides=slides,
            open_canvas_ratio=open_count / max(1, n),
            layout_diversity_score=unique_layouts / max(1, min(n, 10)),
        )
