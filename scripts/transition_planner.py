"""Storyboard & Transition Planner connecting ArtDirector, MotionIntensity, and ContinuityEngine."""
from __future__ import annotations

from dataclasses import asdict, dataclass, field
from enum import Enum
from typing import Any


class MotionIntensity(str, Enum):
    """Four explicit deck-wide motion intensity levels."""

    MINIMAL = "minimal"
    BALANCED = "balanced"
    CINEMATIC = "cinematic"
    SHOWCASE = "showcase"


@dataclass
class StoryboardBeat:
    """Explicit transition storyboard answering all 8 spatial continuity design questions."""

    from_slide: int
    to_slide: int
    prev_hero: str
    next_hero: str
    handoff_actor: str
    persisting_actors: list[str] = field(default_factory=list)
    exiting_actors: list[str] = field(default_factory=list)
    entering_actors: list[str] = field(default_factory=list)
    eye_path: str = "center -> left -> right"
    narrative_meaning: str = ""
    recommended_transition: str = "hero_to_feature"
    duration_ms: int = 950

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


class TransitionPlanner:
    """Plans meaningful cross-slide transitions matched to layout transitions & MotionIntensity."""

    def __init__(self, intensity: MotionIntensity | str = MotionIntensity.BALANCED) -> None:
        self.intensity = intensity if isinstance(intensity, MotionIntensity) else MotionIntensity(str(intensity).lower())

    @staticmethod
    def recommend_transition(from_layout: str, to_layout: str, intensity: MotionIntensity) -> tuple[str, int]:
        if intensity == MotionIntensity.MINIMAL:
            return ("object_to_object", 700)

        pair_map = {
            ("hero_product", "feature_spotlight"): ("hero_to_feature", 1050),
            ("hero_product", "exploded_view"): ("radial_explode", 1150),
            ("hero_product", "macro_detail"): ("infinite_push_in", 1100),
            ("giant_typography", "hero_product"): ("typography_to_object", 1050),
            ("hero_product", "giant_typography"): ("object_to_typography", 1000),
            ("feature_spotlight", "macro_detail"): ("feature_to_detail", 1050),
            ("macro_detail", "exploded_view"): ("detail_to_overview", 1050),
            ("exploded_view", "process_flow"): ("grid_to_architecture", 1050),
            ("process_flow", "hero_product"): ("architecture_to_product", 1100),
            ("device_showcase", "full_bleed"): ("device_to_fullscreen", 1100),
            ("full_bleed", "device_showcase"): ("fullscreen_to_device", 1100),
            ("giant_metric", "data_visualization"): ("number_to_chart", 1050),
            ("data_visualization", "giant_metric"): ("chart_to_metric", 1050),
            ("timeline", "feature_spotlight"): ("timeline_to_feature", 1050),
            ("gallery", "bento_grid"): ("bento_magnetic_merge", 1150),
            ("before_after", "bento_grid"): ("bento_magnetic_merge", 1150),
            ("exploded_view", "bento_grid"): ("bento_magnetic_merge", 1150),
        }
        if (from_layout, to_layout) in pair_map:
            return pair_map[(from_layout, to_layout)]
        if to_layout == "bento_grid":
            return ("bento_magnetic_merge", 1150)
        if to_layout == "exploded_view":
            return ("radial_explode", 1150)
        if to_layout == "device_showcase":
            return ("fullscreen_to_device", 1050)
        if to_layout == "gallery":
            return ("continuous_horizontal_pan", 1000)
        if to_layout == "closing_statement":
            return ("object_to_typography", 950)
        return ("hero_to_feature" if intensity in (MotionIntensity.CINEMATIC, MotionIntensity.SHOWCASE) else "object_to_object", 950)

    def build_storyboard(self, slides_plan: list[Any]) -> list[StoryboardBeat]:
        """Generate explicit StoryboardBeat entries across all consecutive slide pairs."""
        beats: list[StoryboardBeat] = []
        for idx in range(len(slides_plan) - 1):
            sa = slides_plan[idx]
            sb = slides_plan[idx + 1]
            trans, dur = self.recommend_transition(sa.layout, sb.layout, self.intensity)
            hero_a = sa.visual_hero
            hero_b = sb.visual_hero
            handoff = hero_a
            beats.append(
                StoryboardBeat(
                    from_slide=sa.slide_index,
                    to_slide=sb.slide_index,
                    prev_hero=hero_a,
                    next_hero=hero_b,
                    handoff_actor=handoff,
                    persisting_actors=[handoff],
                    exiting_actors=[f"{sa.layout}_secondary"],
                    entering_actors=[f"{sb.layout}_copy"],
                    eye_path=f"{sa.layout} focal -> {trans} -> {sb.layout} focal",
                    narrative_meaning=f"Bridge '{sa.core_message}' into '{sb.core_message}' via {trans}",
                    recommended_transition=trans,
                    duration_ms=dur,
                )
            )
        return beats
