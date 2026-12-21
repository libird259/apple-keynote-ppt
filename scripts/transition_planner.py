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


_FAMILY_MAP = {
    "zoom_in": "zoom",
    "zoom_out": "zoom",
    "handoff_zoom_in": "zoom",
    "handoff_zoom_out": "zoom",
    "infinite_push_in": "zoom",
    "infinite_pull_out": "zoom",
    "portal_zoom": "zoom",
    "shape_mask_expansion": "zoom",
    "device_to_fullscreen": "zoom",
    "fullscreen_to_device": "zoom",
    "pan_horizontal": "pan_glide",
    "pan_vertical": "pan_glide",
    "continuous_horizontal_pan": "pan_glide",
    "continuous_vertical_scroll": "pan_glide",
    "diagonal_camera_travel": "pan_glide",
    "multi_layer_parallax": "pan_glide",
    "canvas_glide": "pan_glide",
    "rotate_orbit": "rotate",
    "camera_rotation_3d": "rotate",
    "orbit_camera": "rotate",
    "object_to_typography": "type_relay",
    "typography_to_object": "type_relay",
    "type_relay": "type_relay",
    "optical_scan": "optical_scan",
    "radial_explode": "choreography",
    "magnetic_assembly": "choreography",
    "magnetic_converge": "choreography",
    "layer_separation": "choreography",
    "multi_actor_reflow": "choreography",
    "bento_magnetic_merge": "choreography",
    "stack_peel": "choreography",
    "stack_collapse": "closing_settle",
    "split_gate": "bilateral_split",
    "hero_to_feature": "bilateral_split",
    "chart_to_metric": "data_chart",
    "number_to_chart": "data_chart",
}


def motion_family_for(pattern: str | None) -> str:
    """Group concrete transition/pattern names into broad perceptual motion families."""
    if not pattern:
        return "none"
    p = pattern.strip().lower()
    if p in _FAMILY_MAP:
        return _FAMILY_MAP[p]
    if p.startswith("handoff_"):
        inner = p.removeprefix("handoff_")
        if inner in _FAMILY_MAP:
            return _FAMILY_MAP[inner]
    if "zoom" in p:
        return "zoom"
    if "pan" in p or "scroll" in p or "glide" in p:
        return "pan_glide"
    if "rotat" in p or "orbit" in p:
        return "rotate"
    if "fade" in p or "none" in p or "cut" in p:
        return "cut_or_fade"
    return "reposition"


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
    transition_kind: str = "morph"
    reason: str = ""
    lead_actor: str = ""
    local_anchor: tuple[float, float] | None = None
    target_local_anchor: tuple[float, float] | None = None
    motion_family: str = ""
    secondary_effects: list[str] = field(default_factory=list)
    intended_pace: str = ""
    resolved_path: str = ""
    fallback_reason: str = ""
    semantic_link: dict[str, Any] = field(default_factory=dict)
    timing_basis: str = ""
    candidates_considered: list[dict[str, Any]] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


class TransitionPlanner:
    """Plans meaningful cross-slide transitions matched to layout transitions & MotionIntensity."""

    def __init__(self, intensity: MotionIntensity | str = MotionIntensity.BALANCED) -> None:
        self.intensity = (
            intensity if isinstance(intensity, MotionIntensity) else MotionIntensity(str(intensity).lower())
        )

    # Pick an action that explains the relationship between the two layouts.
    # Generic pairs get a dissolve, not an unrelated product demonstration.
    PAIRS = {
        ("hero_product", "picture_handoff"): ("hero_to_feature", 860),
        ("picture_handoff", "macro_detail"): ("feature_to_detail", 960),
        ("hero_product", "feature_spotlight"): ("hero_to_feature", 840),
        ("hero_product", "exploded_view"): ("radial_explode", 1330),
        ("hero_product", "macro_detail"): ("infinite_push_in", 1150),
        ("macro_detail", "hero_product"): ("infinite_pull_out", 1020),
        ("giant_typography", "hero_product"): ("typography_to_object", 1120),
        ("hero_product", "giant_typography"): ("object_to_typography", 810),
        ("feature_spotlight", "macro_detail"): ("feature_to_detail", 880),
        ("macro_detail", "exploded_view"): ("detail_to_overview", 1040),
        ("exploded_view", "process_flow"): ("grid_to_architecture", 850),
        ("exploded_view", "hero_product"): ("magnetic_assembly", 1220),
        ("process_flow", "hero_product"): ("architecture_to_product", 1190),
        ("device_showcase", "full_bleed"): ("device_to_fullscreen", 770),
        ("full_bleed", "device_showcase"): ("fullscreen_to_device", 690),
        ("device_showcase", "feature_spotlight"): ("ui_element_extraction", 650),
        ("full_bleed", "feature_spotlight"): ("ui_element_extraction", 620),
        ("feature_spotlight", "device_showcase"): ("ui_element_reintegration", 600),
        ("device_showcase", "device_showcase"): ("cross_device_handoff", 680),
        ("giant_metric", "data_visualization"): ("number_to_chart", 740),
        ("data_visualization", "giant_metric"): ("chart_to_metric", 820),
        ("timeline", "feature_spotlight"): ("timeline_to_feature", 750),
        ("gallery", "bento_grid"): ("bento_magnetic_merge", 920),
        ("before_after", "bento_grid"): ("bento_magnetic_merge", 940),
        ("exploded_view", "bento_grid"): ("bento_magnetic_merge", 960),
    }

    @classmethod
    def recommend_transition(cls, from_layout: str, to_layout: str, intensity: MotionIntensity) -> tuple[str, int]:
        if intensity == MotionIntensity.MINIMAL:
            return "fade", 240
        action, ms = cls.PAIRS.get(
            (from_layout, to_layout),
            {
                "exploded_view": ("radial_explode", 1210),
                "macro_detail": ("infinite_push_in", 1060),
                "gallery": ("continuous_horizontal_pan", 860),
                "closing_statement": ("fade", 530),
                "technical_specification": ("fade", 290),
                "data_visualization": ("fade", 350),
                "process_flow": ("fade", 380),
                "device_showcase": ("fade", 420),
                "bento_grid": ("bento_magnetic_merge", 980),
            }.get(to_layout, ("fade", 400)),
        )
        factor = {"balanced": 0.86, "cinematic": 1.09, "showcase": 1.23}[intensity]
        return action, round(ms * factor / 10) * 10

    def build_storyboard(self, slides_plan: list[Any], *, profile="general", outline=False) -> list[StoryboardBeat]:
        """Compile proposals. Only explicitly shared pictures or values establish identity."""
        beats = []
        for source, dest in zip(slides_plan, slides_plan[1:]):
            prev = getattr(source, "subjects", [])
            following = getattr(dest, "subjects", [])
            shared = [name for name in prev if name in following]
            action, ms = self.recommend_transition(source.layout, dest.layout, self.intensity)
            reason = "layout"
            if getattr(dest, "must_be_static", False):
                action, ms, reason = "none", 0, "static"
            elif self.intensity == MotionIntensity.MINIMAL:
                action, ms, reason = "fade", 240, "reduced_motion"
            elif dest.layout == "closing_statement" and source.layout in ("macro_detail", "full_bleed") and not shared:
                action, ms, reason = "fade", 450, "closing"
            elif dest.layout == "technical_specification":
                action, ms, reason = "fade", 280, "reading"
            elif profile == "research" and dest.layout not in (
                "giant_metric",
                "data_visualization",
                "feature_spotlight",
            ):
                action, ms, reason = "fade", 320, "research_reading"
            elif shared and shared[0].startswith("!!phrase_"):
                action = "object_to_object"
                ms, reason = (820 if self.intensity == MotionIntensity.CINEMATIC else 940), "phrase_relay"
            elif (shared and dest.layout == "closing_statement"
                  and self.intensity in (MotionIntensity.BALANCED, MotionIntensity.CINEMATIC, MotionIntensity.SHOWCASE)):
                action, ms, reason = "object_to_object", (860 if self.intensity == MotionIntensity.BALANCED else 980), "closing_reframe"
            elif not outline and not shared:
                action, ms, reason = "fade", min(490, ms), "new_subject"
            elif shared and action == "fade" and dest.layout not in ("closing_statement", "data_visualization"):
                action, ms, reason = (
                    "object_to_object",
                    {"balanced": 620, "cinematic": 830, "showcase": 960}[self.intensity.value],
                    "shared_subject",
                )

            if action not in ("fade", "none"):
                # Preserve a known subject. The renderer checks the actual poses before writing Morph.
                if shared and not outline and profile != "research":
                    if beats and beats[-1].handoff_actor in shared:
                        anchor = beats[-1].handoff_actor
                        shared = [anchor, *(name for name in shared if name != anchor)]
                        reason = "continue_subject"
                    if profile == "software":
                        ms = round(ms * 0.85 / 10) * 10
                elif any(b.recommended_transition == action for b in beats[-2:]):
                    action, ms, reason = "fade", 360, "recent_repeat"
                elif len(beats) >= 2 and all(b.transition_kind == "morph" for b in beats[-2:]):
                    action, ms, reason = "fade", 390, "reading_pause"
                elif profile == "software":
                    ms = round(ms * 0.85 / 10) * 10
                elif profile == "research":
                    ms = min(ms, 640)

            kind = action if action in ("fade", "none") else "morph"
            lead = shared[0] if shared and kind == "morph" else ""
            beats.append(
                StoryboardBeat(
                    from_slide=source.slide_index,
                    to_slide=dest.slide_index,
                    prev_hero=source.visual_hero,
                    next_hero=dest.visual_hero,
                    handoff_actor=lead,
                    persisting_actors=shared,
                    exiting_actors=[key for key in prev if key not in shared],
                    entering_actors=[key for key in following if key not in shared],
                    eye_path=f"{source.layout} -> {dest.layout}",
                    narrative_meaning=f"{source.core_message} → {dest.core_message}",
                    recommended_transition=action,
                    duration_ms=ms,
                    transition_kind=kind,
                    reason=reason,
                    lead_actor=lead,
                    motion_family=motion_family_for(action),
                    intended_pace=f"{self.intensity.value}:{ms}ms",
                    resolved_path=kind,
                )
            )
        return beats
