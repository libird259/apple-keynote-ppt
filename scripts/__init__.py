"""apple-keynote-ppt v3.1.2.dev0 core toolkit package."""
from __future__ import annotations

__version__ = "3.1.2.dev0"

from .actor_registry import ActorRecord, ActorRegistry, ActorRelation, ContinuityChain, HandoffLink, SceneNode
from .animation_engine import AnimationSequence, AnimationSpec, MotionDirector, MotionLevel
from .art_director import ArtDirectionPlan, ArtDirector, PresentationBrief, SlideInput, SlidePlan
from .camera_engine import CameraEngine, CameraMovePlan, get_camera_spec, list_camera_techniques
from .choreography_engine import (
    TRANSITION_SPECS,
    ChoreographyEngine,
    TransitionSpec,
    get_transition_spec,
    list_transitions,
)
from .continuity_engine import BridgeSlideManager, BridgeSlideRecord, ContinuityEngine, LogicalPageMap, is_bridge_slide
from .deck_builder import DeckBuilder
from .exceptions import (
    AppleKeynoteError,
    BlenderUnavailableError,
    FactGroundingError,
    InvalidParameterError,
    MaterialNotFoundError,
    MorphAuditError,
    OoxmlError,
    PowerPointComError,
    ProtectedInputError,
    ThemeNotFoundError,
)
from .layout_catalog import LayoutSpec, get_layout_spec, list_layouts, render_layout
from .material_engine import MaterialEngine, MaterialSpec, get_material_spec, list_materials, rgb
from .morph_engine import (
    SceneGraph,
    SmartTextMatcher,
    TransitionInfo,
    are_composite_siblings,
    clear_transition,
    inspect_transition,
    mark_cut_intent,
    read_deck_meta,
    set_fade_black,
    set_morph,
    set_transition,
    write_deck_meta,
)
from .motion_timeline import EasingCurve, MotionTimeline, TimelineAction, TimelineStage, TimingRelation
from .narrative_engine import CopyMode, FactLedger, audit_grounding, distill_headline, extract_key_metrics
from .theme_engine import ThemeSpec, get_theme, list_themes, load_theme, register_theme, resolve_os_fonts
from .transition_audit import audit_continuity
from .transition_planner import MotionIntensity, StoryboardBeat, TransitionPlanner

__all__ = [
    "__version__",
    "ActorRecord",
    "ActorRegistry",
    "ActorRelation",
    "AnimationSequence",
    "AnimationSpec",
    "AppleKeynoteError",
    "ArtDirectionPlan",
    "ArtDirector",
    "BlenderUnavailableError",
    "BridgeSlideManager",
    "BridgeSlideRecord",
    "CameraEngine",
    "CameraMovePlan",
    "ChoreographyEngine",
    "ContinuityChain",
    "ContinuityEngine",
    "CopyMode",
    "DeckBuilder",
    "EasingCurve",
    "FactGroundingError",
    "FactLedger",
    "HandoffLink",
    "InvalidParameterError",
    "LayoutSpec",
    "LogicalPageMap",
    "MaterialEngine",
    "MaterialNotFoundError",
    "MaterialSpec",
    "MorphAuditError",
    "MotionDirector",
    "MotionIntensity",
    "MotionLevel",
    "MotionTimeline",
    "OoxmlError",
    "PowerPointComError",
    "PresentationBrief",
    "ProtectedInputError",
    "SceneGraph",
    "SceneNode",
    "SlideInput",
    "SlidePlan",
    "SmartTextMatcher",
    "StoryboardBeat",
    "TRANSITION_SPECS",
    "ThemeNotFoundError",
    "ThemeSpec",
    "TimelineAction",
    "TimelineStage",
    "TimingRelation",
    "TransitionInfo",
    "TransitionPlanner",
    "TransitionSpec",
    "are_composite_siblings",
    "audit_continuity",
    "audit_grounding",
    "clear_transition",
    "distill_headline",
    "extract_key_metrics",
    "get_camera_spec",
    "get_layout_spec",
    "get_material_spec",
    "get_theme",
    "get_transition_spec",
    "inspect_transition",
    "mark_cut_intent",
    "is_bridge_slide",
    "list_camera_techniques",
    "list_layouts",
    "list_materials",
    "list_themes",
    "list_transitions",
    "load_theme",
    "read_deck_meta",
    "register_theme",
    "render_layout",
    "resolve_os_fonts",
    "rgb",
    "set_fade_black",
    "set_morph",
    "set_transition",
    "write_deck_meta",
]
