"""apple-keynote-ppt v2.0.0 core toolkit package."""
from __future__ import annotations

__version__ = "2.0.0"

from .animation_engine import AnimationSequence, AnimationSpec, MotionDirector, MotionLevel
from .art_director import ArtDirectionPlan, ArtDirector, PresentationBrief, SlidePlan
from .camera_engine import CameraEngine, CameraMovePlan, get_camera_spec, list_camera_techniques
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
    set_fade_black,
    set_morph,
    set_transition,
)
from .narrative_engine import CopyMode, FactLedger, audit_grounding, distill_headline, extract_key_metrics
from .theme_engine import ThemeSpec, get_theme, list_themes, load_theme, register_theme, resolve_os_fonts

__all__ = [
    "__version__",
    "AnimationSequence",
    "AnimationSpec",
    "AppleKeynoteError",
    "ArtDirectionPlan",
    "ArtDirector",
    "BlenderUnavailableError",
    "CameraEngine",
    "CameraMovePlan",
    "CopyMode",
    "DeckBuilder",
    "FactGroundingError",
    "FactLedger",
    "InvalidParameterError",
    "LayoutSpec",
    "MaterialEngine",
    "MaterialNotFoundError",
    "MaterialSpec",
    "MorphAuditError",
    "MotionDirector",
    "MotionLevel",
    "OoxmlError",
    "PowerPointComError",
    "PresentationBrief",
    "ProtectedInputError",
    "SceneGraph",
    "SlidePlan",
    "SmartTextMatcher",
    "ThemeNotFoundError",
    "ThemeSpec",
    "TransitionInfo",
    "are_composite_siblings",
    "audit_grounding",
    "clear_transition",
    "distill_headline",
    "extract_key_metrics",
    "get_camera_spec",
    "get_layout_spec",
    "get_material_spec",
    "get_theme",
    "inspect_transition",
    "list_camera_techniques",
    "list_layouts",
    "list_materials",
    "list_themes",
    "load_theme",
    "register_theme",
    "render_layout",
    "resolve_os_fonts",
    "rgb",
    "set_fade_black",
    "set_morph",
    "set_transition",
]
