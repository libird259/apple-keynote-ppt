"""Spatial camera & Morph choreography engine for apple-keynote-ppt v2.0.0."""
from __future__ import annotations

from dataclasses import dataclass, field

from .exceptions import InvalidParameterError


@dataclass(frozen=True)
class CameraTechniqueSpec:
    """Contract describing a spatial camera or Morph choreography technique."""

    name: str
    category: str  # "camera_move" | "morph_archetype"
    implementation_mode: str  # "native_morph" | "native_3d_glb" | "prerendered_media"
    native_editable: bool
    recommended_duration_ms: int
    description: str
    honesty_note: str


@dataclass(frozen=True)
class ActorFrame:
    """Computed position/size/rotation/opacity for an actor on slide A or slide B."""

    object_id: str
    x: float
    y: float
    w: float
    h: float
    rotation: float = 0.0
    opacity: float = 1.0
    layer: str = "midground"


@dataclass
class CameraMovePlan:
    """Concrete 2-slide spatial choreography plan ready to render onto slides."""

    technique: str
    duration_ms: int
    implementation_mode: str
    native_editable: bool
    slide_a_actors: list[ActorFrame] = field(default_factory=list)
    slide_b_actors: list[ActorFrame] = field(default_factory=list)
    speaker_cue: str = ""


CAMERA_TECHNIQUES: dict[str, CameraTechniqueSpec] = {
    # 15 Spatial Camera / Motion Moves
    "camera_push_in": CameraTechniqueSpec(
        name="camera_push_in",
        category="camera_move",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1050,
        description="Zooms hero subject up while pushing peripheral framing elements outward toward canvas edges.",
        honesty_note="2.5D native PowerPoint Morph scale & edge-drift approximation of a dolly push-in.",
    ),
    "camera_pull_out": CameraTechniqueSpec(
        name="camera_pull_out",
        category="camera_move",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1050,
        description="Shrinks macro hero to reveal broader system architecture and surrounding context cards.",
        honesty_note="2.5D native PowerPoint Morph pullback from detail to overview.",
    ),
    "parallax": CameraTechniqueSpec(
        name="parallax",
        category="camera_move",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1000,
        description="Moves background glow, midground subject, and foreground labels at 0.3x / 1.0x / 1.6x horizontal speeds.",
        honesty_note="Layered 2.5D differential translation; true optical lens distortion requires Blender.",
    ),
    "match_cut": CameraTechniqueSpec(
        name="match_cut",
        category="camera_move",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=950,
        description="Locks one shared `!!` anchor's geometry/centroid across an abrupt context switch.",
        honesty_note="100% native PowerPoint Morph anchor continuity.",
    ),
    "mask_reveal": CameraTechniqueSpec(
        name="mask_reveal",
        category="camera_move",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1100,
        description="Expands a framing cutout or aperture card over the underlying hero visual.",
        honesty_note="Uses crisp geometric shape/PNG cutout scaling in native Morph; feathered luminance wipes require pre-rendered MP4.",
    ),
    "continuous_canvas": CameraTechniqueSpec(
        name="continuous_canvas",
        category="camera_move",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1050,
        description="Translates multiple wide-spaced modules synchronously as if panning across one continuous mural.",
        honesty_note="100% native uniform vector translation.",
    ),
    "focus_shift": CameraTechniqueSpec(
        name="focus_shift",
        category="camera_move",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=950,
        description="Swaps scale, elevation, and glow emphasis between primary and secondary actors.",
        honesty_note="Scale/opacity/lighting rack focus; optical bokeh blur swap uses distinct pre-blurred PNGs if needed.",
    ),
    "object_orbit": CameraTechniqueSpec(
        name="object_orbit",
        category="camera_move",
        implementation_mode="native_3d_glb",
        native_editable=True,
        recommended_duration_ms=1150,
        description="Rotates a true 3D `.glb` hardware model (`Model3D.RotationX/Y/Z`) across consecutive Morph slides.",
        honesty_note="Requires native `.glb` via PowerPoint COM (`Add3DModel`) or pre-rendered Blender turntable MP4/frames; 2D scaling is NEVER labeled as 3D orbit.",
    ),
    "depth_transition": CameraTechniqueSpec(
        name="depth_transition",
        category="camera_move",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1050,
        description="Recedes the outgoing foreground subject while bringing an occluded/background subject forward.",
        honesty_note="2.5D layered Z-order + scale transition.",
    ),
    "product_assembly": CameraTechniqueSpec(
        name="product_assembly",
        category="camera_move",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1100,
        description="Converges separated subsystem layers smoothly into a unified hardware assembly.",
        honesty_note="Native 2D/2.5D component convergence (or Blender Cycles assembly video for true 3D).",
    ),
    "product_disassembly": CameraTechniqueSpec(
        name="product_disassembly",
        category="camera_move",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1150,
        description="Explodes a compact product core radially into non-crossing subsystem cards and callouts.",
        honesty_note="Native Morph explosion from occluded seed coordinates.",
    ),
    "device_screen_zoom": CameraTechniqueSpec(
        name="device_screen_zoom",
        category="camera_move",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1100,
        description="Scales a composite device mockup (`!!dev::frame` + `!!dev::screen`) so the UI fills the stage.",
        honesty_note="100% native Morph with paired composite frame+screen coordinates.",
    ),
    "seamless_gallery": CameraTechniqueSpec(
        name="seamless_gallery",
        category="camera_move",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1000,
        description="Slides a horizontal strip of preview cards smoothly across the viewport without path crossings.",
        honesty_note="100% native monotonic horizontal conveyor Morph.",
    ),
    "layered_reveal": CameraTechniqueSpec(
        name="layered_reveal",
        category="camera_move",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1050,
        description="Fans stacked UI/glass sheets diagonally into clearly separated depth planes.",
        honesty_note="100% native stacked-plane Morph.",
    ),
    "cinematic_typography": CameraTechniqueSpec(
        name="cinematic_typography",
        category="camera_move",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=950,
        description="Morphs an identical hero keyword/numeral across scale and position while surrounding context builds in.",
        honesty_note="Uses identical string anchors so PowerPoint Morphs scale cleanly without CJK stroke ghosting.",
    ),
    # 7 Upgraded v1 Signature Morph Archetypes
    "occluded_seed_explode": CameraTechniqueSpec(
        name="occluded_seed_explode",
        category="morph_archetype",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1150,
        description="Hides subsystem cards underneath an opaque hero silhouette, then explodes them outward symmetrically.",
        honesty_note="100% native OOXML Z-order occlusion.",
    ),
    "columns_to_grid_reflow": CameraTechniqueSpec(
        name="columns_to_grid_reflow",
        category="morph_archetype",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1050,
        description="Reflows side columns into a clean 3x2 grid while bringing an off-canvas card smoothly into slot 6.",
        honesty_note="100% native monotonic grid assignment.",
    ),
    "linear_to_orbital_ring": CameraTechniqueSpec(
        name="linear_to_orbital_ring",
        category="morph_archetype",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1150,
        description="Maps a horizontal state row clockwise into an orbital ring while blooming an occluded core.",
        honesty_note="100% native non-crossing clockwise slot mapping.",
    ),
    "wake_ripple_deck_peel": CameraTechniqueSpec(
        name="wake_ripple_deck_peel",
        category="morph_archetype",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1150,
        description="Expands a concentric wake ring into an ambient halo while peeling a second device out from behind.",
        honesty_note="100% native paired device Morph.",
    ),
    "counter_glide_tilt_level": CameraTechniqueSpec(
        name="counter_glide_tilt_level",
        category="morph_archetype",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1050,
        description="Counter-glides a tilted hero display (-5 deg -> 0 deg) from off-canvas left while detail cards enter from right.",
        honesty_note="100% native rotational inertia Morph.",
    ),
    "cards_to_bento_mosaic": CameraTechniqueSpec(
        name="cards_to_bento_mosaic",
        category="morph_archetype",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1150,
        description="Snaps 2x2 module cards + off-canvas strips into an asymmetric zero-waste Apple Bento grid.",
        honesty_note="100% native Bento grid Morph.",
    ),
    "portal_flythrough_and_shatter": CameraTechniqueSpec(
        name="portal_flythrough_and_shatter",
        category="morph_archetype",
        implementation_mode="native_morph",
        native_editable=True,
        recommended_duration_ms=1200,
        description="Scales a hollow cutout portal 14x for a logo fly-through or separates 10 overlapping +0.012in slices.",
        honesty_note="Showstopper opener; use at most once per presentation.",
    ),
}


def list_camera_techniques(category: str | None = None) -> list[str]:
    """List supported spatial camera moves and Morph archetypes."""
    if category is None:
        return sorted(CAMERA_TECHNIQUES.keys())
    return sorted(k for k, v in CAMERA_TECHNIQUES.items() if v.category == category)


def get_camera_spec(name: str) -> CameraTechniqueSpec:
    """Return CameraTechniqueSpec by name."""
    key = name.strip().lower()
    if key not in CAMERA_TECHNIQUES:
        raise InvalidParameterError(f"Unknown camera technique {name!r}")
    return CAMERA_TECHNIQUES[key]


class CameraEngine:
    """Generates non-crossing 2-slide geometric choreography plans for spatial moves."""

    def __init__(self, slide_width: float = 13.333, slide_height: float = 7.5) -> None:
        self.sw = slide_width
        self.sh = slide_height

    def plan_move(
        self,
        technique: str,
        tag: str = "hero",
        count: int = 3,
        duration_ms: int | None = None,
    ) -> CameraMovePlan:
        """Build concrete Slide A -> Slide B actor bounding boxes for any of the 15 camera moves or 7 archetypes."""
        spec = get_camera_spec(technique)
        dur = duration_ms if duration_ms is not None else spec.recommended_duration_ms
        t = spec.name
        a_list: list[ActorFrame] = []
        b_list: list[ActorFrame] = []

        if t == "camera_push_in":
            a_list = [
                ActorFrame("!!glow1", 4.2, 1.3, 5.0, 5.0, layer="background"),
                ActorFrame(f"!!{tag}", 4.66, 2.25, 4.0, 3.0, layer="midground"),
                ActorFrame(f"!!{tag}_left_ctx", 0.9, 2.5, 3.0, 2.5, layer="foreground"),
                ActorFrame(f"!!{tag}_right_ctx", 9.4, 2.5, 3.0, 2.5, layer="foreground"),
            ]
            b_list = [
                ActorFrame("!!glow1", 3.4, 0.7, 6.5, 6.5, layer="background"),
                ActorFrame(f"!!{tag}", 2.66, 1.35, 8.0, 5.2, layer="midground"),
                ActorFrame(f"!!{tag}_left_ctx", -3.6, 2.5, 3.0, 2.5, layer="foreground"),
                ActorFrame(f"!!{tag}_right_ctx", 13.9, 2.5, 3.0, 2.5, layer="foreground"),
            ]
        elif t == "camera_pull_out":
            a_list = [
                ActorFrame(f"!!{tag}", 2.4, 1.25, 8.5, 5.3, layer="midground"),
                ActorFrame(f"!!{tag}_panel_l", -3.8, 2.2, 3.2, 3.6, layer="foreground"),
                ActorFrame(f"!!{tag}_panel_r", 13.9, 2.2, 3.2, 3.6, layer="foreground"),
            ]
            b_list = [
                ActorFrame(f"!!{tag}", 4.66, 2.15, 4.0, 3.0, layer="midground"),
                ActorFrame(f"!!{tag}_panel_l", 0.9, 2.15, 3.2, 3.6, layer="foreground"),
                ActorFrame(f"!!{tag}_panel_r", 9.23, 2.15, 3.2, 3.6, layer="foreground"),
            ]
        elif t == "parallax":
            a_list = [
                ActorFrame("!!glow1", 1.5, 0.8, 5.5, 5.5, layer="background"),
                ActorFrame(f"!!{tag}_mid", 2.0, 2.2, 4.2, 3.2, layer="midground"),
                ActorFrame(f"!!{tag}_fg", 3.2, 4.3, 3.4, 1.5, layer="foreground"),
            ]
            b_list = [
                ActorFrame("!!glow1", 3.0, 0.8, 5.5, 5.5, layer="background"),  # +1.5"
                ActorFrame(f"!!{tag}_mid", 5.2, 2.2, 4.2, 3.2, layer="midground"),  # +3.2"
                ActorFrame(f"!!{tag}_fg", 8.2, 4.3, 3.4, 1.5, layer="foreground"),  # +5.0"
            ]
        elif t in ("match_cut", "cinematic_typography"):
            a_list = [ActorFrame(f"!!{tag}", 3.66, 2.2, 6.0, 2.4)]
            b_list = [ActorFrame(f"!!{tag}", 0.90, 1.15, 5.2, 1.9)]
        elif t == "mask_reveal":
            a_list = [ActorFrame(f"!!{tag}_mask", 5.66, 3.1, 2.0, 1.3)]
            b_list = [ActorFrame(f"!!{tag}_mask", 0.90, 1.65, 11.53, 5.2)]
        elif t == "continuous_canvas":
            dx = -4.2
            for i in range(max(2, count)):
                ax = 0.9 + i * 4.1
                a_list.append(ActorFrame(f"!!{tag}_{i+1}", ax, 2.1, 3.7, 4.2))
                b_list.append(ActorFrame(f"!!{tag}_{i+1}", ax + dx, 2.1, 3.7, 4.2))
        elif t == "focus_shift":
            a_list = [
                ActorFrame(f"!!{tag}_a", 0.9, 1.85, 6.6, 4.6),
                ActorFrame(f"!!{tag}_b", 8.1, 2.65, 4.3, 3.0),
            ]
            b_list = [
                ActorFrame(f"!!{tag}_a", 0.9, 2.65, 4.3, 3.0),
                ActorFrame(f"!!{tag}_b", 5.8, 1.85, 6.6, 4.6),
            ]
        elif t == "object_orbit":
            a_list = [ActorFrame("!!model_3d", 4.16, 1.35, 5.0, 4.6, rotation=0.0)]
            b_list = [ActorFrame("!!model_3d", 0.90, 1.55, 5.4, 4.8, rotation=0.0)]
        elif t in ("depth_transition", "wake_ripple_deck_peel"):
            a_list = [
                ActorFrame(f"!!{tag}_back", 8.35, 1.25, 2.9, 5.1, layer="background"),
                ActorFrame(f"!!{tag}_front", 8.20, 0.95, 3.2, 5.7, layer="foreground"),
                ActorFrame("!!wake_ring", 9.25, 4.8, 1.1, 1.1, layer="midground"),
            ]
            b_list = [
                ActorFrame(f"!!{tag}_front", 6.55, 1.55, 2.75, 4.8, layer="background"),
                ActorFrame(f"!!{tag}_back", 9.55, 0.85, 3.1, 5.7, layer="foreground"),
                ActorFrame("!!wake_ring", 6.2, 0.2, 7.2, 7.2, layer="background"),
            ]
        elif t in ("product_assembly", "product_disassembly", "occluded_seed_explode"):
            cx, cy = self.sw * 0.5, self.sh * 0.52
            n = max(4, min(6, count))
            seed = [ActorFrame(f"!!mod_{i+1}", cx - 0.7, cy - 0.28, 1.4, 0.56) for i in range(n)]
            exploded = []
            half = n // 2
            for i in range(n):
                col_x = 0.90 if i < half else 9.13
                row_idx = i if i < half else i - half
                exploded.append(ActorFrame(f"!!mod_{i+1}", col_x, 2.0 + row_idx * 1.58, 3.30, 1.32))
            if t == "product_assembly":
                a_list, b_list = exploded, seed
                a_list.append(ActorFrame("!!hero_hw", cx - 1.5, cy - 1.1, 3.0, 2.2))
                b_list.append(ActorFrame("!!hero_hw", cx - 1.7, cy - 1.25, 3.4, 2.5))
            else:
                a_list = seed + [ActorFrame("!!hero_hw", cx - 1.5, 5.4, 3.0, 2.2)]
                b_list = exploded + [ActorFrame("!!hero_hw", cx - 1.4, cy - 1.1, 2.8, 2.2)]
        elif t == "device_screen_zoom":
            a_list = [
                ActorFrame(f"!!{tag}::frame", 4.92, 1.45, 3.50, 4.80),
                ActorFrame(f"!!{tag}::screen", 5.04, 1.57, 3.26, 4.56),
            ]
            b_list = [
                ActorFrame(f"!!{tag}::frame", 1.10, 0.85, 11.13, 6.20),
                ActorFrame(f"!!{tag}::screen", 1.24, 0.98, 10.85, 5.94),
            ]
        elif t == "seamless_gallery":
            n = max(3, count)
            for i in range(n):
                a_list.append(ActorFrame(f"!!gal_{i+1}", 0.9 + i * 4.2, 2.1, 3.8, 4.4))
                b_list.append(ActorFrame(f"!!gal_{i+1}", -3.3 + i * 4.2, 2.1, 3.8, 4.4))
        elif t == "layered_reveal":
            n = max(3, min(5, count))
            for i in range(n):
                a_list.append(ActorFrame(f"!!layer_{i+1}", 4.3 + i * 0.14, 2.1 + i * 0.12, 4.5, 3.6))
                b_list.append(ActorFrame(f"!!layer_{i+1}", 0.9 + i * 2.55, 2.15, 3.2, 3.8))
        elif t == "columns_to_grid_reflow":
            for i in range(6):
                if i < 3:
                    a_list.append(ActorFrame(f"!!mod_{i+1}", 0.90, 2.0 + i * 1.55, 3.3, 1.32))
                elif i < 5:
                    a_list.append(ActorFrame(f"!!mod_{i+1}", 9.13, 2.0 + (i - 3) * 1.55, 3.3, 1.32))
                else:
                    a_list.append(ActorFrame(f"!!mod_{i+1}", 13.80, 4.50, 3.3, 1.32))
                col = i % 3
                row = i // 3
                b_list.append(ActorFrame(f"!!mod_{i+1}", 0.90 + col * 3.88, 2.25 + row * 2.18, 3.70, 1.95))
        elif t == "linear_to_orbital_ring":
            for i in range(5):
                a_list.append(ActorFrame(f"!!pill{i+1}", 0.90 + i * 2.34, 3.0, 2.15, 0.95))
            a_list.append(ActorFrame("!!loop_core", 6.41, 3.22, 0.50, 0.50))
            ring = [(2.0, 3.2), (2.0, 5.3), (5.36, 6.08), (8.73, 5.3), (8.73, 3.2)]
            for i, (rx, ry) in enumerate(ring):
                b_list.append(ActorFrame(f"!!pill{i+1}", rx, ry, 2.60, 0.92))
            b_list.append(ActorFrame("!!loop_core", 5.51, 3.40, 2.30, 2.30))
        elif t == "counter_glide_tilt_level":
            a_list = [ActorFrame("!!display_hero", -6.4, 3.1, 5.5, 3.6, rotation=-5.0)]
            b_list = [ActorFrame("!!display_hero", 0.88, 2.45, 5.5, 3.6, rotation=0.0)]
            for k in range(3):
                a_list.append(ActorFrame(f"!!detail_{k}", 13.9 + k * 0.4, 2.2 + k * 1.4, 5.4, 1.15))
                b_list.append(ActorFrame(f"!!detail_{k}", 7.0, 2.2 + k * 1.4, 5.4, 1.15))
        elif t == "cards_to_bento_mosaic":
            a_list = [
                ActorFrame("!!bento_a", 0.90, 2.10, 5.65, 1.95),
                ActorFrame("!!bento_b", 6.78, 2.10, 5.65, 1.95),
                ActorFrame("!!bento_d", 0.90, 4.30, 5.65, 1.95),
                ActorFrame("!!bento_e", 6.78, 4.30, 5.65, 1.95),
                ActorFrame("!!bento_c", 13.90, 1.75, 2.90, 4.53),
                ActorFrame("!!bento_strip", 0.90, 8.05, 11.53, 0.44),
            ]
            b_list = [
                ActorFrame("!!bento_a", 0.90, 1.75, 4.85, 2.185),
                ActorFrame("!!bento_b", 5.91, 1.75, 3.46, 2.185),
                ActorFrame("!!bento_d", 0.90, 4.095, 3.15, 2.185),
                ActorFrame("!!bento_e", 4.21, 4.095, 5.16, 2.185),
                ActorFrame("!!bento_c", 9.53, 1.75, 2.90, 4.53),
                ActorFrame("!!bento_strip", 0.90, 6.42, 11.53, 0.44),
            ]
        elif t == "portal_flythrough_and_shatter":
            a_list = [ActorFrame("!!hollow_portal", 0.0, 0.0, self.sw, self.sh)]
            b_list = [ActorFrame("!!hollow_portal", -6.5 * self.sw, -6.5 * self.sh, 14.0 * self.sw, 14.0 * self.sh)]

        return CameraMovePlan(
            technique=spec.name,
            duration_ms=dur,
            implementation_mode=spec.implementation_mode,
            native_editable=spec.native_editable,
            slide_a_actors=a_list,
            slide_b_actors=b_list,
            speaker_cue=f"[⏸ 翻下页停1秒 · {spec.name} ({dur} ms)]",
        )

    @staticmethod
    def build_accordion_slices(
        total_w: float,
        total_h: float,
        n_slices: int = 10,
        overlap_in: float = 0.012,
    ) -> list[tuple[str, float, float, float, float]]:
        """Return `(name, x, y, w, h)` for anti-seam accordion shatter strips."""
        if n_slices < 2:
            raise InvalidParameterError("n_slices must be >= 2")
        slice_w = total_w / n_slices
        return [
            (f"!!slice_{i}", i * slice_w, 0.0, slice_w + (overlap_in if i < n_slices - 1 else 0.0), total_h)
            for i in range(n_slices)
        ]

    @staticmethod
    def calculate_parallax_shift(base_dx: float, layer: str) -> float:
        """Compute depth-scaled translation for `background`, `midground`, or `foreground`."""
        factors = {"background": 0.35, "midground": 1.0, "foreground": 1.55}
        if layer not in factors:
            raise InvalidParameterError(f"Unknown parallax layer {layer!r}")
        return base_dx * factors[layer]
