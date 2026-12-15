"""36-transition spatial relay choreography engine (`apple-keynote-ppt` v2.1.1)."""
from __future__ import annotations

import json
import math
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

from .actor_registry import ActorRecord, ActorRelation, HandoffLink
from .exceptions import InvalidParameterError
from .morph_engine import set_morph
from .motion_timeline import EasingCurve, MotionTimeline, TimelineAction, TimelineStage, TimingRelation


@dataclass(frozen=True)
class TransitionSpec:
    """Complete specification contract for one of the 36 spatial relay transitions."""

    number: int
    transition_id: str
    category: str  # A_subject_handoff | B_assembly | C_camera_continuity | D_ui_device | E_data_structure | F_advanced_reveal
    display_name: str
    native_mode: str  # native_morph | native_3d_glb | bridge_assisted_morph | media_assisted
    requires_bridge: bool
    duration_ms: int
    start_state: str
    end_state: str
    naming_strategy: str
    z_order_rule: str
    use_cases: tuple[str, ...]
    fallback: str
    media_note: str = "100% native PowerPoint OOXML shapes & Morph"

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def _spec(
    number: int,
    tid: str,
    cat: str,
    name: str,
    dur: int,
    start: str,
    end: str,
    naming: str,
    z_rule: str,
    uses: tuple[str, ...],
    fallback: str,
    native_mode: str = "native_morph",
    requires_bridge: bool = False,
    media_note: str = "100% native PowerPoint OOXML shapes & Morph",
) -> TransitionSpec:
    return TransitionSpec(
        number=number,
        transition_id=tid,
        category=cat,
        display_name=name,
        native_mode=native_mode,
        requires_bridge=requires_bridge,
        duration_ms=dur,
        start_state=start,
        end_state=end,
        naming_strategy=naming,
        z_order_rule=z_rule,
        use_cases=uses,
        fallback=fallback,
        media_note=media_note,
    )


TRANSITION_SPECS: dict[str, TransitionSpec] = {
    s.transition_id: s
    for s in [
        # A. Subject Handoff (01-06)
        _spec(1, "hero_to_feature", "A_subject_handoff", "Hero To Feature", 1050,
              "Hero centered large; feature cards occluded underneath hero.",
              "Hero docked left; feature cards fanned out right with staggered copy.",
              "!!{actor}, !!{actor}_feat_1..3", "Hero sits above occluded seeds on Slide A.",
              ("Product intro -> feature breakdown", "Hardware overview -> key specs"),
              "Left-align hero directly with gentle fade."),
        _spec(2, "feature_to_detail", "A_subject_handoff", "Feature To Detail", 1050,
              "Compact feature card among siblings on Slide A.",
              "Selected card expands into full detail panel while siblings glide off-canvas.",
              "!!{actor}_focus, !!{actor}_sib_1..2", "Focus card elevated above receding siblings.",
              ("Drill-down into one capability", "Module deep dive"),
              "Cross-fade into detail slide."),
        _spec(3, "detail_to_overview", "A_subject_handoff", "Detail To Overview", 1050,
              "Enlarged detail panel dominating Slide A.",
              "Detail shrinks cleanly into its overview grid slot while surrounding modules enter.",
              "!!{actor}_focus, !!{actor}_ov_1..3", "Overview siblings staged off-canvas or occluded behind focus.",
              ("Return from deep dive to system map",),
              "Shrink detail with subtle fade."),
        _spec(4, "object_to_object", "A_subject_handoff", "Object To Object", 950,
              "Source visual silhouette at left/center.",
              "Target visual shares matching silhouette/centroid & takes over color/role.",
              "!!{actor}_morph_bridge", "Single persistent geometric carrier matched 1-to-1.",
              ("Metaphor handoff", "Icon-to-hardware relay"),
              "Matched cross-fade."),
        _spec(5, "object_to_typography", "A_subject_handoff", "Object To Typography", 1000,
              "Centered hero object dominating Slide A.",
              "Object shrinks into headline badge slot while giant display type steals focus.",
              "!!{actor}_badge", "Badge sits cleanly beside giant headline.",
              ("Visual hook -> bold thesis statement",),
              "Direct cut to giant typography."),
        _spec(6, "typography_to_object", "A_subject_handoff", "Typography To Object", 1050,
              "Giant headline centered; hero object occluded underneath a clean backing pill.",
              "Headline shrinks into compact eyebrow pill while hero object emerges forward.",
              "!!{actor}_anchor, !!{actor}_subject", "Subject ordered behind anchor pill on Slide A, forward on Slide B.",
              ("Thesis statement -> product reveal",),
              "Fade-in hero below headline."),

        # B. Assembly & Disassembly (07-12)
        _spec(7, "radial_explode", "B_assembly", "Radial Explode", 1150,
              "Core hero covers N occluded child modules strictly inside opaque bounds.",
              "Core centers; child modules radiate symmetrically without crossing paths.",
              "!!{actor}_core, !!{actor}_part_1..N", "part_1..N created BEFORE core on Slide A (z_seed < z_core).",
              ("Hardware teardown", "Subsystem architecture"),
              "Direct grid appearance of modules."),
        _spec(8, "magnetic_assembly", "B_assembly", "Magnetic Assembly", 1100,
              "Peripheral modules arranged around canvas edges.",
              "Modules converge inward behind emerging unified product core.",
              "!!{actor}_core, !!{actor}_part_1..N", "Converging parts tuck behind core on Slide B.",
              ("Architecture synthesis -> unified product",),
              "Fade-out parts into product slide."),
        _spec(9, "layer_separation", "B_assembly", "Layer Separation", 1100,
              "Six registered Blender parts share a common camera.",
              "Six editable pictures separate along a diagonal.",
              "!!{actor}::foot, board, copper, rotor, grille, dial", "Strict front-to-back Z-order preserved.",
              ("Thermal stack", "Software architecture layers"),
              "Stacked list diagram."),
        _spec(10, "stack_peel", "B_assembly", "Stack Peel", 1050,
              "Cards stacked tightly with subtle angular/pixel offset.",
              "Cards deal out sequentially side-by-side in monotonic order.",
              "!!{actor}_card_1..N", "Top card sits highest on Slide A, fanned left-to-right on Slide B.",
              ("Multi-feature card deck", "Workflow steps"),
              "Sequential horizontal fade-in."),
        _spec(11, "stack_collapse", "B_assembly", "Stack Collapse", 1000,
              "Fanned cards distributed across canvas.",
              "Cards collapse cleanly back into one unified hero stack/anchor.",
              "!!{actor}_card_1..N", "Converging stack yields focus to top card.",
              ("Consolidating options -> chosen path",),
              "Fade to summary card."),
        _spec(12, "bento_magnetic_merge", "B_assembly", "Bento Magnetic Merge", 1150,
              "4+2 distributed feature tiles and off-canvas strip.",
              "Asymmetric zero-waste Apple Bento panorama + verification strip.",
              "!!bento_a, !!bento_b, !!bento_c, !!bento_d, !!bento_e, !!bento_strip", "All Bento tiles non-crossing monotonic assignment.",
              ("Executive feature summary", "At-a-glance recap"),
              "Static Bento grid."),

        # C. Camera Continuity (13-20)
        _spec(13, "infinite_push_in", "C_camera_continuity", "Infinite Push In", 1150,
              "Full product + framing context on Slide A.",
              "Product scales 2.2x+ so internal core/screen fills stage while context drifts off-canvas.",
              "!!{actor}, !!{actor}_ctx_l, !!{actor}_ctx_r", "Core detail layer sits atop hero center.",
              ("Zoom into chip/OLED/UI",),
              "Standard scale-up Morph."),
        _spec(14, "infinite_pull_out", "C_camera_continuity", "Infinite Pull Out", 1150,
              "Macro close-up filling center of Slide A.",
              "Macro shrinks into system hub while peripheral cards enter from off-canvas.",
              "!!{actor}, !!{actor}_ctx_l, !!{actor}_ctx_r", "Peripheral cards staged strictly outside [0,SW]x[0,SH] on Slide A.",
              ("Macro detail -> full ecosystem",),
              "Shrink hero with fade."),
        _spec(15, "continuous_horizontal_pan", "C_camera_continuity", "Continuous Horizontal Pan", 1050,
              "Panel A centered, Panel B peeking/off-canvas right.",
              "Entire virtual canvas shifts left by dx so Panel B centers cleanly.",
              "!!{actor}_pan_1..N", "Uniform delta-x vector across all virtual canvas actors.",
              ("Wide storyboard", "Multi-chapter horizontal tour"),
              "Push left transition."),
        _spec(16, "continuous_vertical_scroll", "C_camera_continuity", "Continuous Vertical Scroll", 1050,
              "Upper section centered; lower section staged off-canvas bottom.",
              "Upper section scrolls off-canvas top while lower section glides into center.",
              "!!{actor}_sec_1..N", "Strict negative delta-y scroll matching Apple web feel.",
              ("Web-style product narrative scroll",),
              "Push up transition."),
        _spec(17, "diagonal_camera_travel", "C_camera_continuity", "Diagonal Camera Travel", 1050,
              "Actors positioned upper-right / center.",
              "Synchronized diagonal vector (-dx, -dy) shifts viewport smoothly across canvas.",
              "!!{actor}_diag_1..N", "Consistent diagonal vector prevents path crossings.",
              ("Spatial map navigation",),
              "Linear Morph shift."),
        _spec(18, "multi_layer_parallax", "C_camera_continuity", "Multi-layer Parallax", 1050,
              "Background glow, midground hero, foreground HUD aligned left.",
              "Layers translate at 0.35x / 1.0x / 1.55x horizontal speeds creating depth.",
              "!!glow1, !!{actor}_mid, !!{actor}_fg", "Strict Background < Midground < Foreground Z-order.",
              ("Depth separation across editorial splits",),
              "Uniform translation."),
        _spec(19, "orbit_camera", "C_camera_continuity", "Orbit Camera", 1150,
              "Product 3D `.glb` (or hero angle A) on right.",
              "Product rotates via native `Model3D.RotationX/Y/Z` (or matched Blender angle B) on left.",
              "!!{actor}_orbit", "Two native poses share one embedded GLB with fallback pictures.",
              ("360° industrial design showcase",),
              "Cross-fade between multi-angle Blender PNG renders.",
              native_mode="native_3d_glb",
              media_note="Paired native PowerPoint 3D transforms. Other viewers may display static images."),
        _spec(20, "portal_zoom", "C_camera_continuity", "Portal Zoom", 1200,
              "Cutout frame/ring centered around next-scene preview.",
              "Cutout portal scales 12x off-canvas while inner scene expands to full frame.",
              "!!{actor}_portal, !!{actor}_inner", "Portal PNG/ring sits above inner scene.",
              ("Opening title fly-through", "Entering device/lens"),
              "Fade through black."),

        # D. UI & Device Handoff (21-26)
        _spec(21, "device_to_fullscreen", "D_ui_device", "Device To Fullscreen", 1100,
              "Framed device mockup (`!!dev::frame` + `!!dev::screen`) on stage.",
              "Screen (`!!dev::screen`) scales to full-bleed canvas while bezel moves off-canvas.",
              "!!{actor}::frame, !!{actor}::screen", "Screen layered directly over matching frame.",
              ("Entering live software workflow",),
              "Zoom whole device."),
        _spec(22, "fullscreen_to_device", "D_ui_device", "Fullscreen To Device", 1100,
              "Fullscreen UI filling Slide A.",
              "UI shrinks accurately back inside `!!dev::frame` on Slide B.",
              "!!{actor}::frame, !!{actor}::screen", "Bezel returns cleanly from off-canvas.",
              ("Returning from app demo to hardware context",),
              "Fade into device mockup."),
        _spec(23, "cross_device_handoff", "D_ui_device", "Cross Device Handoff", 1100,
              "Active UI window on Desktop (`!!hand_ui`) with Phone staged off-canvas right.",
              "Desktop recedes left while identical `!!hand_ui` transfers cleanly onto Phone screen.",
              "!!{actor}_ui, !!{actor}_desk::frame, !!{actor}_phone::frame", "Shared UI card sits above target bezel.",
              ("Ecosystem continuity Desktop -> Tablet -> Phone",),
              "Side-by-side device comparison."),
        _spec(24, "ui_element_extraction", "D_ui_device", "UI Element Extraction", 1050,
              "Full UI dashboard containing widget `!!{actor}_widget`.",
              "Dashboard recedes & dims left while widget extracts and scales up right.",
              "!!{actor}_host, !!{actor}_widget", "Extracted widget z-order > host UI.",
              ("Explaining one interactive control",),
              "Highlighted callout box."),
        _spec(25, "ui_element_reintegration", "D_ui_device", "UI Element Reintegration", 1050,
              "Enlarged spotlight widget on Slide A.",
              "Widget shrinks cleanly back into its exact host UI slot as dashboard restores.",
              "!!{actor}_host, !!{actor}_widget", "Widget stays above host slot.",
              ("Returning control back to full dashboard",),
              "Fade back to full dashboard."),
        _spec(26, "wake_ripple", "D_ui_device", "Wake Ripple", 1150,
              "Small concentric ring `!!wake_ring` centered over device action button.",
              "Ring blooms 7x into soft ambient stage halo while active UI peels out.",
              "!!wake_ring, !!{actor}_ui", "Halo expands smoothly behind foreground UI.",
              ("Tap/wake interaction -> active console",),
              "Glow intensity pulse."),

        # E. Data & Structure Handoff (27-32)
        _spec(27, "number_to_chart", "E_data_structure", "Number To Chart", 1050,
              "Giant metric pill (`!!{actor}_metric`) centered on Slide A.",
              "Metric pill docks as highlighted bar/label on full comparison chart.",
              "!!{actor}_metric, !!{actor}_bar_hi", "Chart context bars staged off-canvas or fade-in.",
              ("Headline claim -> empirical chart proof",),
              "Direct cut to chart."),
        _spec(28, "chart_to_metric", "E_data_structure", "Chart To Metric", 1050,
              "Full bar chart with highlighted winning bar (`!!{actor}_metric`).",
              "Winning bar expands into centered monumental KPI readout.",
              "!!{actor}_metric", "Secondary bars recede off-canvas.",
              ("Chart exploration -> singular takeaway KPI",),
              "Fade to giant metric."),
        _spec(29, "list_to_orbit", "E_data_structure", "List To Orbit", 1150,
              "5 horizontal state pills + occluded `!!loop_core` behind middle pill.",
              "Pills map clockwise (non-crossing!) around expanded central loop core.",
              "!!pill1..5, !!loop_core", "Clockwise monotonic assignment prevents center crossing.",
              ("Sequential pipeline -> non-blocking event loop",),
              "Static ring diagram."),
        _spec(30, "grid_to_architecture", "E_data_structure", "Grid To Architecture", 1050,
              "Uniform 2x2 or 3x2 feature grid.",
              "Modules reposition into layered system architecture while connectors animate in.",
              "!!{actor}_mod_1..4", "Connectors appear last in Stage 4.",
              ("Feature list -> connected system architecture",),
              "Static architecture slide."),
        _spec(31, "timeline_to_feature", "E_data_structure", "Timeline To Feature", 1050,
              "Horizontal milestone track with highlighted node `!!{actor}_node`.",
              "Highlighted milestone expands into full feature spotlight card.",
              "!!{actor}_node", "Track recedes cleanly off-canvas left.",
              ("Roadmap -> deep dive on key milestone",),
              "Fade to milestone detail."),
        _spec(32, "architecture_to_product", "E_data_structure", "Architecture To Product", 1100,
              "Four architecture blocks next to the product.",
              "Blocks converge inward behind the emerging physical product hero.",
              "!!{actor}_mod_1..4, !!{actor}::part", "Modules sit behind emerging product on Slide B.",
              ("System theory -> physical product realization",),
              "Fade to product slide."),

        # F. Advanced Reveals (33-36)
        _spec(33, "foreground_wipe", "F_advanced_reveal", "Foreground Wipe", 750,
              "Scene A with foreground wipe bar staged off-canvas left.",
              "Bridge Slide covers frame at t50 while background swaps cleanly -> wipe exits right on Slide B.",
              "!!{actor}_wiper", "Wiper remains top-most Z-order across A -> Bridge -> B.",
              ("Hard context reset between acts",),
              "Push or Wipe native slide transition.",
              native_mode="bridge_assisted_morph",
              requires_bridge=True,
              media_note="Uses auto-advance Bridge Slide (`advTm=50`) so wiper sweeps completely across screen in one click."),
        _spec(34, "split_gate", "F_advanced_reveal", "Split Gate", 1100,
              "Two opaque gate panels meeting at x=6.666\" concealing hero underneath.",
              "Left & right gates slide outward off-canvas revealing hero subject.",
              "!!{actor}_gate_l, !!{actor}_gate_r, !!{actor}_hero", "Gates sit strictly above concealed hero on Slide A.",
              ("Dramatic keynote act reveal",),
              "Split transition."),
        _spec(35, "accordion_reveal", "F_advanced_reveal", "Accordion Reveal", 1100,
              "10 vertical image strips (`!!slice_0..9`, +0.012\" overlap) staggered/compressed.",
              "Strips align seamlessly into a continuous full-width visual canvas.",
              "!!slice_0..9", "Requires 10 pre-sliced PNG strips with +0.012in seam overlap.",
              ("Editorial poster reveal", "Hardware silhouette shatter/assemble"),
              "Single full image fade-in.",
              native_mode="media_assisted",
              media_note="Uses Pillow-sliced PNG strips with +0.012in anti-aliasing overlap."),
        _spec(36, "shape_mask_expansion", "F_advanced_reveal", "Shape Mask Expansion", 1050,
              "Compact rounded-pill or circular aperture framing a preview.",
              "Aperture expands to full-stage framing card as interior copy builds in.",
              "!!{actor}_mask", "Aperture sits cleanly behind Stage-4 typography.",
              ("Focus reveal", "Window opening"),
              "Zoom transition."),
    ]
}


def list_transitions(category: str | None = None) -> list[str]:
    """Return ordered list of the 36 spatial relay transition IDs."""
    items = TRANSITION_SPECS.values() if category is None else [s for s in TRANSITION_SPECS.values() if s.category == category]
    return [s.transition_id for s in sorted(items, key=lambda x: x.number)]


def get_transition_spec(transition_id: str) -> TransitionSpec:
    key = transition_id.strip().lower()
    if key not in TRANSITION_SPECS:
        raise InvalidParameterError(f"Unknown transition {transition_id!r}. Available: {len(TRANSITION_SPECS)} transitions.")
    return TRANSITION_SPECS[key]


def save_transitions_catalog_json(out_path: str | Path | None = None) -> Path:
    dest = Path(out_path) if out_path else (Path(__file__).resolve().parent.parent / "assets" / "presets" / "transitions_36.json")
    dest.parent.mkdir(parents=True, exist_ok=True)
    payload = {
        "version": "2.1.1",
        "count": len(TRANSITION_SPECS),
        "transitions": [s.to_dict() for s in sorted(TRANSITION_SPECS.values(), key=lambda x: x.number)],
    }
    dest.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
    return dest


def _ensure_demo_slice_images(cache_dir: Path, n_slices: int = 10) -> list[Path]:
    slice_dir = cache_dir / "accordion_slices"
    slice_dir.mkdir(parents=True, exist_ok=True)
    existing = [slice_dir / f"slice_{i}.png" for i in range(n_slices)]
    if all(p.is_file() for p in existing):
        return existing

    # Synthesize a crisp abstract studio gradient banner and slice it into N strips
    W, H = 1200, 600
    im = Image.new("RGB", (W, H), (14, 18, 28))
    d = ImageDraw.Draw(im)
    for x in range(W):
        r = int(18 + 38 * (x / W))
        g = int(42 + 115 * math.sin(math.pi * x / W))
        b = int(95 + 150 * (1.0 - 0.35 * x / W))
        d.line([(x, 0), (x, H)], fill=(r, g, b))
    d.ellipse([360, 110, 840, 490], outline=(245, 245, 247), width=6)
    sw = W // n_slices
    for i in range(n_slices):
        crop = im.crop((i * sw, 0, min(W, (i + 1) * sw + 2), H))
        crop.save(existing[i], "PNG")
    return existing


def _ensure_portal_png(cache_dir: Path) -> Path:
    p = cache_dir / "portal_cutout.png"
    if p.is_file():
        return p
    W, H = 1280, 720
    im = Image.new("RGBA", (W, H), (10, 12, 18, 255))
    d = ImageDraw.Draw(im)
    # Transparent circular aperture in center
    cx, cy, r = W // 2, H // 2, 150
    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=(0, 0, 0, 0), outline=(90, 200, 250, 235), width=6)
    im.save(p, "PNG")
    return p


class ChoreographyEngine:
    """Executes all 36 spatial relay transitions onto real DeckBuilder slides & ActorRegistry."""

    def __init__(self, deck) -> None:
        self.deck = deck

    def _rec(self, slide_idx: int, aid: str, x: float, y: float, w: float, h: float, *, role: str = "hero", trole: str = "persist", rot: float = 0.0, z: int = 0, parent: str | None = None, path: str = "ease_out_glide", group: str = "main") -> None:
        self.deck.actors.register_actor(
            ActorRecord(
                actor_id=aid,
                semantic_role=role,
                source_slide=slide_idx,
                position=(x, y),
                size=(w, h),
                rotation=rot,
                z_order=z,
                parent_actor=parent,
                motion_path=path,
                transition_role=trole,
                continuity_group=group,
            )
        )

    def _add_card(self, s, x: float, y: float, w: float, h: float, title: str, body: str = "", *, name: str, highlight: bool = False):
        existing = next((sp for sp in s.shapes if sp.name == name), None)
        if existing is not None:
            return existing, None, None
        t = self.deck.theme
        sh = self.deck.rect(
            s, x, y, w, h,
            fill=t.gradient("card_hi_grad" if highlight else "card_grad"),
            line=t.color("border_highlight" if highlight else "border"),
            radius=t.radius.card,
            name=name,
        )
        t_sh = self.deck.text(s, x + 0.22, y + 0.20, max(0.4, w - 0.44), min(0.45, h * 0.45), title, size=16, bold=True, color=t.color("fg"))
        b_sh = None
        if body and h >= 1.1:
            b_sh = self.deck.text(s, x + 0.22, y + 0.66, max(0.4, w - 0.44), max(0.35, h - 0.85), body, size=12.5, color=t.color("fg_secondary"))
        return sh, t_sh, b_sh

    def _rect_once(self, s, x: float, y: float, w: float, h: float, *, name: str, **kwargs):
        existing = next((sp for sp in s.shapes if sp.name == name), None)
        if existing is not None:
            return existing
        return self.deck.rect(s, x, y, w, h, name=name, **kwargs)

    def _apply_timeline(self, s, s_idx: int, shapes_for_build: list[Any], stagger_ms: int = 80, easing: EasingCurve = EasingCurve.DECELERATED_GLIDE) -> None:
        shapes_for_build = [sh for sh in shapes_for_build if sh is not None]
        if not shapes_for_build:
            return
        tl = MotionTimeline(slide_index=s_idx)
        for i, sh in enumerate(shapes_for_build):
            tl.add_action(
                TimelineAction(
                    shape_id=sh.shape_id,
                    stage=TimelineStage.CONTENT_ENTRANCE,
                    relation=TimingRelation.STAGGER if i > 0 else TimingRelation.AFTER_PREVIOUS,
                    duration=480,
                    delay=40 if i == 0 else 0,
                    stagger_interval=stagger_ms,
                    easing=easing,
                    direction="up",
                )
            )
        tl.apply_to_slide(s, reduced_motion=self.deck.reduced_motion)

    def apply(
        self,
        transition_id: str,
        *,
        source_slide=None,
        target_slide=None,
        actor: str = "actor",
        target_actors: list[str] | None = None,
        duration_ms: int | None = None,
        stagger_ms: int = 75,
        title_a: str | None = None,
        title_b: str | None = None,
        bridge_manager=None,
    ) -> tuple[Any, Any, list[Any]]:
        """Populate/choreograph Slide A -> (optional Bridge) -> Slide B for any of the 36 transitions."""
        spec = get_transition_spec(transition_id)
        dur = duration_ms if duration_ms is not None else spec.duration_ms
        tid = spec.transition_id
        t = self.deck.theme
        ag = t.gradient("accent_grad")
        fg = t.color("fg")
        fg_sec = t.color("fg_secondary")
        sw, sh_h = self.deck.sw, self.deck.sh
        clean_actor = actor.lstrip("!")

        from .continuity_engine import is_bridge_slide

        if target_slide is not None:
            order = list(self.deck.prs.slides)
            if source_slide is None:
                if order.index(target_slide) == 0:
                    raise InvalidParameterError("The first slide has no preceding source")
                source_slide = order[order.index(target_slide) - 1]
            if order.index(target_slide) != order.index(source_slide) + 1:
                raise InvalidParameterError("A Morph requires adjacent source and target slides")
        sa = source_slide if source_slide is not None else self.deck.new_slide()
        original = list(sa.shapes)
        old_ids = {sh.shape_id for sh in original}
        carriers = [sh for sh in original if sh.name.startswith("!!")
                    and not sh.name.startswith(("!!glow", "!!foot", "!!num", "!!title", "!!eyebrow", "!!bg_"))
                    and sh.left >= 0 and sh.top >= 0 and sh.left < Inches(sw) and sh.top < Inches(sh_h)]
        ia = self.deck._slide_num(sa)

        # Bridge-assisted wipe creates intermediate slide between sa and sb when permitted
        bridges: list[Any] = []
        if spec.requires_bridge and bridge_manager is not None and bridge_manager.can_insert():
            sb_bridge = bridge_manager.create_bridge_slide(
                self.deck, after_logical_slide=bridge_manager.page_map.physical_to_logical[ia],
                transition_id=tid, morph_dur_ms=320,
            )
            bridges.append(sb_bridge)

        sb = target_slide if target_slide is not None else self.deck.new_slide()
        if target_slide is None and self.deck._slide_num(sb) != ia + 1 + len(bridges):
            # Appending at the end would animate an unrelated next slide when
            # a caller extends a sequence in the middle of an existing deck.
            ids = self.deck.prs.slides._sldIdLst
            ids.insert(ia + len(bridges), ids[-1])
            self.deck.bridge_manager.rebuild(self.deck)
        ib = self.deck._slide_num(sb)

        source_bridge = is_bridge_slide(sa)
        dest_bridge = is_bridge_slide(sb)
        dest_ids = {sh.shape_id for sh in sb.shapes}
        if not source_bridge and not original and tid != "fullscreen_to_device":
            self.deck.eyebrow(sa, f"{spec.number:02d} · {spec.category.upper()}", y=0.62)
            self.deck.title(sa, title_a or f"{spec.display_name} — Setup", y=0.96, size=36, h=0.72)
        if not dest_bridge and not len(sb.shapes) and tid != "device_to_fullscreen":
            self.deck.eyebrow(sb, f"{spec.number:02d} · {spec.display_name.upper()}", y=0.62)
            self.deck.title(sb, title_b or f"{spec.display_name} — Active", y=0.96, size=36, h=0.72)

        build_targets_b: list[Any] = []
        a_id = f"!!{clean_actor}"

        # ---- Category A: Subject Handoff (01-06) ----
        if tid == "hero_to_feature":
            names = [f"!!{x.lstrip('!')}" for x in (target_actors or [f"{clean_actor}_f1", f"{clean_actor}_f2", f"{clean_actor}_f3"])][:3]
            for idx_n, fn in enumerate(names):
                self.deck.rect(sa, 5.2, 2.5 + idx_n * 0.25, 2.8, 1.1, fill=t.gradient("card_grad"), line=t.color("border"), name=fn)
                self._rec(ia, fn, 5.2, 2.5 + idx_n * 0.25, 2.8, 1.1, role="feature_card", trole="split_child", z=idx_n, parent=a_id)
            self._add_card(sa, 4.33, 2.1, 4.66, 3.8, "Hero Subject", "Centered focal product", name=a_id, highlight=True)
            self._rec(ia, a_id, 4.33, 2.1, 4.66, 3.8, role="hero", trole="handoff", z=10)

            self._add_card(sb, 0.90, 2.15, 4.80, 4.25, "Hero Subject", "Docked cleanly left", name=a_id, highlight=True)
            self._rec(ib, a_id, 0.90, 2.15, 4.80, 4.25, role="hero", trole="persist", z=10)
            for idx_n, fn in enumerate(names):
                _, t_sh, b_sh = self._add_card(sb, 6.20, 2.15 + idx_n * 1.48, 6.23, 1.28, f"Feature 0{idx_n + 1}", "Emerged from behind hero", name=fn)
                self._rec(ib, fn, 6.20, 2.15 + idx_n * 1.48, 6.23, 1.28, role="feature_card", trole="persist", z=idx_n, parent=a_id)
                build_targets_b.extend([t_sh, b_sh] if b_sh else [t_sh])

        elif tid == "feature_to_detail":
            f_id = f"{a_id}_focus"
            s1, s2 = f"{a_id}_sib1", f"{a_id}_sib2"
            self._add_card(sa, 0.90, 2.35, 3.65, 3.4, "Module A", "Primary focus", name=f_id, highlight=True)
            self._add_card(sa, 4.84, 2.35, 3.65, 3.4, "Module B", "Recedes right", name=s1)
            self._add_card(sa, 8.78, 2.35, 3.65, 3.4, "Module C", "Recedes right", name=s2)
            self._rec(ia, f_id, 0.90, 2.35, 3.65, 3.4, role="feature_card", trole="handoff")
            self._rec(ia, s1, 4.84, 2.35, 3.65, 3.4, role="feature_card", trole="exit")
            self._rec(ia, s2, 8.78, 2.35, 3.65, 3.4, role="feature_card", trole="exit")

            self._add_card(sb, 0.90, 2.05, 11.53, 4.55, "Module A — Deep Dive", "Expanded full detail specification", name=f_id, highlight=True)
            self.deck.rect(sb, 13.8, 2.35, 3.65, 3.4, fill=t.gradient("card_grad"), name=s1)
            self.deck.rect(sb, 14.3, 2.35, 3.65, 3.4, fill=t.gradient("card_grad"), name=s2)
            b1 = self.deck.text(sb, 1.35, 3.35, 10.6, 2.2, "• Detailed telemetry bandwidth\n• Thermal margin verification\n• Real-time closed-loop response", size=16, color=fg)
            build_targets_b.append(b1)
            self._rec(ib, f_id, 0.90, 2.05, 11.53, 4.55, role="hero", trole="persist")
            self._rec(ib, s1, 13.8, 2.35, 3.65, 3.4, role="feature_card", trole="exit")
            self._rec(ib, s2, 14.3, 2.35, 3.65, 3.4, role="feature_card", trole="exit")

        elif tid == "detail_to_overview":
            f_id = f"{a_id}_focus"
            self._add_card(sa, 0.90, 2.05, 11.53, 4.55, "Detail View", "Zoomed inspection", name=f_id, highlight=True)
            self.deck.rect(sa, 13.8, 2.35, 3.65, 3.4, fill=t.gradient("card_grad"), name=f"{a_id}_ov1")
            self.deck.rect(sa, 14.4, 2.35, 3.65, 3.4, fill=t.gradient("card_grad"), name=f"{a_id}_ov2")
            self._rec(ia, f_id, 0.90, 2.05, 11.53, 4.55, role="hero", trole="handoff")

            self._add_card(sb, 0.90, 2.35, 3.65, 3.4, "Detail View", "Returned to slot 1", name=f_id, highlight=True)
            _, t2, b2 = self._add_card(sb, 4.84, 2.35, 3.65, 3.4, "Subsystem 02", "System context", name=f"{a_id}_ov1")
            _, t3, b3 = self._add_card(sb, 8.78, 2.35, 3.65, 3.4, "Subsystem 03", "System context", name=f"{a_id}_ov2")
            build_targets_b.extend([x for x in (t2, b2, t3, b3) if x is not None])
            self._rec(ib, f_id, 0.90, 2.35, 3.65, 3.4, role="feature_card", trole="persist")
            self._rec(ib, f"{a_id}_ov1", 4.84, 2.35, 3.65, 3.4, role="feature_card", trole="enter")
            self._rec(ib, f"{a_id}_ov2", 8.78, 2.35, 3.65, 3.4, role="feature_card", trole="enter")

        elif tid == "object_to_object":
            m_id = f"{a_id}_carrier"
            sh_a = self.deck.rect(sa, 1.5, 2.4, 3.4, 3.4, fill=ag, radius=1.7, name=m_id)
            sh_b = self.deck.rect(sb, 7.6, 2.1, 4.8, 3.8, fill=t.gradient("card_hi_grad"), line=t.color("border_highlight"), radius=0.28, name=m_id)
            lbl = self.deck.text(sb, 7.9, 3.4, 4.2, 1.0, "Target Object Assumed Focus", size=18, bold=True, color=fg, align="c")
            build_targets_b.append(lbl)
            self._rec(ia, m_id, 1.5, 2.4, 3.4, 3.4, trole="handoff")
            self._rec(ib, m_id, 7.6, 2.1, 4.8, 3.8, trole="persist")
            _ = sh_a, sh_b

        elif tid == "object_to_typography":
            b_id = f"{a_id}_badge"
            self._add_card(sa, 4.4, 2.1, 4.5, 3.8, "Core Module", "Focal hardware", name=b_id, highlight=True)
            self._rec(ia, b_id, 4.4, 2.1, 4.5, 3.8, role="hero", trole="handoff")

            self.deck.rect(sb, 0.90, 2.15, 1.65, 0.46, fill=ag, radius=0.22, name=b_id)
            self._rec(ib, b_id, 0.90, 2.15, 1.65, 0.46, role="backdrop", trole="subject_to_bg")
            big = self.deck.text(sb, 0.90, 2.85, 11.5, 2.2, "Quiet power,\nby design.", size=64, bold=True, grad=ag)
            build_targets_b.append(big)

        elif tid == "typography_to_object":
            anc = f"{a_id}_anchor"
            sub = f"{a_id}_subject"
            self.deck.rect(sa, 3.4, 3.2, 6.5, 1.8, fill=t.gradient("card_grad"), line=t.color("border_highlight"), radius=0.32, name=sub)
            self.deck.rect(sa, 2.2, 2.5, 8.9, 2.9, fill=t.gradient("card_hi_grad"), line=t.color("border"), radius=0.24, name=anc)
            self.deck.text(sa, 2.5, 3.1, 8.3, 1.6, "INTELLIGENT FLOW", size=48, bold=True, grad=ag, align="c")
            self._rec(ia, anc, 2.2, 2.5, 8.9, 2.9, role="hero", trole="handoff", z=5)
            self._rec(ia, sub, 3.4, 3.2, 6.5, 1.8, role="hero", trole="emerge_behind", z=1)

            self.deck.rect(sb, 0.90, 2.0, 2.8, 0.45, fill=t.gradient("card_grad"), line=t.color("border_highlight"), radius=0.22, name=anc)
            _, ts, bs = self._add_card(sb, 3.9, 2.3, 6.2, 4.1, "Hero Product Emerged", "Focused hardware presentation", name=sub, highlight=True)
            build_targets_b.extend([x for x in (ts, bs) if x is not None])
            self._rec(ib, anc, 0.90, 2.0, 2.8, 0.45, role="backdrop", trole="persist", z=1)
            self._rec(ib, sub, 3.9, 2.3, 6.2, 4.1, role="hero", trole="persist", z=5)

        # ---- Category B: Assembly & Disassembly (07-12) ----
        elif tid == "radial_explode":
            core = f"{a_id}_core"
            parts = [f"!!{x.lstrip('!')}" for x in (target_actors or [f"{clean_actor}_p1", f"{clean_actor}_p2", f"{clean_actor}_p3", f"{clean_actor}_p4"])][:4]
            seeds = [(5.62, 3.45), (5.62, 4.05), (6.30, 3.45), (6.30, 4.05)]
            for idx_p, (pid, (sx, sy)) in enumerate(zip(parts, seeds)):
                self.deck.rect(sa, sx, sy, 1.4, 0.55, fill=t.gradient("card_grad"), line=t.color("border"), name=pid)
                self._rec(ia, pid, sx, sy, 1.4, 0.55, role="chip", trole="split_child", z=idx_p, parent=core)
            self._add_card(sa, 4.96, 2.95, 3.4, 2.1, "Unified Core", "Modules occluded beneath", name=core, highlight=True)
            self._rec(ia, core, 4.96, 2.95, 3.4, 2.1, role="hero", trole="occluder", z=10)

            dests = [(0.90, 2.15), (0.90, 4.45), (9.03, 2.15), (9.03, 4.45)]
            self._add_card(sb, 4.96, 3.15, 3.4, 2.1, "Unified Core", "Central hub", name=core, highlight=True)
            self._rec(ib, core, 4.96, 3.15, 3.4, 2.1, role="hero", trole="persist", z=10)
            for idx_p, (pid, (dx, dy)) in enumerate(zip(parts, dests)):
                _, tp, bp = self._add_card(sb, dx, dy, 3.4, 1.65, f"Module 0{idx_p + 1}", "Exploded subsystem", name=pid)
                self._rec(ib, pid, dx, dy, 3.4, 1.65, role="chip", trole="persist", z=idx_p, parent=core)
                build_targets_b.extend([x for x in (tp, bp) if x is not None])

        elif tid == "architecture_to_product":
            from .assembly import add_assembly
            labels = ["Input", "Control", "Motor", "Thermal"]
            names = target_actors or [f"{clean_actor}_mod_{i}" for i in range(1, 5)]
            for idx, (label, part) in enumerate(zip(labels, names)):
                name = f"!!{part.lstrip('!')}"
                start = (1.02, 1.97 + idx * 1.13, 4.75, .92)
                end = (6.08, 3.68 + idx * .26, 1.15, .23)
                self._add_card(sa, *start, label, name=name, highlight=(idx == 1))
                self.deck.rect(sb, *end, fill=t.gradient("card_grad"), name=name)
                self._rec(ia, name, *start, role="chip", trole="merge_source")
                self._rec(ib, name, *end, role="chip", trole="recede_behind")
            for page, number, cx, w in [(sa, ia, 9.22, 4.3), (sb, ib, 6.66, 6.68)]:
                boxes = add_assembly(page, clean_actor, center=(cx, 4.2), width=w)
                for z, (name, box) in enumerate(boxes.items()):
                    self._rec(number, name, *box, role="hero", z=10+z)

        elif tid == "magnetic_assembly":
            core = f"{a_id}_core"
            existing_parts = [
                sp.name for sp in sa.shapes
                if (sp.name or "").startswith("!!")
                and sp.name != core
                and not sp.name.startswith(("!!glow", "!!foot", "!!num", "!!eyebrow", "!!title"))
            ]
            if target_actors:
                parts = [f"!!{x.lstrip('!')}" for x in target_actors][:4]
            elif len(existing_parts) >= 2:
                parts = existing_parts[:4]
            else:
                parts = [f"{a_id}_m1", f"{a_id}_m2", f"{a_id}_m3", f"{a_id}_m4"]
            starts = [(0.90, 2.15), (0.90, 4.45), (9.03, 2.15), (9.03, 4.45)]
            for idx_p, (pid, (sx, sy)) in enumerate(zip(parts, starts)):
                self._add_card(sa, sx, sy, 3.4, 1.65, f"Subsystem 0{idx_p + 1}", "Converges inward", name=pid)
                self._rec(ia, pid, sx, sy, 3.4, 1.65, role="chip", trole="merge_source", z=idx_p)
            self._rect_once(sa, 5.9, 3.6, 1.5, 1.0, fill=t.gradient("card_hi_grad"), line=t.color("border_highlight"), name=core)
            self._rec(ia, core, 5.9, 3.6, 1.5, 1.0, role="hero", trole="emerge_behind", z=10)

            seeds = [(5.62, 3.45), (5.62, 4.05), (6.30, 3.45), (6.30, 4.05)]
            for idx_p, (pid, (dx, dy)) in enumerate(zip(parts, seeds)):
                self.deck.rect(sb, dx, dy, 1.4, 0.55, fill=t.gradient("card_grad"), name=pid)
                self._rec(ib, pid, dx, dy, 1.4, 0.55, role="chip", trole="recede_behind", z=idx_p, parent=core)
            _, tc, bc = self._add_card(sb, 4.16, 2.25, 5.0, 3.7, "Assembled Product", "Unified physical system", name=core, highlight=True)
            self._rec(ib, core, 4.16, 2.25, 5.0, 3.7, role="hero", trole="persist", z=10)
            build_targets_b.extend([x for x in (tc, bc) if x is not None])

        elif tid == "layer_separation":
            from .assembly import add_assembly
            for page, number, pose in [(sa, ia, "closed"), (sb, ib, "exploded")]:
                boxes = add_assembly(page, clean_actor, pose, center=(6.67, 4.36), width=6.35)
                for z, (name, box) in enumerate(boxes.items()):
                    self._rec(number, name, *box, role="chip", trole="persist", z=z)

        elif tid == "stack_peel":
            for i in range(4):
                cid = f"{a_id}_card_{i + 1}"
                self.deck.rect(sa, 4.3 + i * 0.16, 2.3 + i * 0.14, 4.2, 3.6, fill=t.gradient("card_hi_grad" if i == 3 else "card_grad"), line=t.color("border_highlight"), name=cid)
                self._rec(ia, cid, 4.3 + i * 0.16, 2.3 + i * 0.14, 4.2, 3.6, trole="persist", z=i)
                _, tc, bc = self._add_card(sb, 0.90 + i * 2.95, 2.25, 2.70, 3.8, f"Card 0{i + 1}", "Dealt sequentially", name=cid)
                self._rec(ib, cid, 0.90 + i * 2.95, 2.25, 2.70, 3.8, trole="persist", z=i)
                build_targets_b.extend([x for x in (tc, bc) if x is not None])

        elif tid == "stack_collapse":
            for i in range(4):
                cid = f"{a_id}_card_{i + 1}"
                self._add_card(sa, 0.90 + i * 2.95, 2.25, 2.70, 3.8, f"Card 0{i + 1}", "Collapsing", name=cid)
                self._rec(ia, cid, 0.90 + i * 2.95, 2.25, 2.70, 3.8, trole="merge_source", z=i)
                self.deck.rect(sb, 4.3 + i * 0.14, 2.3 + i * 0.12, 4.4, 3.6, fill=t.gradient("card_hi_grad" if i == 3 else "card_grad"), line=t.color("border_highlight"), name=cid)
                self._rec(ib, cid, 4.3 + i * 0.14, 2.3 + i * 0.12, 4.4, 3.6, trole="persist", z=i)
            lbl = self.deck.text(sb, 4.6, 3.6, 3.8, 1.0, "Collapsed Stack Ready", size=20, bold=True, color=fg, align="c")
            build_targets_b.append(lbl)

        elif tid == "bento_magnetic_merge":
            a_boxes = [
                ("!!bento_a", 0.90, 2.05, 5.65, 1.95),
                ("!!bento_b", 6.78, 2.05, 5.65, 1.95),
                ("!!bento_d", 0.90, 4.25, 5.65, 1.95),
                ("!!bento_e", 6.78, 4.25, 5.65, 1.95),
                ("!!bento_c", 13.85, 1.75, 2.90, 4.53),
                ("!!bento_strip", 0.90, 8.05, 11.53, 0.44),
            ]
            b_boxes = [
                ("!!bento_a", 0.90, 1.75, 4.85, 2.185, "Architecture"),
                ("!!bento_b", 5.91, 1.75, 3.46, 2.185, "Key Metric"),
                ("!!bento_d", 0.90, 4.095, 3.15, 2.185, "Acoustic"),
                ("!!bento_e", 4.21, 4.095, 5.16, 2.185, "Thermal"),
                ("!!bento_c", 9.53, 1.75, 2.90, 4.53, "Mobile UI"),
                ("!!bento_strip", 0.90, 6.42, 11.53, 0.44, "Verified Bento Summary"),
            ]
            for nm, x, y, w, h in a_boxes:
                self.deck.rect(sa, x, y, w, h, fill=t.gradient("card_grad"), line=t.color("border"), name=nm)
                self._rec(ia, nm, x, y, w, h, role="feature_card", trole="persist")
            for idx_b, (nm, x, y, w, h, label) in enumerate(b_boxes):
                _, tb, bb = self._add_card(sb, x, y, w, h, label, "Snapped into Bento" if h > 1.0 else "", name=nm, highlight=(idx_b == 0))
                self._rec(ib, nm, x, y, w, h, role="feature_card", trole="persist")
                build_targets_b.extend([x for x in (tb, bb) if x is not None])

        # ---- Category C: Camera Continuity (13-20) ----
        elif tid == "infinite_push_in":
            self._add_card(sa, 0.90, 2.3, 2.8, 3.4, "Context L", "", name=f"{a_id}_cl")
            self._add_card(sa, 4.4, 2.1, 4.5, 3.8, "Product Core", "Camera pushes inward", name=a_id, highlight=True)
            self._add_card(sa, 9.6, 2.3, 2.8, 3.4, "Context R", "", name=f"{a_id}_cr")
            self._rec(ia, a_id, 4.4, 2.1, 4.5, 3.8, trole="persist")

            self.deck.rect(sb, -3.4, 2.3, 2.8, 3.4, fill=t.gradient("card_grad"), name=f"{a_id}_cl")
            _, tb, bb = self._add_card(sb, 1.9, 1.85, 9.5, 4.9, "Internal Core Revealed", "Full-scale internal chip & telemetry view", name=a_id, highlight=True)
            self.deck.rect(sb, 13.9, 2.3, 2.8, 3.4, fill=t.gradient("card_grad"), name=f"{a_id}_cr")
            build_targets_b.extend([x for x in (tb, bb) if x is not None])
            self._rec(ib, a_id, 1.9, 1.85, 9.5, 4.9, trole="persist")

        elif tid == "infinite_pull_out":
            self._add_card(sa, 1.9, 1.85, 9.5, 4.9, "Macro Core", "Zoomed detail", name=a_id, highlight=True)
            self.deck.rect(sa, -3.4, 2.3, 2.8, 3.4, fill=t.gradient("card_grad"), name=f"{a_id}_cl")
            self.deck.rect(sa, 13.9, 2.3, 2.8, 3.4, fill=t.gradient("card_grad"), name=f"{a_id}_cr")
            self._rec(ia, a_id, 1.9, 1.85, 9.5, 4.9, trole="persist")

            _, t1, _ = self._add_card(sb, 0.90, 2.3, 3.1, 3.5, "Input Stage", "Revealed by pullback", name=f"{a_id}_cl")
            _, tc, _ = self._add_card(sb, 4.4, 2.1, 4.5, 3.8, "System Hub", "Macro pulled back", name=a_id, highlight=True)
            _, t2, _ = self._add_card(sb, 9.3, 2.3, 3.1, 3.5, "Output Stage", "Revealed by pullback", name=f"{a_id}_cr")
            build_targets_b.extend([t1, tc, t2])
            self._rec(ib, a_id, 4.4, 2.1, 4.5, 3.8, trole="persist")

        elif tid == "continuous_horizontal_pan":
            for i, (ax, bx) in enumerate([(0.90, -5.2), (6.8, 0.90), (13.9, 6.8)]):
                nm = f"{a_id}_pan_{i + 1}"
                self._add_card(sa, ax, 2.2, 5.6, 3.9, f"Canvas Panel 0{i + 1}", "Shared ultra-wide track", name=nm, highlight=(i == 1))
                self._rec(ia, nm, ax, 2.2, 5.6, 3.9, trole="persist")
                _, tp, bp = self._add_card(sb, bx, 2.2, 5.6, 3.9, f"Canvas Panel 0{i + 1}", "Camera panned right", name=nm, highlight=(i == 1))
                self._rec(ib, nm, bx, 2.2, 5.6, 3.9, trole="persist")
                build_targets_b.extend([x for x in (tp, bp) if x is not None])

        elif tid == "continuous_vertical_scroll":
            for i, (ay, by) in enumerate([(2.1, -5.2), (8.0, 2.1)]):
                nm = f"{a_id}_sec_{i + 1}"
                self._add_card(sa, 1.5, ay, 10.3, 4.2, f"Scroll Section 0{i + 1}", "Vertical Apple web-style flow", name=nm, highlight=(i == 1))
                self._rec(ia, nm, 1.5, ay, 10.3, 4.2, trole="persist")
                _, ts, bs = self._add_card(sb, 1.5, by, 10.3, 4.2, f"Scroll Section 0{i + 1}", "Scrolled smoothly up", name=nm, highlight=(i == 1))
                self._rec(ib, nm, 1.5, by, 10.3, 4.2, trole="persist")
                build_targets_b.extend([x for x in (ts, bs) if x is not None])

        elif tid == "diagonal_camera_travel":
            for i, ((ax, ay), (bx, by)) in enumerate([((4.5, 2.5), (1.1, 1.9)), ((9.8, 4.6), (6.4, 4.0))]):
                nm = f"{a_id}_diag_{i + 1}"
                self._add_card(sa, ax, ay, 4.6, 2.4, f"Node 0{i + 1}", "Diagonal vector (-3.4, -0.6)", name=nm)
                self._rec(ia, nm, ax, ay, 4.6, 2.4, trole="persist")
                _, td, bd = self._add_card(sb, bx, by, 4.6, 2.4, f"Node 0{i + 1}", "Spatial relation preserved", name=nm, highlight=(i == 1))
                self._rec(ib, nm, bx, by, 4.6, 2.4, trole="persist")
                build_targets_b.extend([x for x in (td, bd) if x is not None])

        elif tid == "multi_layer_parallax":
            self.deck.glow(sa, 3.0, 3.8, 3.2, t.glow.primary_color, alpha=26, slot=1)
            self._add_card(sa, 1.2, 2.3, 4.6, 3.4, "Midground Subject", "1.0x speed", name=f"{a_id}_mid")
            self._add_card(sa, 2.2, 4.6, 3.6, 1.5, "Foreground HUD", "1.55x speed", name=f"{a_id}_fg", highlight=True)
            self._rec(ia, f"{a_id}_mid", 1.2, 2.3, 4.6, 3.4, role="hero", trole="persist", z=2)
            self._rec(ia, f"{a_id}_fg", 2.2, 4.6, 3.6, 1.5, role="ui_widget", trole="persist", z=5)

            self.deck.glow(sb, 4.2, 3.8, 3.2, t.glow.primary_color, alpha=26, slot=1)  # +1.2" (0.35x)
            _, tm, _ = self._add_card(sb, 4.6, 2.3, 4.6, 3.4, "Midground Subject", "1.0x (+3.4\")", name=f"{a_id}_mid")
            _, tf, _ = self._add_card(sb, 7.5, 4.6, 3.6, 1.5, "Foreground HUD", "1.55x (+5.3\")", name=f"{a_id}_fg", highlight=True)
            self._rec(ib, f"{a_id}_mid", 4.6, 2.3, 4.6, 3.4, role="hero", trole="persist", z=2)
            self._rec(ib, f"{a_id}_fg", 7.5, 4.6, 3.6, 1.5, role="ui_widget", trole="persist", z=5)
            build_targets_b.extend([tm, tf])

        elif tid == "orbit_camera":
            nm = f"{a_id}_orbit"
            from .native_orbit import add_orbit_pose
            for page, number, pose, cx in [(sa, ia, 1, 9.55), (sb, ib, 2, 3.7)]:
                box = add_orbit_pose(page, nm, pose, center=(cx, 4.15), scale=1.12)
                self._rec(number, nm, *box, path="orbit_3d")
                self.deck.text(page, 1.1 if pose == 1 else 7.45, 3.4, 4.65, 0.8,
                               "AeroCore S1", size=35, bold=True, color=fg)
                self.deck.text(page, 1.12 if pose == 1 else 7.47, 4.32, 4.6, .45,
                               "Intake grille" if pose == 1 else "Machined base",
                               size=18, color=fg_sec)

        elif tid == "portal_zoom":
            portal_png = _ensure_portal_png(self.deck.materials.cache_dir)
            self._add_card(sa, 3.8, 2.2, 5.7, 3.2, "Interior Scene", "Seen through portal aperture", name=f"{a_id}_inner", highlight=True)
            p1 = sa.shapes.add_picture(str(portal_png), Inches(0.0), Inches(0.0), Inches(sw), Inches(sh_h))
            p1.name = f"{a_id}_portal"
            self._rec(ia, f"{a_id}_portal", 0.0, 0.0, sw, sh_h, role="mask", trole="occluder", z=10)
            self._rec(ia, f"{a_id}_inner", 3.8, 2.2, 5.7, 3.2, role="hero", trole="emerge_behind", z=1)

            _, ti, bi = self._add_card(sb, 0.90, 1.95, 11.53, 4.65, "Full Interior Scene", "Camera passed cleanly through portal", name=f"{a_id}_inner", highlight=True)
            p2 = sb.shapes.add_picture(str(portal_png), Inches(-5.5 * sw), Inches(-5.5 * sh_h), Inches(12.0 * sw), Inches(12.0 * sh_h))
            p2.name = f"{a_id}_portal"
            self._rec(ib, f"{a_id}_portal", -5.5 * sw, -5.5 * sh_h, 12.0 * sw, 12.0 * sh_h, role="mask", trole="exit", z=10)
            self._rec(ib, f"{a_id}_inner", 0.90, 1.95, 11.53, 4.65, role="hero", trole="persist", z=1)
            build_targets_b.extend([x for x in (ti, bi) if x is not None])

        # ---- Category D: UI & Device Handoff (21-26) ----
        elif tid in ("device_to_fullscreen", "fullscreen_to_device"):
            # Preserve the 16:9 gate. Each UI component remains an editable
            # shape with its own persistent name, even on the return trip.
            for page, number, full in [(sa, ia, tid == "fullscreen_to_device"),
                                       (sb, ib, tid == "device_to_fullscreen")]:
                w = sw if full else 8.3
                h = w * 9 / 16
                x, y = (sw - w) / 2, (0 if full else 1.88)

                def panel(key, box, fill, border=None, radius=.0):
                    name = f"{a_id}::{key}"
                    self.deck.rect(page, *box, fill=fill, line=border, radius=radius, name=name)
                    self._rec(number, name, *box, role="device" if key == "frame" else "ui_widget", group=a_id)

                pad = w * .017
                panel("frame", (x-pad, y-pad, w+2*pad, h+2*pad), "262D38", "8092AA", .14)
                panel("screen", (x, y, w, h), ("132238", "070D17"))
                for key, label, dy, size, color in [
                    ("label", "A E R O C O R E     /     L I V E", .105, 1.05, "80DAFF"),
                    ("level", "21.4 dBA", .204, 4.65, "F8FBFF"),
                    ("desc", "Ambient sound     /     Last 30 seconds", .459, 1.32, "B7CCE2"),
                ]:
                    name = f"{a_id}::{key}"
                    box = (x+w*.075, y+h*dy, .86*w, h*(.23 if key == "level" else .1))
                    self.deck.text(page, *box, label, size=size*w, bold=True, color=color, name=name)
                    self._rec(number, name, *box, role="ui_widget", group=a_id)
                for k in range(30):
                    height = h*(.07 + .18*(.5+.5*math.sin(k*.36))*(.72+.28*math.sin(k*2.2)))
                    panel(f"sample_{k}", (x + w*(.078 + k*.0286), y+.88*h-height, .017*w, height),
                          "68D7FF" if k >= 20 else "4677A6", radius=.012)

        elif tid == "cross_device_handoff":
            ui = f"{a_id}_ui"
            d_fr, p_fr = f"{a_id}_desk::frame", f"{a_id}_phone::frame"
            self.deck.rect(sa, 0.90, 1.95, 7.2, 4.6, fill=("20222A", "101115"), line="63636A", radius=0.22, name=d_fr)
            self._add_card(sa, 1.3, 2.35, 6.4, 3.8, "Live Session Card", "Active on Desktop", name=ui, highlight=True)
            self.deck.rect(sa, 13.9, 1.85, 3.1, 4.9, fill=("20222A", "101115"), line="63636A", radius=0.36, name=p_fr)
            self._rec(ia, ui, 1.3, 2.35, 6.4, 3.8, role="ui_widget", trole="handoff")

            self.deck.rect(sb, -5.2, 2.35, 5.0, 3.6, fill=("20222A", "101115"), line="63636A", radius=0.22, name=d_fr)
            self.deck.rect(sb, 8.6, 1.65, 3.2, 5.1, fill=("20222A", "101115"), line="63636A", radius=0.38, name=p_fr)
            _, tu, bu = self._add_card(sb, 8.78, 1.85, 2.84, 4.7, "Live Session Card", "Handed off to Mobile", name=ui, highlight=True)
            ctx = self.deck.text(sb, 0.90, 2.5, 6.6, 2.0, "Continuous state transferred seamlessly across screen form factors.", size=18, color=fg_sec)
            self._rec(ib, ui, 8.78, 1.85, 2.84, 4.7, role="ui_widget", trole="persist")
            build_targets_b.extend([x for x in (tu, bu, ctx) if x is not None])

        elif tid == "ui_element_extraction":
            host, wid = f"{a_id}_host", f"{a_id}_widget"
            self._add_card(sa, 1.6, 1.9, 10.1, 4.8, "Full Software Interface", "Host workspace", name=host)
            self._add_card(sa, 2.2, 3.0, 3.6, 2.4, "Control Widget", "Click to inspect", name=wid, highlight=True)
            self._rec(ia, host, 1.6, 1.9, 10.1, 4.8, trole="subject_to_bg", z=1)
            self._rec(ia, wid, 2.2, 3.0, 3.6, 2.4, role="ui_widget", trole="handoff", z=5)

            self._add_card(sb, 0.90, 2.25, 5.4, 4.1, "Host Workspace", "Background context", name=host)
            _, tw, bw = self._add_card(sb, 6.8, 1.95, 5.63, 4.55, "Control Widget", "Extracted & enlarged for focused walkthrough", name=wid, highlight=True)
            self._rec(ib, host, 0.90, 2.25, 5.4, 4.1, trole="persist", z=1)
            self._rec(ib, wid, 6.8, 1.95, 5.63, 4.55, role="ui_widget", trole="persist", z=5)
            build_targets_b.extend([x for x in (tw, bw) if x is not None])

        elif tid == "ui_element_reintegration":
            host, wid = f"{a_id}_host", f"{a_id}_widget"
            self._add_card(sa, 0.90, 2.25, 5.4, 4.1, "Host Workspace", "Receded context", name=host)
            self._add_card(sa, 6.8, 1.95, 5.63, 4.55, "Control Widget", "Returning to dashboard slot", name=wid, highlight=True)
            self._rec(ia, host, 0.90, 2.25, 5.4, 4.1, trole="bg_to_subject", z=1)
            self._rec(ia, wid, 6.8, 1.95, 5.63, 4.55, role="ui_widget", trole="handoff", z=5)

            _, th, _ = self._add_card(sb, 1.6, 1.9, 10.1, 4.8, "Full Software Interface", "Complete workspace restored", name=host)
            _, tw, bw = self._add_card(sb, 2.2, 3.0, 3.6, 2.4, "Control Widget", "Reintegrated in slot", name=wid, highlight=True)
            self._rec(ib, host, 1.6, 1.9, 10.1, 4.8, trole="persist", z=1)
            self._rec(ib, wid, 2.2, 3.0, 3.6, 2.4, role="ui_widget", trole="persist", z=5)
            build_targets_b.extend([x for x in (th, tw, bw) if x is not None])

        elif tid == "wake_ripple":
            ring = "!!wake_ring"
            r_a = sa.shapes.add_shape(MSO_SHAPE.OVAL, Inches(6.1), Inches(3.8), Inches(1.1), Inches(1.1))
            r_a.fill.background(); r_a.line.color.rgb = self.deck.rgb(t.color("accent")); r_a.name = ring
            self._add_card(sa, 5.1, 2.2, 3.1, 4.5, "Tap To Wake", "Triggers ripple", name=a_id, highlight=True)
            self._rec(ia, ring, 6.1, 3.8, 1.1, 1.1, role="hero", trole="handoff", z=8)
            self._rec(ia, a_id, 5.1, 2.2, 3.1, 4.5, role="device", trole="persist", z=2)

            r_b = sb.shapes.add_shape(MSO_SHAPE.OVAL, Inches(2.9), Inches(0.25), Inches(7.5), Inches(7.5))
            r_b.fill.background(); r_b.line.color.rgb = self.deck.rgb(t.color("border_highlight")); r_b.name = ring
            _, ta, ba = self._add_card(sb, 8.6, 1.95, 3.6, 4.7, "Active Console", "Ambient ripple framing", name=a_id, highlight=True)
            self._rec(ib, ring, 2.9, 0.25, 7.5, 7.5, role="hero", trole="subject_to_bg", z=1)
            self._rec(ib, a_id, 8.6, 1.95, 3.6, 4.7, role="device", trole="persist", z=5)
            build_targets_b.extend([x for x in (ta, ba) if x is not None])

        # ---- Category E: Data & Structure Handoff (27-32) ----
        elif tid == "number_to_chart":
            m_id = f"{a_id}_metric"
            self.deck.rect(sa, 3.4, 2.2, 6.5, 2.9, fill=t.gradient("card_hi_grad"), line=t.color("border_highlight"), radius=0.22, name=m_id)
            self.deck.text(sa, 3.6, 2.5, 6.1, 2.1, "21.4 dBA", size=72, bold=True, grad=ag, align="c", anchor="m")
            self._rec(ia, m_id, 3.4, 2.2, 6.5, 2.9, role="metric", trole="handoff")

            b1 = self.deck.rect(sb, 3.0, 2.4, 6.8, 0.65, fill=t.gradient("card_grad"), line=t.color("border"), name=f"{a_id}_b1")
            b2 = self.deck.rect(sb, 3.0, 3.35, 5.2, 0.65, fill=t.gradient("card_grad"), line=t.color("border"), name=f"{a_id}_b2")
            self.deck.rect(sb, 3.0, 4.30, 3.2, 0.72, fill=ag, radius=0.14, name=m_id)
            lbl = self.deck.text(sb, 6.4, 4.32, 2.6, 0.68, "21.4 dBA (Demo)", size=18, bold=True, color=fg, anchor="m")
            self._rec(ib, m_id, 3.0, 4.30, 3.2, 0.72, role="metric", trole="persist")
            build_targets_b.extend([b1, b2, lbl])

        elif tid == "chart_to_metric":
            m_id = f"{a_id}_metric"
            self.deck.rect(sa, 3.0, 2.4, 6.8, 0.65, fill=t.gradient("card_grad"), line=t.color("border"), name=f"{a_id}_b1")
            self.deck.rect(sa, 3.0, 4.30, 3.2, 0.72, fill=ag, radius=0.14, name=m_id)
            self._rec(ia, m_id, 3.0, 4.30, 3.2, 0.72, role="metric", trole="handoff")

            self.deck.rect(sb, 2.8, 2.15, 7.7, 3.4, fill=t.gradient("card_hi_grad"), line=t.color("border_highlight"), radius=0.26, name=m_id)
            big = self.deck.text(sb, 3.0, 2.45, 7.3, 2.6, "-16.8 dBA", size=88, bold=True, grad=ag, align="c", anchor="m")
            self._rec(ib, m_id, 2.8, 2.15, 7.7, 3.4, role="metric", trole="persist")
            build_targets_b.append(big)

        elif tid == "list_to_orbit":
            core = "!!loop_core"
            self.deck.rect(sa, 6.41, 3.25, 0.5, 0.5, fill=ag, radius=0.25, name=core)
            for i in range(5):
                pid = f"!!pill{i + 1}"
                self._add_card(sa, 0.90 + i * 2.34, 3.0, 2.15, 1.0, f"Stage 0{i + 1}", "", name=pid)
                self._rec(ia, pid, 0.90 + i * 2.34, 3.0, 2.15, 1.0, role="chip", trole="persist", z=5)
            self._rec(ia, core, 6.41, 3.25, 0.5, 0.5, role="hero", trole="emerge_behind", z=1)

            ring_pos = [(1.9, 2.4), (1.9, 4.9), (5.36, 5.75), (8.83, 4.9), (8.83, 2.4)]
            c_sh = self.deck.rect(sb, 5.51, 3.15, 2.30, 2.30, fill=ag, radius=1.15, name=core)
            self._rec(ib, core, 5.51, 3.15, 2.30, 2.30, role="hero", trole="persist", z=2)
            build_targets_b.append(c_sh)
            for i, (rx, ry) in enumerate(ring_pos):
                pid = f"!!pill{i + 1}"
                _, tp, _ = self._add_card(sb, rx, ry, 2.60, 0.96, f"Stage 0{i + 1}", "", name=pid)
                self._rec(ib, pid, rx, ry, 2.60, 0.96, role="chip", trole="persist", z=5)
                build_targets_b.append(tp)

        elif tid == "grid_to_architecture":
            grid_a = [(0.90, 2.15), (6.80, 2.15), (0.90, 4.40), (6.80, 4.40)]
            arch_b = [(0.90, 2.15), (4.96, 2.15), (9.03, 2.15), (4.96, 4.65)]
            for i, ((ax, ay), (bx, by)) in enumerate(zip(grid_a, arch_b)):
                mid = f"{a_id}_mod_{i + 1}"
                self._add_card(sa, ax, ay, 5.6, 1.95, f"Block 0{i + 1}", "Uniform grid", name=mid)
                self._rec(ia, mid, ax, ay, 5.6, 1.95, role="feature_card", trole="persist")
                _, tb, bb = self._add_card(sb, bx, by, 3.4, 1.75, f"Block 0{i + 1}", "Connected architecture", name=mid, highlight=(i == 1))
                self._rec(ib, mid, bx, by, 3.4, 1.75, role="feature_card", trole="persist")
                build_targets_b.extend([x for x in (tb, bb) if x is not None])
            l1 = self.deck.line(sb, 4.3, 3.0, 4.96, 3.0, color=t.color("accent"), w=2.0, arrow=True)
            l2 = self.deck.line(sb, 8.36, 3.0, 9.03, 3.0, color=t.color("accent"), w=2.0, arrow=True)
            l3 = self.deck.line(sb, 6.66, 3.9, 6.66, 4.65, color=t.color("accent"), w=2.0, arrow=True)
            build_targets_b.extend([l1, l2, l3])

        elif tid == "timeline_to_feature":
            nid = f"{a_id}_node"
            self.deck.line(sa, 1.2, 4.1, 12.1, 4.1, color=t.color("border_highlight"), w=2.0)
            self._add_card(sa, 1.2, 2.4, 3.2, 1.4, "Phase 01", "Discovery", name=f"{a_id}_n1")
            self._add_card(sa, 5.0, 2.4, 3.4, 1.4, "Phase 02", "Selected focus", name=nid, highlight=True)
            self._add_card(sa, 9.0, 2.4, 3.2, 1.4, "Phase 03", "Release", name=f"{a_id}_n3")
            self._rec(ia, nid, 5.0, 2.4, 3.4, 1.4, role="feature_card", trole="handoff")

            _, tn, bn = self._add_card(sb, 0.90, 2.05, 11.53, 4.45, "Phase 02 — Core Breakthrough", "Milestone expanded into spotlight", name=nid, highlight=True)
            self._rec(ib, nid, 0.90, 2.05, 11.53, 4.45, role="hero", trole="persist")
            build_targets_b.extend([x for x in (tn, bn) if x is not None])

        # ---- Category F: Advanced Reveals (33-36) ----
        elif tid == "foreground_wipe":
            wid = f"{a_id}_wiper"
            if not original:
                self._add_card(sa, 1.2, 2.2, 10.9, 4.2, "Scene A", "Before foreground wipe", name=f"{a_id}_scene_a")
            self.deck.rect(sa, -sw - 0.5, 0.0, sw + 0.4, sh_h, fill=ag, radius=0.0, shape=MSO_SHAPE.RECTANGLE, name=wid)
            self._rec(ia, wid, -sw - 0.5, 0.0, sw + 0.4, sh_h, role="mask", trole="handoff", z=20)

            if bridges:
                br = bridges[0]
                self.deck.rect(br, 0.0, 0.0, sw, sh_h, fill=ag, radius=0.0, shape=MSO_SHAPE.RECTANGLE, name=wid)
                set_morph(br, dur=320, adv_click=False, adv_tm_ms=50)
                self._rec(self.deck._slide_num(br), wid, 0.0, 0.0, sw, sh_h, role="mask", trole="bridge", z=20)

            ts = bs = None
            if not dest_ids:
                _, ts, bs = self._add_card(sb, 1.2, 2.2, 10.9, 4.2, "Scene B Revealed", "Revealed cleanly behind wipe", name=f"{a_id}_scene_b", highlight=True)
            self.deck.rect(sb, sw + 0.5, 0.0, sw + 0.4, sh_h, fill=ag, radius=0.0, shape=MSO_SHAPE.RECTANGLE, name=wid)
            self._rec(ib, wid, sw + 0.5, 0.0, sw + 0.4, sh_h, role="mask", trole="exit", z=20)
            build_targets_b.extend([x for x in (ts, bs) if x is not None])

        elif tid == "split_gate":
            gl, gr, h_id = f"{a_id}_gate_l", f"{a_id}_gate_r", f"{a_id}_hero"
            self._add_card(sa, 3.6, 2.1, 6.1, 4.2, "Revealed Core", "Hidden behind gates", name=h_id, highlight=True)
            self.deck.rect(sa, 0.0, 1.75, sw * 0.5, sh_h - 1.75, fill=t.gradient("card_grad"), line=t.color("border"), radius=0.0, shape=MSO_SHAPE.RECTANGLE, name=gl)
            self.deck.rect(sa, sw * 0.5, 1.75, sw * 0.5, sh_h - 1.75, fill=t.gradient("card_grad"), line=t.color("border"), radius=0.0, shape=MSO_SHAPE.RECTANGLE, name=gr)
            self._rec(ia, gl, 0.0, 1.75, sw * 0.5, sh_h - 1.75, role="mask", trole="occluder", z=10)
            self._rec(ia, gr, sw * 0.5, 1.75, sw * 0.5, sh_h - 1.75, role="mask", trole="occluder", z=10)
            self._rec(ia, h_id, 3.6, 2.1, 6.1, 4.2, role="hero", trole="emerge_behind", z=1)

            self.deck.rect(sb, -sw * 0.5 - 0.5, 1.75, sw * 0.5, sh_h - 1.75, fill=t.gradient("card_grad"), radius=0.0, shape=MSO_SHAPE.RECTANGLE, name=gl)
            self.deck.rect(sb, sw + 0.5, 1.75, sw * 0.5, sh_h - 1.75, fill=t.gradient("card_grad"), radius=0.0, shape=MSO_SHAPE.RECTANGLE, name=gr)
            _, th, bh = self._add_card(sb, 2.2, 2.0, 8.93, 4.5, "Stage Unveiled", "Gates parted symmetrically", name=h_id, highlight=True)
            self._rec(ib, h_id, 2.2, 2.0, 8.93, 4.5, role="hero", trole="persist", z=1)
            build_targets_b.extend([x for x in (th, bh) if x is not None])

        elif tid == "accordion_reveal":
            slices = _ensure_demo_slice_images(self.deck.materials.cache_dir, 10)
            total_w, y_top, sl_h = 11.53, 2.05, 4.45
            sw_slice = total_w / 10.0
            for i, sp in enumerate(slices):
                nm = f"!!slice_{i}"
                ax = 0.90 + i * sw_slice
                ay = y_top + (0.6 if i % 2 == 0 else -0.45)
                p_a = sa.shapes.add_picture(str(sp), Inches(ax), Inches(ay), Inches(sw_slice * 0.65), Inches(sl_h * 0.72))
                p_a.name = nm
                self._rec(ia, nm, ax, ay, sw_slice * 0.65, sl_h * 0.72, role="chip", trole="persist")
                p_b = sb.shapes.add_picture(str(sp), Inches(ax), Inches(y_top), Inches(sw_slice + (0.012 if i < 9 else 0.0)), Inches(sl_h))
                p_b.name = nm
                self._rec(ib, nm, ax, y_top, sw_slice, sl_h, role="chip", trole="persist")

        elif tid == "shape_mask_expansion":
            mid = f"{a_id}_mask"
            self.deck.rect(sa, 5.16, 2.85, 3.0, 2.1, fill=ag, radius=1.05, name=mid)
            self._rec(ia, mid, 5.16, 2.85, 3.0, 2.1, role="mask", trole="handoff")
            _, tm, bm = self._add_card(sb, 0.90, 1.95, 11.53, 4.65, "Full Canvas Unmasked", "Expanded smoothly from rounded aperture", name=mid, highlight=True)
            self._rec(ib, mid, 0.90, 1.95, 11.53, 4.65, role="mask", trole="persist")
            build_targets_b.extend([x for x in (tm, bm) if x is not None])

        else:
            raise InvalidParameterError(f"Transition {tid!r} missing implementation")

        # The preceding end frame is authoritative. Never paint the next
        # example's labels or duplicate setup boxes over that frame.
        if carriers:
            existing = {sh.name for sh in original}
            destinations = {sh.name for sh in sb.shapes if sh.name.startswith("!!")}
            host = max(carriers, key=lambda sh: sh.width * sh.height)
            seeds = [sh for sh in sa.shapes if sh.shape_id not in old_ids and sh.name in destinations]
            group_w = max((sh.width for sh in seeds), default=host.width)
            group_h = max((sh.height for sh in seeds), default=host.height)
            ratio = min(.72 * host.width / group_w, .72 * host.height / group_h)
            for sh in list(sa.shapes):
                if sh.shape_id in old_ids:
                    continue
                if sh.name in existing or not sh.name.startswith("!!") or sh.name not in destinations:
                    sa.shapes._spTree.remove(sh._element)
                elif sh.left >= 0 and sh.left < Inches(sw):
                    # Seed missing children *under* the current subject.
                    sh.width, sh.height = int(sh.width*ratio), int(sh.height*ratio)
                    sh.left = host.left + (host.width - sh.width)//2
                    sh.top = host.top + (host.height - sh.height)//2
                    if sh.has_text_frame and sh.text:
                        sh.text = ""
                    host._element.addprevious(sh._element)
            for sh in sa.shapes:
                if sh.name in destinations:
                    self._rec(ia, sh.name, *(v/914400 for v in (sh.left, sh.top, sh.width, sh.height)))

        if dest_bridge:
            # Keep the configured advTm. A bridge is an intermediate pose,
            # never a second completed slide with text entrance animations.
            a_shapes = {sp.name: sp for sp in sa.shapes}
            for sp in list(sb.shapes):
                if sp.shape_id in dest_ids:
                    continue
                if not sp.name.startswith("!!"):
                    sb.shapes._spTree.remove(sp._element)
                elif sp.name in a_shapes:
                    for key in ("left", "top", "width", "height"):
                        setattr(sp, key, (getattr(a_shapes[sp.name], key) + getattr(sp, key)) // 2)
                    self._rec(ib, sp.name, *(v/914400 for v in (sp.left, sp.top, sp.width, sp.height)))
        elif self.deck.reduced_motion:
            self.deck.set_transition(sb, kind="fade", dur=min(500, dur))
        else:
            set_morph(sb, dur=dur, option="byObject", mode="replace")

        if not dest_bridge:
            self._apply_timeline(sb, ib, build_targets_b, stagger_ms=stagger_ms)
        for page, is_bridge in ((sa, source_bridge), (sb, dest_bridge)):
            if (tid == "device_to_fullscreen" and page is sb) or (tid == "fullscreen_to_device" and page is sa):
                continue
            if not is_bridge and not (old_ids if page is sa else dest_ids) and not any(sh.name.startswith(("num_s", "!!num")) for sh in page.shapes):
                self.deck.footer(page)

        self.deck.actors.register_handoff(
            HandoffLink(
                source_slide=ia,
                target_slide=ib,
                source_actors=[a_id],
                target_actors=[f"!!{x.lstrip('!')}" for x in (target_actors or [clean_actor])],
                relation=ActorRelation.FOCUS_HANDOFF,
                technique=tid,
                eye_path=f"{spec.start_state} -> {spec.end_state}",
                narrative_meaning=spec.display_name,
            )
        )
        return sa, sb, bridges
