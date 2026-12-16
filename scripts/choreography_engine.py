"""36-transition spatial relay choreography engine (`apple-keynote-ppt` v3.1.0)."""
from __future__ import annotations

import json
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any

from pptx.util import Inches

from .actor_registry import ActorRecord, ActorRelation, HandoffLink
from .exceptions import InvalidParameterError
from .launch_scenes import Stage
from .morph_engine import set_morph
from .motion_timeline import EasingCurve, MotionTimeline, TimelineAction, TimelineStage, TimingRelation
from .picture_moves import PICTURE_MOVES, picture_cover, picture_move, validate_artwork
from .product_stage import GRAPHITE, POSES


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
              "One centered product.",
              "Three components slide out beside the product.",
              "!!{actor}, !!{actor}::part0..3", "The assembled body hides the smaller parts.",
              ("Product intro -> feature breakdown", "Hardware overview -> key specs"),
              "Left-align hero directly with gentle fade."),
        _spec(2, "feature_to_detail", "A_subject_handoff", "Feature To Detail", 1050,
              "Three component photos.",
              "The copper heat sink expands into a macro view.",
              "!!{actor}, !!{actor}::part0..3", "Adjacent modules move beyond the frame.",
              ("Drill-down into one capability", "Module deep dive"),
              "Cross-fade into detail slide."),
        _spec(3, "detail_to_overview", "A_subject_handoff", "Detail To Overview", 1050,
              "A single impeller fills the frame.",
              "The impeller returns to a row of three parts.",
              "!!{actor}, !!{actor}::part0..3", "Siblings start outside the frame.",
              ("Return from deep dive to system map",),
              "Shrink detail with subtle fade."),
        _spec(4, "object_to_object", "A_subject_handoff", "Object To Object", 950,
              "The display sits beside a wake prompt.",
              "The enlarged dial moves left to reveal its function.",
              "!!{actor}", "The dial remains in front of the light.",
              ("Metaphor handoff", "Icon-to-hardware relay"),
              "Matched cross-fade."),
        _spec(5, "object_to_typography", "A_subject_handoff", "Object To Typography", 1000,
              "A small reading sits on the display.",
              "The value takes over the frame.",
              "!!{actor}", "The number sits above the product.",
              ("Visual hook -> bold thesis statement",),
              "Direct cut to giant typography."),
        _spec(6, "typography_to_object", "A_subject_handoff", "Typography To Object", 1050,
              "A large sound level reading.",
              "The value returns to the physical display.",
              "!!{actor}", "The number sits above the product.",
              ("Thesis statement -> product reveal",),
              "Fade-in hero below headline."),

        # B. Assembly & Disassembly (07-12)
        _spec(7, "radial_explode", "B_assembly", "Radial Explode", 1150,
              "A single product.",
              "Four components radiate around its center.",
              "!!{actor}, !!{actor}::part0..3", "The product covers all seeds.",
              ("Hardware teardown", "Subsystem architecture"),
              "Direct grid appearance of modules."),
        _spec(8, "magnetic_assembly", "B_assembly", "Magnetic Assembly", 1100,
              "Four alternating parts.",
              "All four disappear behind a growing product.",
              "!!{actor}, !!{actor}::part0..3", "The body stays in front.",
              ("Architecture synthesis -> unified product",),
              "Fade-out parts into product slide."),
        _spec(9, "layer_separation", "B_assembly", "Layer Separation", 1100,
              "Six registered Blender parts share a common camera.",
              "Six editable pictures separate along a diagonal.",
              "!!{actor}::foot, board, copper, rotor, grille, dial", "Strict front-to-back Z-order preserved.",
              ("Thermal stack", "Software architecture layers"),
              "Stacked list diagram."),
        _spec(10, "stack_peel", "B_assembly", "Stack Peel", 1050,
              "Four stacked details.",
              "A stepped row of macro crops.",
              "!!{actor}, !!{actor}::part0..3", "Dial on top.",
              ("Multi-feature card deck", "Workflow steps"),
              "Sequential horizontal fade-in."),
        _spec(11, "stack_collapse", "B_assembly", "Stack Collapse", 1000,
              "Four staggered images.",
              "Images slide into a stack.",
              "!!{actor}, !!{actor}::part0..3", "Dial on top.",
              ("Consolidating options -> chosen path",),
              "Fade to summary card."),
        _spec(12, "bento_magnetic_merge", "B_assembly", "Bento Magnetic Merge", 1150,
              "A two by two photo grid.",
              "A wide grille and tall product frame above two details.",
              "!!{actor}, !!{actor}::part0..3", "Keep each plate above its backing.",
              ("Executive feature summary", "At-a-glance recap"),
              "Static Bento grid."),

        # C. Camera Continuity (13-20)
        _spec(13, "infinite_push_in", "C_camera_continuity", "Infinite Push In", 1150,
              "Framed image at centre.",
              "Move into a full-stage detail using a tighter crop.",
              "!!{actor}", "One picture is reused with native crop values.",
              ("Zoom into chip/OLED/UI",),
              "Standard scale-up Morph."),
        _spec(14, "infinite_pull_out", "C_camera_continuity", "Infinite Pull Out", 1150,
              "Full-stage detail crop.",
              "Pull the same image back to a centred portrait.",
              "!!{actor}", "Restore the wider field of view.",
              ("Macro detail -> full ecosystem",),
              "Shrink hero with fade."),
        _spec(15, "continuous_horizontal_pan", "C_camera_continuity", "Continuous Horizontal Pan", 1050,
              "Two views on a horizontal rail.",
              "Move to the next pair of cropped views.",
              "!!{actor}::rail0..2", "The shared panel crosses the stage.",
              ("Wide storyboard", "Multi-chapter horizontal tour"),
              "Push left transition."),
        _spec(16, "continuous_vertical_scroll", "C_camera_continuity", "Continuous Vertical Scroll", 1050,
              "Two bands of one source image.",
              "Scroll upwards to reveal the third band.",
              "!!{actor}::band0..2", "Keep the middle band visible.",
              ("Web-style product narrative scroll",),
              "Push up transition."),
        _spec(17, "diagonal_camera_travel", "C_camera_continuity", "Diagonal Camera Travel", 1050,
              "Lower-right picture framing.",
              "Pan to the upper left and reframe the subject.",
              "!!{actor}", "A single moving picture changes its central crop.",
              ("Spatial map navigation",),
              "Linear Morph shift."),
        _spec(18, "multi_layer_parallax", "C_camera_continuity", "Multi-layer Parallax", 1050,
              "Overview with a foreground macro crop.",
              "The foreground moves faster across the same source.",
              "!!{actor}::background, !!{actor}::detail", "The detail stays in front.",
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
              "Circular crop of a single source photo.",
              "Expand the portal into a rectangular view.",
              "!!{actor}::iris", "The picture uses native slide geometry.",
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
              "Speed control on a phone.",
              "The same control docks on the dial.",
              "!!{actor}", "Value above glass.",
              ("Ecosystem continuity Desktop -> Tablet -> Phone",),
              "Side-by-side device comparison."),
        _spec(24, "ui_element_extraction", "D_ui_device", "UI Element Extraction", 1050,
              "A compact sound waveform.",
              "The waveform expands beside the product.",
              "!!{actor}::wave0..50", "51 editable samples slide together.",
              ("Explaining one interactive control",),
              "Highlighted callout box."),
        _spec(25, "ui_element_reintegration", "D_ui_device", "UI Element Reintegration", 1050,
              "An expanded sound waveform.",
              "The samples return to the console.",
              "!!{actor}::wave0..50", "51 editable samples slide together.",
              ("Returning control back to full dashboard",),
              "Fade back to full dashboard."),
        _spec(26, "wake_ripple", "D_ui_device", "Wake Ripple", 1150,
              "Compact rings behind the display.",
              "Four rings radiate from the growing device.",
              "!!{actor}", "Device in front.",
              ("Tap/wake interaction -> active console",),
              "Glow intensity pulse."),

        # E. Data & Structure Handoff (27-32)
        _spec(27, "number_to_chart", "E_data_structure", "Number To Chart", 1050,
              "A centered reading.",
              "Seven sample bars expand beside the value.",
              "!!{actor}", "Final bar carries the accent.",
              ("Headline claim -> empirical chart proof",),
              "Direct cut to chart."),
        _spec(28, "chart_to_metric", "E_data_structure", "Chart To Metric", 1050,
              "Seven speed samples.",
              "The last value grows to fill the slide.",
              "!!{actor}", "Bars shrink to ticks.",
              ("Chart exploration -> singular takeaway KPI",),
              "Fade to giant metric."),
        _spec(29, "list_to_orbit", "E_data_structure", "List To Orbit", 1150,
              "Parts listed to the left.",
              "Four parts surround the product.",
              "!!{actor}, !!{actor}::part0..3", "Keep the body inside the orbit.",
              ("Sequential pipeline -> non-blocking event loop",),
              "Static ring diagram."),
        _spec(30, "grid_to_architecture", "E_data_structure", "Grid To Architecture", 1050,
              "Four parts in a grid.",
              "A labelled exploded stack.",
              "!!{actor}::part0..3", "Callouts flank each layer.",
              ("Feature list -> connected system architecture",),
              "Static architecture slide."),
        _spec(31, "timeline_to_feature", "E_data_structure", "Timeline To Feature", 1050,
              "Four milestones.",
              "The heat sink moves out of the timeline.",
              "!!{actor}::part0..3", "The track drops below the detail.",
              ("Roadmap -> deep dive on key milestone",),
              "Fade to milestone detail."),
        _spec(32, "architecture_to_product", "E_data_structure", "Architecture To Product", 1100,
              "Four labelled components beside the body.",
              "The product moves to center as components recede.",
              "!!{actor}, !!{actor}::part0..3", "Product in front.",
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
              "Two cropped picture halves meet over the wider view.",
              "Gates part to reveal the same photograph at a different scale.",
              "!!{actor}::gate0..1, !!{actor}::inside", "Two detail crops sit over the main photo.",
              ("Dramatic keynote act reveal",),
              "Split transition."),
        _spec(35, "accordion_reveal", "F_advanced_reveal", "Accordion Reveal", 1100,
              "Ten staggered vertical strips from a single picture.",
              "Join the strips into one continuous image.",
              "!!{actor}::slat0..9", "Native crops with fractional overlap soften seams.",
              ("Editorial poster reveal", "Hardware silhouette shatter/assemble"),
              "Single full image fade-in.",
              media_note="Ten editable native crops share a single picture with fractional overlap."),
        _spec(36, "shape_mask_expansion", "F_advanced_reveal", "Shape Mask Expansion", 1050,
              "Small rounded image aperture.",
              "Expand to a wide rounded picture.",
              "!!{actor}::window", "Adjust geometry and crop together.",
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
        "version": "3.1.0",
        "count": len(TRANSITION_SPECS),
        "transitions": [s.to_dict() for s in sorted(TRANSITION_SPECS.values(), key=lambda x: x.number)],
    }
    dest.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
    return dest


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
        artwork: str | Path | None = None,
    ) -> tuple[Any, Any, list[Any]]:
        """Populate/choreograph Slide A -> (optional Bridge) -> Slide B for any of the 36 transitions."""
        spec = get_transition_spec(transition_id)
        dur = duration_ms if duration_ms is not None else spec.duration_ms
        tid = spec.transition_id
        validate_artwork(tid, artwork)
        captioned = bool(title_a or title_b)
        t = self.deck.theme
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
        for page, blocked, title in [(sa, source_bridge or original, title_a),
                                     (sb, dest_bridge or dest_ids, title_b)]:
            if blocked or (not title and (artwork or tid in PICTURE_MOVES or tid == "foreground_wipe")):
                continue
            if (tid == "device_to_fullscreen" and page is sb) or (tid == "fullscreen_to_device" and page is sa):
                continue
            label = title or f"{spec.number:02d}     /     {spec.display_name.upper()}"
            self.deck.text(page, .68, .37, sw-1.36, .56, label, size=19 if title else 12,
                           char_sp=95, bold=True, color=fg_sec, name=f"caption_{spec.number}")

        build_targets_b: list[Any] = []
        a_id = f"!!{clean_actor}"
        if spec.number in (*range(1, 9), 10, 11, 12, *range(21, 33)):
            targets = target_actors
            if tid == "magnetic_assembly" and not targets:
                targets = [sp.name for sp in carriers if sp.name != a_id][:4]
            for end, page, number in [(False, sa, ia), (True, sb, ib)]:
                stage = Stage(self, page, number, a_id, targets)
                stage.draw(spec.number, end)
                if end and spec.number in (1, 2, 3, 4, 5, 29, 30):
                    build_targets_b.extend(stage.builds)

        elif tid == "layer_separation":
            from .assembly import PARTS, add_assembly
            spread = dict(zip(PARTS, POSES["spread"]))
            for page, number, pose in [(sa, ia, "closed"), (sb, ib, spread)]:
                boxes = add_assembly(page, clean_actor, pose, center=(6.67, 3.94), width=6.35, plates=GRAPHITE)
                for z, (name, box) in enumerate(boxes.items()):
                    self._rec(number, name, *box, role="chip", trole="persist", z=z)

        # ---- Category C: Camera Continuity (13-20) ----
        elif tid in PICTURE_MOVES:
            for step, (page, number) in enumerate(((sa, ia), (sb, ib))):
                # A preceding pose takes priority over demonstration source crops.
                if step == 0 and any(sh.name == a_id or sh.name.startswith(a_id+"::") for sh in carriers):
                    continue
                boxes = picture_move(tid, a_id, page, step, sw, sh_h, artwork=artwork, captioned=captioned)
                for z, (name, box) in enumerate(boxes.items()):
                    self._rec(number, name, *box, role="hero", z=z)

        elif tid == "orbit_camera":
            nm = f"{a_id}_orbit"
            from .native_orbit import add_orbit_pose
            for page, number, pose, cx in [(sa, ia, 1, 9.55), (sb, ib, 2, 3.7)]:
                self.deck.glow(page, cx, 4.15, 4.7, "426AA0", alpha=42, slot=1)
                box = add_orbit_pose(page, nm, pose, center=(cx, 4.15), scale=1.55)
                self._rec(number, nm, *box, path="orbit_3d")
                self.deck.text(page, .5, .93, sw-1, .72, "AeroCore S1",
                               size=31, bold=True, align="c", color=fg)
                self.deck.text(page, .5, 6.71, sw-1, .45,
                               "Intake grille" if pose == 1 else "Machined base",
                               size=16, align="c", color=fg_sec)

        # ---- Category F: Advanced Reveals (33-36) ----
        elif tid == "foreground_wipe":
            wid = f"{a_id}_wiper"
            stage = (sw*.075, sh_h*.253, sw*.85, sh_h*.626) if captioned else (0, 0, sw, sh_h)
            if not original:
                picture_cover(sa, GRAPHITE/"lead.png", f"{a_id}_scene_a", stage)
            picture_cover(sa, GRAPHITE/"lead.png", wid, (-sw - 0.5, 0.0, sw + 0.4, sh_h), zoom=1.85, focus=(.48, .73))
            self._rec(ia, wid, -sw - 0.5, 0.0, sw + 0.4, sh_h, role="mask", trole="handoff", z=20)

            if bridges:
                br = bridges[0]
                picture_cover(br, GRAPHITE/"lead.png", wid, (0.0, 0.0, sw, sh_h), zoom=1.85, focus=(.48, .73))
                set_morph(br, dur=320, adv_click=False, adv_tm_ms=50)
                self._rec(self.deck._slide_num(br), wid, 0.0, 0.0, sw, sh_h, role="mask", trole="bridge", z=20)

            if not dest_ids:
                picture_cover(sb, GRAPHITE/"land.png", f"{a_id}_scene_b", stage)
            picture_cover(sb, GRAPHITE/"lead.png", wid, (sw + 0.5, 0.0, sw + 0.4, sh_h), zoom=1.85, focus=(.48, .73))
            self._rec(ib, wid, sw + 0.5, 0.0, sw + 0.4, sh_h, role="mask", trole="exit", z=20)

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
