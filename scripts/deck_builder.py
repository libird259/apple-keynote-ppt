"""Unified DeckBuilder API for apple-keynote-ppt v2.0.0."""
from __future__ import annotations

import sys
from pathlib import Path
from typing import Any

if not __package__:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
    __package__ = "scripts"

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from .actor_registry import ActorRegistry
from .animation_engine import AnimationSpec, MotionDirector, MotionLevel
from .art_director import ArtDirectionPlan, ArtDirector, PresentationBrief, SlideInput
from .camera_engine import CameraEngine, CameraMovePlan
from .continuity_engine import BridgeSlideManager, ContinuityEngine
from .exceptions import InvalidParameterError, ProtectedInputError
from .layout_catalog import render_layout as _render_catalog_layout
from .material_engine import (
    MaterialEngine,
    apply_gradient_typography,
    apply_rounded_image_mask,
    crop_to_aspect,
    rgb,
)
from .morph_engine import (
    SceneGraph,
    SmartTextMatcher,
    clear_transition,
    inspect_transition,
    read_deck_meta,
    set_fade_black,
    set_morph,
    set_transition,
    write_deck_meta,
)
from .narrative_engine import CopyMode
from .theme_engine import ThemeSpec, get_theme, normalize_hex, resolve_os_fonts
from .transition_planner import MotionIntensity

EMU = 914400

# Backward-compatible Dark Keynote token dictionary
TOKENS: dict[str, Any] = {
    "BG": "000000",
    "WHITE": "F5F5F7",
    "GRAY": "8E8E93",
    "LGRAY": "AEAEB2",
    "DGRAY": "48484A",
    "CARD": ("1F1F24", "111114"),
    "CARD_HI": ("242233", "111117"),
    "CARD_GREEN": ("112418", "0A150E"),
    "LINE": "32323A",
    "LINE_HI": "7465FF",
    "BLUE": ("2997FF", "5AC8FA"),
    "WARM": ("FF9F0A", "FF375F"),
    "BRAND": ("8168FF", "2AC9FF"),
    "PINK": ("FF6EC7", "7B61FF"),
    "GREEN": ("30D158", "64D2FF"),
}


def _apply_alpha_to_shape(spPr: etree._Element, alpha_pct: float) -> None:
    val = str(max(0, min(100000, int(round(alpha_pct * 1000)))))
    for clr in spPr.findall(".//" + qn("a:srgbClr")):
        for old in clr.findall(qn("a:alpha")):
            clr.remove(old)
        etree.SubElement(clr, qn("a:alpha")).set("val", val)


class DeckBuilder:
    """High-level Apple Keynote Spatial-Morph PowerPoint deck builder.

    Supports multi-theme styling, OS-safe dual-script typography, optical materials,
    smart anti-ghosting title naming, cross-slide SceneGraph tracking, idempotent OOXML
    transitions & builds, non-destructive editing of existing `.pptx` decks, and 20 layouts.
    """

    def __init__(
        self,
        deck_title: str = "",
        *,
        theme: str | Path | ThemeSpec = "keynote_dark",
        bg: str | None = None,
        cjk_bold: str | None = None,
        cjk_light: str | None = None,
        latin: str | None = None,
        mono: str | None = None,
        reduced_motion: bool = False,
        motion_level: MotionLevel | str = MotionLevel.SPATIAL_REFLOW,
        motion_intensity: MotionIntensity | str = MotionIntensity.BALANCED,
        allow_bridge_slides: bool = True,
        strict_slide_count: bool = False,
        copy_mode: CopyMode | str = CopyMode.PRODUCT_LAUNCH,
        cache_dir: str | Path | None = None,
        source_pptx: str | Path | None = None,
        platform_override: str | None = None,
        slide_width_in: float = 13.333,
        slide_height_in: float = 7.5,
        morph_container_prefixes: tuple[str, ...] = (
            "!!card_",
            "!!hw_",
            "!!in_",
            "!!pill",
            "!!bento_",
            "!!core_",
            "!!mod_",
            "!!oled_c",
        ),
    ) -> None:
        if slide_width_in <= 0 or slide_height_in <= 0:
            raise InvalidParameterError("Slide dimensions must be positive")

        self.theme: ThemeSpec = get_theme(theme)
        self.source_pptx: Path | None = Path(source_pptx).resolve() if source_pptx else None

        if self.source_pptx is not None:
            if not self.source_pptx.is_file():
                raise InvalidParameterError(f"Source presentation not found: {self.source_pptx}")
            self.prs = Presentation(str(self.source_pptx))
            existing_meta = read_deck_meta(self.prs)
            if not reduced_motion and existing_meta.get("reduced_motion"):
                reduced_motion = True
        else:
            self.prs = Presentation()
            self.prs.slide_width = Inches(slide_width_in)
            self.prs.slide_height = Inches(slide_height_in)

        self.sw: float = self.prs.slide_width / EMU
        self.sh: float = self.prs.slide_height / EMU
        self.blank = self.prs.slide_layouts[min(6, len(self.prs.slide_layouts) - 1)]
        self.deck_title = deck_title
        self.default_bg = normalize_hex(bg) if bg is not None else self.theme.color("bg")

        resolved_fonts = resolve_os_fonts(self.theme, platform_override=platform_override)
        self.cjk_bold = cjk_bold or resolved_fonts["cjk_bold"]
        self.cjk_light = cjk_light or resolved_fonts["cjk_light"]
        self.latin = latin or resolved_fonts["latin"]
        self.mono = mono or resolved_fonts["mono"]

        self.reduced_motion = bool(reduced_motion)
        self.motion_intensity = (
            MotionIntensity.MINIMAL
            if self.reduced_motion
            else (
                motion_intensity
                if isinstance(motion_intensity, MotionIntensity)
                else MotionIntensity(str(motion_intensity).lower())
            )
        )
        self.reduced_motion = self.motion_intensity == MotionIntensity.MINIMAL
        self.allow_bridge_slides = bool(allow_bridge_slides) and not self.reduced_motion
        self.strict_slide_count = bool(strict_slide_count)
        write_deck_meta(
            self.prs,
            reduced_motion=self.reduced_motion,
            motion_intensity=self.motion_intensity.value,
            allow_bridge_slides=self.allow_bridge_slides,
            strict_slide_count=self.strict_slide_count,
            composition_mode=existing_meta["composition_mode"] if self.source_pptx else "manual",
        )
        self.default_motion_level = (
            motion_level if isinstance(motion_level, MotionLevel) else MotionLevel(str(motion_level).lower())
        )
        self.copy_mode = copy_mode if isinstance(copy_mode, CopyMode) else CopyMode(str(copy_mode).lower())
        self.morph_container_prefixes = morph_container_prefixes

        self.materials = MaterialEngine(self.theme, cache_dir=cache_dir)
        self.motion = MotionDirector(
            reduced_motion=self.reduced_motion,
            default_level=self.default_motion_level,
            morph_container_prefixes=morph_container_prefixes,
        )
        self.camera = CameraEngine(slide_width=self.sw, slide_height=self.sh)
        self.scene = SceneGraph(slide_width=self.sw, slide_height=self.sh)
        self.actors = ActorRegistry(slide_width=self.sw, slide_height=self.sh)
        self.bridge_manager = BridgeSlideManager(
            allow_bridge_slides=self.allow_bridge_slides and not self.reduced_motion,
            strict_slide_count=self.strict_slide_count,
        )
        self.continuity = ContinuityEngine(self)
        self.text_matcher = SmartTextMatcher()
        self.art_director = ArtDirector()
        self.direction_plan: ArtDirectionPlan | None = None
        self._slide_index_map: dict[int, int] = {
            sl.slide_id: idx + 1 for idx, sl in enumerate(self.prs.slides)
        }
        self.bridge_manager.rebuild(self)

    @classmethod
    def from_existing(
        cls,
        pptx_path: str | Path,
        *,
        theme: str | Path | ThemeSpec = "keynote_dark",
        reduced_motion: bool = False,
        cache_dir: str | Path | None = None,
    ) -> DeckBuilder:
        """Open an existing `.pptx` non-destructively for Morph/animation upgrades."""
        return cls(theme=theme, reduced_motion=reduced_motion, cache_dir=cache_dir, source_pptx=pptx_path)

    def _slide_num(self, slide) -> int:
        if slide.slide_id not in self._slide_index_map:
            self._slide_index_map[slide.slide_id] = len(self.prs.slides)
        return self._slide_index_map[slide.slide_id]

    def new_slide(self, notes: str = "", bg: str | None = None):
        """Append a blank content slide using theme background and optional speaker notes."""
        s = self.prs.slides.add_slide(self.blank)
        phys_idx = len(self.prs.slides)
        self._slide_index_map[s.slide_id] = phys_idx
        self.bridge_manager.page_map.register_content(phys_idx)
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = rgb(bg or self.default_bg)
        if notes:
            s.notes_slide.notes_text_frame.text = notes
        return s

    def _style_run(
        self,
        run,
        size: float,
        color: str,
        bold: bool,
        font: str,
        ea_font: str,
        grad: tuple[str, str] | list[str] | None,
    ) -> None:
        f = run.font
        f.size = Pt(size)
        f.bold = bold
        f.name = font
        rPr = run._r.get_or_add_rPr()
        for tag, tf_name in (("a:ea", ea_font), ("a:cs", font)):
            el = rPr.find(qn(tag))
            if el is None:
                el = etree.SubElement(rPr, qn(tag))
            el.set("typeface", tf_name)
        if grad:
            apply_gradient_typography(run, list(grad))
        else:
            f.color.rgb = rgb(color)

    def text(
        self,
        s,
        x: float,
        y: float,
        w: float,
        h: float,
        content,
        size: float | None = None,
        color: str | None = None,
        bold: bool = False,
        font: str | None = None,
        align: str = "l",
        grad: tuple[str, str] | list[str] | None = None,
        anchor: str = "t",
        spacing: float = 1.06,
        char_sp: int | None = None,
        name: str | None = None,
        rot: float = 0.0,
    ):
        """Add dual-script formatted textbox with optional inline OOXML text gradient."""
        if align not in ("l", "c", "r"):
            raise InvalidParameterError(f"align must be 'l', 'c', or 'r', got {align!r}")
        if anchor not in ("t", "m", "b"):
            raise InvalidParameterError(f"anchor must be 't', 'm', or 'b', got {anchor!r}")
        eff_size = self.theme.type_scale.body if size is None else float(size)
        if eff_size <= 0:
            raise InvalidParameterError(f"Font size must be positive, got {eff_size}")
        eff_color = normalize_hex(color) if color is not None else self.theme.color("fg")
        latin_def = font or self.latin

        tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        if name:
            tb.name = name
        if rot:
            tb.rotation = rot
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]

        paras = content.split("\n") if isinstance(content, str) else content
        for i, p in enumerate(paras):
            para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            para.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
            para.line_spacing = spacing
            runs = [(p, {})] if isinstance(p, str) else p
            for txt, opts in runs:
                r = para.add_run()
                r.text = txt
                rb = opts.get("bold", bold)
                rf = opts.get("font", latin_def)
                rea = opts.get("ea", self.cjk_bold if rb else self.cjk_light) if rf != self.mono else self.mono
                self._style_run(
                    r,
                    opts.get("size", eff_size),
                    opts.get("color", eff_color),
                    rb,
                    rf,
                    rea,
                    opts.get("grad", grad),
                )
                sp = opts.get("char_sp", char_sp)
                if sp is not None:
                    r._r.get_or_add_rPr().set("spc", str(sp))
        return tb

    def rect(
        self,
        s,
        x: float,
        y: float,
        w: float,
        h: float,
        fill: tuple[str, str] | str | None = None,
        line: str | None = None,
        radius: float | None = None,
        shape=MSO_SHAPE.ROUNDED_RECTANGLE,
        lw: float = 0.9,
        angle: float = 90.0,
        name: str | None = None,
        rot: float = 0.0,
        alpha: float | None = None,
        dash: bool = False,
        _fill_unset: bool = False,
    ):
        """Add rectangle or rounded rectangle with solid or gradient fill and optional alpha."""
        if w <= 0 or h <= 0:
            raise InvalidParameterError(f"Shape width and height must be positive, got ({w}, {h})")
        eff_rad = self.theme.radius.card if radius is None else radius
        sh = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
        if name:
            sh.name = name
        if rot:
            sh.rotation = rot
        if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
            sh.adjustments[0] = min(0.5, max(0.0, eff_rad) / max(0.01, min(w, h)))

        if fill is None and _fill_unset:
            fill = self.theme.gradient("card_grad")

        if fill is None:
            sh.fill.background()
        elif isinstance(fill, (tuple, list)):
            sh.fill.gradient()
            sh.fill.gradient_angle = angle
            st = sh.fill.gradient_stops
            st[0].color.rgb = rgb(fill[0])
            st[0].position = 0.0
            st[1].color.rgb = rgb(fill[1])
            st[1].position = 1.0
            if alpha is not None:
                _apply_alpha_to_shape(sh._element.spPr, alpha)
        else:
            sh.fill.solid()
            sh.fill.fore_color.rgb = rgb(fill)
            if alpha is not None:
                _apply_alpha_to_shape(sh._element.spPr, alpha)

        if line:
            sh.line.color.rgb = rgb(line)
            sh.line.width = Pt(lw)
            if dash:
                etree.SubElement(sh.line._get_or_add_ln(), qn("a:prstDash")).set("val", "dash")
        else:
            sh.line.fill.background()
        sh.shadow.inherit = False
        sh.text_frame.text = ""
        return sh

    def glow(self, s, cx: float, cy: float, r: float, color: str | None = None, alpha: int | None = None, slot: int | None = None):
        """Add true OOXML circular radial glow (`!!glow<N>`)."""
        return self.materials.add_atmospheric_glow(s, cx, cy, radius=r, color=color, alpha=alpha, slot=slot)

    def line(
        self,
        s,
        x1: float,
        y1: float,
        x2: float,
        y2: float,
        color: str | None = None,
        w: float = 1.25,
        arrow: bool = False,
        dash: bool = False,
        name: str | None = None,
    ):
        """Add straight vector connector line with optional dash or arrowhead."""
        c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        if name:
            c.name = name
        c.line.color.rgb = rgb(color or self.theme.color("border"))
        c.line.width = Pt(w)
        ln = c.line._get_or_add_ln()
        if dash:
            etree.SubElement(ln, qn("a:prstDash")).set("val", "dash")
        if arrow:
            t = etree.SubElement(ln, qn("a:tailEnd"))
            t.set("type", "triangle")
            t.set("w", "med")
            t.set("h", "med")
        return c

    @staticmethod
    def round_pic(pic, radius_in: float):
        """Crop picture shape to rounded rectangle using exact inch-to-adjustment math."""
        return apply_rounded_image_mask(pic, radius_in)

    def phone(
        self,
        s,
        x: float,
        y: float,
        h: float,
        img_path: str | Path,
        tag: str | None = None,
        aspect: float = 390 / 844,
        bezel: float = 0.085,
        r_frame: float = 0.42,
        r_img: float = 0.34,
        lw: float = 1.25,
    ):
        """Create a composite phone mockup (`!!<tag>::frame` + `!!<tag>::screen`)."""
        w = h * aspect
        cropped = crop_to_aspect(img_path, w, h, out_dir=self.materials.cache_dir)
        frame = self.rect(
            s,
            x - bezel,
            y - bezel,
            w + bezel * 2,
            h + bezel * 2,
            fill=("1C1C20", "0C0C0E"),
            line="63636A",
            radius=r_frame,
            lw=lw,
            name=f"!!{tag}::frame" if tag and not str(tag).startswith("!!") else (f"{tag}::frame" if tag else None),
        )
        pic = s.shapes.add_picture(str(cropped), Inches(x), Inches(y), Inches(w), Inches(h))
        self.round_pic(pic, r_img)
        if tag:
            clean_tag = tag if str(tag).startswith("!!") else f"!!{tag}"
            pic.name = f"{clean_tag}::screen"
        return frame, pic, w

    def device_mockup(self, s, x: float, y: float, h: float, img_path: str | Path, device_type: str = "phone", tag: str | None = None):
        """Create a `phone`, `tablet`, `laptop`, or `desktop` composite device mockup."""
        return self.materials.add_device_mockup(s, x, y, h, img_path, device_type=device_type, tag=tag)

    def liquid_glass(self, s, x: float, y: float, w: float, h: float, name: str | None = None, native_only: bool = False, **kwargs: Any):
        """Render a multi-layer Liquid Glass plate with automatic native fallback option."""
        return self.materials.add_surface_card(
            s, x, y, w, h, material="liquid_glass", name=name, native_only=native_only, slide_w=self.sw, slide_h=self.sh, **kwargs
        )

    def eyebrow(
        self,
        s,
        label_text: str,
        y: float = 0.72,
        grad: tuple[str, str] | None = None,
        x: float | None = None,
        align: str = "l",
        w: float | None = None,
        force_morph: bool = False,
        name: str | None = None,
    ):
        """Add slide eyebrow label using SmartTextMatcher to prevent morph ghosting on text changes."""
        ex = self.theme.spacing.margin_x if x is None else x
        width = w if w is not None else max(2.0, self.sw - self.theme.spacing.margin_x - ex)
        snum = self._slide_num(s)
        resolved_name, _ = self.text_matcher.resolve_name("eyebrow", label_text, snum, explicit_name=name, force_morph=force_morph)
        return self.text(
            s,
            ex,
            y,
            width,
            0.38,
            label_text,
            size=self.theme.type_scale.eyebrow,
            bold=True,
            grad=grad or self.theme.gradient("brand_grad"),
            align=align,
            char_sp=240,
            name=resolved_name,
        )

    def title(
        self,
        s,
        headline: str,
        y: float = 1.08,
        size: float | None = None,
        x: float | None = None,
        align: str = "l",
        w: float | None = None,
        grad: tuple[str, str] | None = None,
        h: float = 1.05,
        spacing: float = 1.05,
        force_morph: bool = False,
        name: str | None = None,
    ):
        """Add slide headline with CJK-safe SmartTextMatcher (continuous `!!title` only when unchanged)."""
        tx = self.theme.spacing.margin_x if x is None else x
        width = w if w is not None else max(3.0, self.sw - self.theme.spacing.margin_x - tx)
        eff_size = self.theme.type_scale.slide_title if size is None else size
        snum = self._slide_num(s)
        resolved_name, _ = self.text_matcher.resolve_name("title", headline, snum, explicit_name=name, force_morph=force_morph)
        return self.text(
            s,
            tx,
            y,
            width,
            h,
            headline,
            size=eff_size,
            color=self.theme.color("fg"),
            bold=True,
            align=align,
            grad=grad,
            spacing=spacing,
            name=resolved_name,
        )

    def footer(self, s, left_text: str | None = None):
        """Add subtle slide footer and logical slide index (bridge slides don't advance numbering)."""
        phys_n = self._slide_num(s)
        n = self.bridge_manager.page_map.physical_to_logical.get(phys_n, phys_n)
        mx = self.theme.spacing.margin_x
        fy = self.sh - self.theme.spacing.margin_bottom
        muted = self.theme.color("fg_muted")
        foot_txt = left_text if left_text is not None else self.deck_title
        foot_name, _ = self.text_matcher.resolve_name("foot", foot_txt, n)
        self.text(s, mx, fy, 7.2, 0.28, foot_txt, size=self.theme.type_scale.footer, color=muted, name=foot_name)
        self.text(s, self.sw - mx - 1.0, fy, 1.0, 0.28, f"{n:02d}", size=self.theme.type_scale.footer, color=muted, align="r", name=f"num_s{phys_n:02d}")

    # ------------------------------------------------------------------
    # Idempotent Transitions & Animations
    # ------------------------------------------------------------------

    @staticmethod
    def add_fade_black(s, dur: int = 900, mode: str = "replace"):
        return set_fade_black(s, dur=dur, thru_black=True, mode=mode)

    @staticmethod
    def add_morph(s, dur: int = 950, option: str = "byObject", mode: str = "replace"):
        return set_morph(s, dur=dur, option=option, mode=mode)

    @staticmethod
    def set_transition(s, kind: str = "morph", dur: int = 950, mode: str = "replace", **kwargs: Any):
        return set_transition(s, kind=kind, dur=dur, mode=mode, **kwargs)

    @staticmethod
    def inspect_transition(s):
        return inspect_transition(s)

    @staticmethod
    def clear_transition(s) -> int:
        return clear_transition(s)

    def add_builds(
        self,
        s,
        start: int = 40,
        total: int = 780,
        max_step: int = 115,
        fade_dur: int | None = None,
        move_dur: int | None = None,
        level: MotionLevel | str | None = None,
        direction: str = "up",
        trigger: str = "auto",
        mode: str = "replace",
        custom_specs: list[AnimationSpec] | None = None,
    ) -> int:
        return self.motion.apply_builds(
            s,
            level=level,
            start=start,
            total=total,
            max_step=max_step,
            fade_dur=fade_dur,
            move_dur=move_dur,
            direction=direction,
            trigger=trigger,
            mode=mode,
            custom_specs=custom_specs,
        )

    def clear_generated_animations(self, s) -> int:
        return self.motion.clear_generated_animations(s)

    @classmethod
    def from_brief(cls, brief: PresentationBrief, *, auto_advance: bool = False, cache_dir=None):
        """Render the supplied content and expose the resolved storyboard on direction_plan.

        Stamps ``composition_mode="from_brief"`` into the deck metadata so callers and
        ``audit_structure`` can distinguish automatic builds from hand-tuned examples.
        """
        from dataclasses import replace

        from .directed_slides import render_brief

        items = []
        for i, entry in enumerate(brief.slides_input, 1):
            if not isinstance(entry, SlideInput):
                raise InvalidParameterError(f"Slide {i}: expected a SlideInput")
            items.append(entry._normalized(i))
        brief = replace(brief, slides_input=items)
        plan = ArtDirector().design(brief)
        deck = cls(brief.goal, theme=plan.theme, motion_intensity=plan.motion_intensity,
                   copy_mode=plan.copy_mode, allow_bridge_slides=brief.allow_bridge_slides,
                   strict_slide_count=brief.strict_slide_count, cache_dir=cache_dir)
        render_brief(deck, brief.slides_input, plan, auto_advance=auto_advance, brief=brief)
        deck.direction_plan = plan
        write_deck_meta(
            deck.prs,
            reduced_motion=deck.reduced_motion,
            motion_intensity=deck.motion_intensity.value,
            allow_bridge_slides=deck.allow_bridge_slides,
            strict_slide_count=deck.strict_slide_count,
            composition_mode="from_brief",
        )
        return deck

    def plan_art_direction(self, brief: PresentationBrief) -> ArtDirectionPlan:
        return self.art_director.design(brief)

    def render_layout(self, layout_name: str, content: dict[str, Any] | None = None, slide=None, notes: str = ""):
        return _render_catalog_layout(self, layout_name, content=content, slide=slide, notes=notes)

    def plan_camera_move(self, technique: str, tag: str = "hero", count: int = 3, duration_ms: int | None = None) -> CameraMovePlan:
        return self.camera.plan_move(technique, tag=tag, count=count, duration_ms=duration_ms)

    def transition(
        self,
        *,
        source=None,
        target=None,
        effect: str = "hero_to_feature",
        actor: str = "hero",
        duration_ms: int | None = None,
        stagger_ms: int = 75,
        title_a: str | None = None,
        title_b: str | None = None,
        artwork: str | Path | None = None,
    ):
        """Apply a spatial relay. Picture moves accept a PNG/JPEG via artwork.

        Omit both titles to suppress gallery labels on custom pictures.
        """
        return self.continuity.transition(
            source=source,
            target=target,
            effect=effect,
            actor=actor,
            duration_ms=duration_ms,
            stagger_ms=stagger_ms,
            title_a=title_a,
            title_b=title_b,
            artwork=artwork,
        )

    def handoff(
        self,
        *,
        source_actor: str,
        target_actors: list[str],
        effect: str = "radial_explode",
        source_slide=None,
        target_slide=None,
        stagger_ms: int = 65,
        duration_ms: int | None = None,
        title_a: str | None = None,
        title_b: str | None = None,
    ):
        """Execute a 1-to-N or N-to-1 subject handoff between `source_actor` and `target_actors`."""
        return self.continuity.handoff(
            source_actor=source_actor,
            target_actors=target_actors,
            effect=effect,
            source_slide=source_slide,
            target_slide=target_slide,
            stagger_ms=stagger_ms,
            duration_ms=duration_ms,
            title_a=title_a,
            title_b=title_b,
        )

    def sequence(
        self,
        *,
        scenes: list[dict[str, Any]],
        mode: str = "continuous",
        advance: str = "single_click",
        allow_demo_assets: bool | None = None,
    ):
        """Use allow_demo_assets=False to forbid bundled presets in a client sequence."""
        return self.continuity.sequence(scenes=scenes, mode=mode, advance=advance,
                                        allow_demo_assets=allow_demo_assets)

    def add_bridge_slide(
        self,
        *,
        after_logical_slide: int | None = None,
        transition_id: str = "bridge_step",
        morph_dur_ms: int = 380,
        adv_tm_ms: int = 50,
    ):
        """Insert an auto-advancing Bridge Slide unless disabled or `strict_slide_count=True`."""
        after_n = after_logical_slide if after_logical_slide is not None else max(1, len(self.bridge_manager.page_map.logical_to_physical))
        return self.bridge_manager.create_bridge_slide(
            self,
            after_logical_slide=after_n,
            transition_id=transition_id,
            morph_dur_ms=morph_dur_ms,
            adv_tm_ms=adv_tm_ms,
        )

    def logical_page_manifest(self) -> dict[str, Any]:
        """Return mapping between logical content slides and physical PPTX slides."""
        return self.bridge_manager.page_map.to_manifest()

    @staticmethod
    def rgb(hex6: str):
        return rgb(hex6)

    def studio_reveal(self, folder, title, **options):
        """Add a studio movie and a native title on its final pose, or one reduced-motion still."""
        from .studio_reveal import studio_reveal
        return studio_reveal(self, folder, title, **options)

    def kinetic_title(self, page, lines, **options):
        """Add an editable native title build on an otherwise untimed page."""
        from .kinetics import kinetic_title
        return kinetic_title(self, page, lines, **options)

    def sweep(self, page, shape, via, durations_ms, *, delay_ms=0, highlights=(), color="FF933C"):
        """Move from x positions in inches to the shape's final position."""
        from .kinetics import sweep
        return sweep(self, page, shape, via, durations_ms, delay_ms=delay_ms, highlights=highlights, color=color)

    def carry_across(self, pages, actor, durations_ms, *, settle_ms=650):
        """Join adjacent horizontal poses with matched velocities."""
        from .kinetics import carry_across
        return carry_across(self, pages, actor, durations_ms, settle_ms=settle_ms)

    def sync_replicas(self) -> list[dict[str, Any]]:
        """Sync bound or unambiguously migratable cross-slide replicas on this presentation."""
        from .replica_sync import sync_replicas as _sync_replicas

        return _sync_replicas(self.prs)

    def save(self, out_path: str | Path, allow_overwrite: bool = False, *, sync_replicas: bool | None = None) -> str:
        """Save `.pptx` safely, refusing to overwrite protected `source_pptx` unless explicitly allowed."""
        dest = Path(out_path).resolve()
        if self.source_pptx is not None and dest == self.source_pptx and not allow_overwrite:
            raise ProtectedInputError(
                f"Refusing to overwrite protected source presentation {self.source_pptx}. "
                "Specify a new output path or pass allow_overwrite=True."
            )
        if sync_replicas is None:
            sync_replicas = self.source_pptx is not None
        if sync_replicas:
            self.sync_replicas()
        dest.parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(str(dest))
        return str(dest)
