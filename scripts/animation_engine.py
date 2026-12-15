"""Motion Director & idempotent OOXML `<p:timing>` animation engine."""
from __future__ import annotations

import json
from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import Any

from lxml import etree
from pptx.oxml.ns import qn

from .exceptions import InvalidParameterError

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
EMU = 914400

AKP_EXT_URI = "{A9E4B17C-4D32-4C61-8A40-9F7A52C1B801}"
AKP_NS = "https://github.com/libird259/apple-keynote-ppt/ns/timing"


class MotionLevel(str, Enum):
    """6-tier motion intensity scale matched to slide cognitive load and narrative function."""

    STATIC_READ = "static_read"
    SUBTLE_ENTRANCE = "subtle_entrance"
    STANDARD_SWITCH = "standard_switch"
    SPATIAL_REFLOW = "spatial_reflow"
    FOCAL_REVEAL = "focal_reveal"
    HERO_LAUNCH = "hero_launch"


MOTION_PRESETS: dict[MotionLevel, dict[str, Any]] = {
    MotionLevel.STATIC_READ: {
        "morph_dur_ms": 650,
        "fade_dur_ms": 0,
        "move_dur_ms": 0,
        "glide_offset": 0.0,
        "stagger_ms": 0,
        "build_enabled": False,
    },
    MotionLevel.SUBTLE_ENTRANCE: {
        "morph_dur_ms": 780,
        "fade_dur_ms": 360,
        "move_dur_ms": 420,
        "glide_offset": 0.012,
        "stagger_ms": 55,
        "build_enabled": True,
    },
    MotionLevel.STANDARD_SWITCH: {
        "morph_dur_ms": 900,
        "fade_dur_ms": 460,
        "move_dur_ms": 560,
        "glide_offset": 0.020,
        "stagger_ms": 80,
        "build_enabled": True,
    },
    MotionLevel.SPATIAL_REFLOW: {
        "morph_dur_ms": 1050,
        "fade_dur_ms": 500,
        "move_dur_ms": 620,
        "glide_offset": 0.026,
        "stagger_ms": 95,
        "build_enabled": True,
    },
    MotionLevel.FOCAL_REVEAL: {
        "morph_dur_ms": 1120,
        "fade_dur_ms": 540,
        "move_dur_ms": 680,
        "glide_offset": 0.032,
        "stagger_ms": 110,
        "build_enabled": True,
    },
    MotionLevel.HERO_LAUNCH: {
        "morph_dur_ms": 1200,
        "fade_dur_ms": 580,
        "move_dur_ms": 740,
        "glide_offset": 0.036,
        "stagger_ms": 120,
        "build_enabled": True,
    },
}


@dataclass
class AnimationSpec:
    """Declarative specification for animating one shape or container group."""

    shape_ids: list[int]
    trigger: str = "auto"  # "auto" | "on_click"
    direction: str = "up"  # "up" | "down" | "left" | "right" | "none"
    delay_ms: int = 0
    fade_dur_ms: int = 500
    move_dur_ms: int = 620
    glide_offset: float = 0.026
    accel: int = 0
    decel: int = 100000
    preset_id: int = 10


@dataclass
class AnimationSequence:
    """Complete animation plan for one slide."""

    level: MotionLevel = MotionLevel.SPATIAL_REFLOW
    groups: list[AnimationSpec] = field(default_factory=list)
    reduced_motion: bool = False


class MotionDirector:
    """Determines appropriate MotionLevel & builds idempotent OOXML `<p:timing>` trees."""

    def __init__(
        self,
        reduced_motion: bool = False,
        default_level: MotionLevel = MotionLevel.SPATIAL_REFLOW,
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
        self.reduced_motion = reduced_motion
        self.default_level = default_level
        self.morph_container_prefixes = morph_container_prefixes

    def recommend_level(self, role: str, requested: MotionLevel | str | None = None) -> MotionLevel:
        """Select MotionLevel honoring reduced_motion and content legibility needs."""
        if self.reduced_motion:
            return MotionLevel.SUBTLE_ENTRANCE if requested != MotionLevel.STATIC_READ else MotionLevel.STATIC_READ

        if requested is not None:
            return requested if isinstance(requested, MotionLevel) else MotionLevel(str(requested).lower())

        mapping = {
            "technical_specification": MotionLevel.STATIC_READ,
            "data_visualization": MotionLevel.SUBTLE_ENTRANCE,
            "process_flow": MotionLevel.STANDARD_SWITCH,
            "timeline": MotionLevel.STANDARD_SWITCH,
            "product_comparison": MotionLevel.STANDARD_SWITCH,
            "before_after": MotionLevel.FOCAL_REVEAL,
            "bento_grid": MotionLevel.SPATIAL_REFLOW,
            "exploded_view": MotionLevel.HERO_LAUNCH,
            "hero_product": MotionLevel.HERO_LAUNCH,
            "device_showcase": MotionLevel.FOCAL_REVEAL,
            "giant_metric": MotionLevel.FOCAL_REVEAL,
            "closing_statement": MotionLevel.SUBTLE_ENTRANCE,
        }
        return mapping.get(role.lower().strip(), self.default_level)

    def group_shapes(self, slide, exclude_shape_ids: set[int] | None = None) -> list[list[Any]]:
        """Group non-`!!` slide shapes by spatial container containment or horizontal row."""
        exclude = exclude_shape_ids or set()
        shapes = [
            sh
            for sh in slide.shapes
            if not sh.name.startswith("!!") and sh.shape_id not in exclude
        ]
        if not shapes:
            return []

        def geo(sh) -> tuple[float, float, float, float]:
            return (sh.left / EMU, sh.top / EMU, sh.width / EMU, sh.height / EMU)

        conts = [sh for sh in shapes if sh.shape_type == 1 and geo(sh)[2] >= 1.2 and geo(sh)[3] >= 0.55]
        morph_cards = [
            sh
            for sh in slide.shapes
            if sh.name.startswith(self.morph_container_prefixes) or "::frame" in sh.name or "::glass" in sh.name
        ]
        all_conts = conts + morph_cards

        owner: dict[int, Any] = {}
        for sh in shapes:
            x, y, w, h = geo(sh)
            cx, cy = x + w * 0.5, y + h * 0.5
            best = None
            for c in all_conts:
                if c is sh:
                    continue
                X, Y, W, Hh = geo(c)
                if X <= cx <= X + W and Y <= cy <= Y + Hh and W * Hh > w * h:
                    if best is None or W * Hh < geo(best)[2] * geo(best)[3]:
                        best = c
            owner[sh.shape_id] = best

        def root(sh):
            cur = sh
            seen: set[int] = set()
            while owner.get(cur.shape_id) is not None and cur.shape_id not in seen:
                seen.add(cur.shape_id)
                cur = owner[cur.shape_id]
            return cur

        groups: dict[tuple[Any, ...], list[Any]] = {}
        for sh in shapes:
            r = root(sh)
            key = ("c", r.shape_id) if (r is not sh or r in all_conts) else ("row", round(geo(sh)[1] / 0.32))
            groups.setdefault(key, []).append(sh)

        ordered = [
            members
            for _, members in sorted(
                groups.items(),
                key=lambda kv: (
                    round(min(geo(m)[1] for m in kv[1]) / 0.45),
                    min(geo(m)[0] for m in kv[1]),
                ),
            )
        ]
        def is_line(g):
            return all(m.shape_type == 9 for m in g)
        return [g for g in ordered if not is_line(g)] + [g for g in ordered if is_line(g)]

    # ------------------------------------------------------------------
    # Idempotent `<p:timing>` management + manifest in `<p:extLst>`
    # ------------------------------------------------------------------

    @staticmethod
    def _max_ctn_id(timing_el: etree._Element | None) -> int:
        if timing_el is None:
            return 0
        max_id = 0
        for ctn in timing_el.findall(f".//{{{P_NS}}}cTn"):
            try:
                max_id = max(max_id, int(ctn.get("id", "0")))
            except ValueError:
                pass
        return max_id

    @staticmethod
    def _existing_animated_spids(timing_el: etree._Element | None) -> set[int]:
        if timing_el is None:
            return set()
        spids: set[int] = set()
        for sp in timing_el.findall(f".//{{{P_NS}}}spTgt"):
            raw = sp.get("spid")
            if raw and raw.isdigit():
                spids.add(int(raw))
        return spids

    @staticmethod
    def _get_manifest_ext(sld: etree._Element) -> etree._Element | None:
        ext_lst = sld.find(qn("p:extLst"))
        if ext_lst is None:
            return None
        for ext in ext_lst.findall(qn("p:ext")):
            if ext.get("uri") == AKP_EXT_URI:
                return ext
        return None

    @staticmethod
    def _read_generated_ctn_ids(sld: etree._Element) -> set[int]:
        ext = MotionDirector._get_manifest_ext(sld)
        if ext is None:
            return set()
        node = ext.find(f"{{{AKP_NS}}}animManifest")
        if node is None:
            return set()
        raw = node.get("ctnIds", "")
        return {int(x) for x in raw.split(",") if x.strip().isdigit()}

    @staticmethod
    def _write_generated_ctn_ids(sld: etree._Element, ctn_ids: list[int]) -> None:
        ext_lst = sld.find(qn("p:extLst"))
        if ext_lst is None:
            ext_lst = etree.SubElement(sld, qn("p:extLst"))
        for ext in list(ext_lst.findall(qn("p:ext"))):
            if ext.get("uri") == AKP_EXT_URI:
                ext_lst.remove(ext)
        if not ctn_ids:
            if len(ext_lst) == 0:
                sld.remove(ext_lst)
            return
        ext = etree.SubElement(ext_lst, qn("p:ext"))
        ext.set("uri", AKP_EXT_URI)
        manifest = etree.SubElement(ext, f"{{{AKP_NS}}}animManifest")
        manifest.set("ctnIds", ",".join(str(i) for i in sorted(set(ctn_ids))))

    @staticmethod
    def _insert_timing_in_schema_order(sld: etree._Element, timing_el: etree._Element) -> None:
        ext = sld.find(qn("p:extLst"))
        if ext is not None:
            ext.addprevious(timing_el)
        else:
            sld.append(timing_el)

    @staticmethod
    def _build_effect_par(spec: AnimationSpec, spid: int, cid: int, first_in_seq: bool) -> tuple[etree._Element, list[int]]:
        if spec.trigger == "on_click":
            nt = "clickEffect"
        else:
            nt = "afterEffect" if first_in_seq else "withEffect"

        par = etree.Element(f"{{{P_NS}}}par")
        ctn = etree.SubElement(
            par,
            f"{{{P_NS}}}cTn",
            id=str(cid),
            presetID=str(spec.preset_id),
            presetClass="entr",
            presetSubtype="0",
            fill="hold",
            nodeType=nt,
        )
        st = etree.SubElement(ctn, f"{{{P_NS}}}stCondLst")
        etree.SubElement(st, f"{{{P_NS}}}cond", delay=str(max(0, int(spec.delay_ms))))
        ch = etree.SubElement(ctn, f"{{{P_NS}}}childTnLst")

        # 1. Visibility set
        set_el = etree.SubElement(ch, f"{{{P_NS}}}set")
        bh1 = etree.SubElement(set_el, f"{{{P_NS}}}cBhvr")
        ctn1 = etree.SubElement(bh1, f"{{{P_NS}}}cTn", id=str(cid + 1), dur="1", fill="hold")
        st1 = etree.SubElement(ctn1, f"{{{P_NS}}}stCondLst")
        etree.SubElement(st1, f"{{{P_NS}}}cond", delay="0")
        tgt1 = etree.SubElement(bh1, f"{{{P_NS}}}tgtEl")
        etree.SubElement(tgt1, f"{{{P_NS}}}spTgt", spid=str(spid))
        an1 = etree.SubElement(bh1, f"{{{P_NS}}}attrNameLst")
        etree.SubElement(an1, f"{{{P_NS}}}attrName").text = "style.visibility"
        to_el = etree.SubElement(set_el, f"{{{P_NS}}}to")
        etree.SubElement(to_el, f"{{{P_NS}}}strVal", val="visible")

        used_ids = [cid, cid + 1]
        next_cid = cid + 2

        # 2. Fade entrance
        if spec.fade_dur_ms > 0:
            eff = etree.SubElement(ch, f"{{{P_NS}}}animEffect", transition="in", filter="fade")
            bh2 = etree.SubElement(eff, f"{{{P_NS}}}cBhvr")
            etree.SubElement(bh2, f"{{{P_NS}}}cTn", id=str(next_cid), dur=str(int(spec.fade_dur_ms)))
            tgt2 = etree.SubElement(bh2, f"{{{P_NS}}}tgtEl")
            etree.SubElement(tgt2, f"{{{P_NS}}}spTgt", spid=str(spid))
            used_ids.append(next_cid)
            next_cid += 1

        # 3. Micro-glide translation (suppressed if direction == "none" or offset <= 0)
        if spec.direction != "none" and spec.glide_offset > 0 and spec.move_dur_ms > 0:
            attr = "ppt_y" if spec.direction in ("up", "down") else "ppt_x"
            sign = "+" if spec.direction in ("up", "left") else "-"
            anim = etree.SubElement(ch, f"{{{P_NS}}}anim", calcmode="lin", valueType="num")
            bh3 = etree.SubElement(anim, f"{{{P_NS}}}cBhvr", additive="base")
            ctn3_attrs = {
                "id": str(next_cid),
                "dur": str(int(spec.move_dur_ms)),
                "fill": "hold",
            }
            if spec.accel > 0:
                ctn3_attrs["accel"] = str(int(spec.accel))
            if spec.decel > 0:
                ctn3_attrs["decel"] = str(int(spec.decel))
            etree.SubElement(bh3, f"{{{P_NS}}}cTn", **ctn3_attrs)
            tgt3 = etree.SubElement(bh3, f"{{{P_NS}}}tgtEl")
            etree.SubElement(tgt3, f"{{{P_NS}}}spTgt", spid=str(spid))
            an3 = etree.SubElement(bh3, f"{{{P_NS}}}attrNameLst")
            etree.SubElement(an3, f"{{{P_NS}}}attrName").text = attr
            tav_lst = etree.SubElement(anim, f"{{{P_NS}}}tavLst")
            t0 = etree.SubElement(tav_lst, f"{{{P_NS}}}tav", tm="0")
            v0 = etree.SubElement(t0, f"{{{P_NS}}}val")
            etree.SubElement(v0, f"{{{P_NS}}}strVal", val=f"#{attr}{sign}{spec.glide_offset:.3f}")
            t1 = etree.SubElement(tav_lst, f"{{{P_NS}}}tav", tm="100000")
            v1 = etree.SubElement(t1, f"{{{P_NS}}}val")
            etree.SubElement(v1, f"{{{P_NS}}}strVal", val=f"#{attr}")
            used_ids.append(next_cid)

        return par, used_ids

    def clear_generated_animations(self, slide) -> int:
        """Remove ONLY animations previously created by apple-keynote-ppt, preserving user animations."""
        sld = slide._element
        gen_ids = self._read_generated_ctn_ids(sld)
        timings = sld.findall(qn("p:timing"))
        if not timings:
            self._write_generated_ctn_ids(sld, [])
            return 0

        if not gen_ids:
            return 0

        removed = 0
        for t in timings:
            for par in list(t.findall(f".//{{{P_NS}}}par")):
                ctn = par.find(f"{{{P_NS}}}cTn")
                if ctn is not None and ctn.get("id", "").isdigit() and int(ctn.get("id", "0")) in gen_ids:
                    parent = par.getparent()
                    if parent is not None:
                        parent.remove(par)
                        removed += 1
            # Clean up empty timing wrapper if mainSeq is now empty or missing
            main_seq = t.find(f".//{{{P_NS}}}cTn[@nodeType='mainSeq']")
            if main_seq is None:
                sld.remove(t)
            else:
                ch = main_seq.find(f"{{{P_NS}}}childTnLst")
                if ch is None or len(ch) == 0:
                    sld.remove(t)
        self._write_generated_ctn_ids(sld, [])
        return removed

    def apply_builds(
        self,
        slide,
        level: MotionLevel | str | None = None,
        start: int = 40,
        total: int = 780,
        max_step: int = 115,
        fade_dur: int | None = None,
        move_dur: int | None = None,
        direction: str = "up",
        trigger: str = "auto",
        mode: str = "replace",
        custom_specs: list[AnimationSpec] | None = None,
    ) -> int:
        """Idempotently inject post-Morph entrance builds onto a slide.

        Args:
            slide: Target python-pptx Slide.
            level: Optional MotionLevel override.
            start: Initial delay in milliseconds.
            total: Total stagger window in milliseconds.
            max_step: Maximum stagger interval per group in ms.
            fade_dur: Fade duration override in ms.
            move_dur: Glide duration override in ms.
            direction: Micro-glide direction (`up`, `down`, `left`, `right`, `none`).
            trigger: `auto` or `on_click`.
            mode: `replace` (replaces tool-generated builds cleanly), `merge` (appends to existing user
                  animations without touching them), or `preserve` (does nothing if `<p:timing>` exists).
            custom_specs: Optional explicit list of AnimationSpec objects.
        Returns:
            Number of shape animation groups written.
        """
        if mode not in ("replace", "merge", "preserve"):
            raise InvalidParameterError(f"mode must be 'replace', 'merge', or 'preserve', got {mode!r}")
        if trigger not in ("auto", "on_click"):
            raise InvalidParameterError(f"trigger must be 'auto' or 'on_click', got {trigger!r}")
        if direction not in ("up", "down", "left", "right", "none"):
            raise InvalidParameterError(f"Invalid direction {direction!r}")

        sld = slide._element
        existing_timings = sld.findall(qn("p:timing"))
        if existing_timings and mode == "preserve":
            return 0

        resolved_level = self.recommend_level("default", level)
        preset = MOTION_PRESETS[resolved_level]
        if not preset["build_enabled"] and custom_specs is None:
            if mode == "replace":
                self.clear_generated_animations(slide)
            return 0

        if mode == "replace":
            # If user had pre-existing non-tool timing, remove our generated nodes first;
            # if there is no remaining timing (the normal case for fresh decks), rebuild cleanly.
            self.clear_generated_animations(slide)
            existing_timings = sld.findall(qn("p:timing"))
            if existing_timings:
                # User had pre-existing custom animations -> switch to safe merge so we never wipe user's animations!
                mode = "merge"

        eff_fade = preset["fade_dur_ms"] if fade_dur is None else fade_dur
        eff_move = 0 if self.reduced_motion else (preset["move_dur_ms"] if move_dur is None else move_dur)
        eff_offset = 0.0 if self.reduced_motion else preset["glide_offset"]
        eff_dir = "none" if self.reduced_motion else direction

        already_animated = self._existing_animated_spids(existing_timings[0]) if (mode == "merge" and existing_timings) else set()

        if custom_specs is not None:
            specs = [
                AnimationSpec(
                    shape_ids=[sid for sid in sp.shape_ids if sid not in already_animated],
                    trigger=sp.trigger,
                    direction="none" if self.reduced_motion else sp.direction,
                    delay_ms=sp.delay_ms,
                    fade_dur_ms=sp.fade_dur_ms,
                    move_dur_ms=0 if self.reduced_motion else sp.move_dur_ms,
                    glide_offset=0.0 if self.reduced_motion else sp.glide_offset,
                    accel=sp.accel,
                    decel=sp.decel,
                    preset_id=sp.preset_id,
                )
                for sp in custom_specs
            ]
            specs = [sp for sp in specs if sp.shape_ids]
        else:
            groups = self.group_shapes(slide, exclude_shape_ids=already_animated)
            if not groups:
                return 0
            step = min(max_step, total // max(1, len(groups)))
            specs = [
                AnimationSpec(
                    shape_ids=[m.shape_id for m in g],
                    trigger=trigger,
                    direction=eff_dir,
                    delay_ms=start + gi * step,
                    fade_dur_ms=eff_fade,
                    move_dur_ms=eff_move,
                    glide_offset=eff_offset,
                )
                for gi, g in enumerate(groups)
            ]

        if not specs:
            return 0

        if mode == "merge" and existing_timings:
            timing_el = existing_timings[0]
            cid = max(10, self._max_ctn_id(timing_el) + 1)
            main_seq_ctn = timing_el.find(f".//{{{P_NS}}}cTn[@nodeType='mainSeq']")
            if main_seq_ctn is None:
                # Fallback: replace invalid empty timing
                sld.remove(timing_el)
                mode = "replace"
            else:
                seq_ch = main_seq_ctn.find(f"{{{P_NS}}}childTnLst")
                if seq_ch is None:
                    seq_ch = etree.SubElement(main_seq_ctn, f"{{{P_NS}}}childTnLst")
                outer_par = etree.SubElement(seq_ch, f"{{{P_NS}}}par")
                outer_ctn = etree.SubElement(outer_par, f"{{{P_NS}}}cTn", id=str(cid), fill="hold")
                outer_st = etree.SubElement(outer_ctn, f"{{{P_NS}}}stCondLst")
                etree.SubElement(outer_st, f"{{{P_NS}}}cond", delay="indefinite")
                c1 = etree.SubElement(outer_st, f"{{{P_NS}}}cond", evt="onBegin", delay="0")
                etree.SubElement(c1, f"{{{P_NS}}}tn", val=main_seq_ctn.get("id", "2"))
                outer_ch = etree.SubElement(outer_ctn, f"{{{P_NS}}}childTnLst")

                inner_par = etree.SubElement(outer_ch, f"{{{P_NS}}}par")
                inner_ctn = etree.SubElement(inner_par, f"{{{P_NS}}}cTn", id=str(cid + 1), fill="hold")
                inner_st = etree.SubElement(inner_ctn, f"{{{P_NS}}}stCondLst")
                etree.SubElement(inner_st, f"{{{P_NS}}}cond", delay="0")
                inner_ch = etree.SubElement(inner_ctn, f"{{{P_NS}}}childTnLst")

                generated_ids = list(self._read_generated_ctn_ids(sld)) + [cid, cid + 1]
                cid += 2
                first = True
                for sp in specs:
                    for spid in sp.shape_ids:
                        par_el, used = self._build_effect_par(sp, spid, cid, first_in_seq=first)
                        inner_ch.append(par_el)
                        generated_ids.extend(used)
                        cid = max(used) + 1
                        first = False
                self._write_generated_ctn_ids(sld, generated_ids)
                return len(specs)

        # Fresh replace timing tree
        timing_el = etree.Element(f"{{{P_NS}}}timing")
        tn_lst = etree.SubElement(timing_el, f"{{{P_NS}}}tnLst")
        root_par = etree.SubElement(tn_lst, f"{{{P_NS}}}par")
        root_ctn = etree.SubElement(
            root_par, f"{{{P_NS}}}cTn", id="1", dur="indefinite", restart="never", nodeType="tmRoot"
        )
        root_ch = etree.SubElement(root_ctn, f"{{{P_NS}}}childTnLst")
        seq = etree.SubElement(root_ch, f"{{{P_NS}}}seq", concurrent="1", nextAc="seek")
        seq_ctn = etree.SubElement(seq, f"{{{P_NS}}}cTn", id="2", dur="indefinite", nodeType="mainSeq")
        seq_ch = etree.SubElement(seq_ctn, f"{{{P_NS}}}childTnLst")

        outer_par = etree.SubElement(seq_ch, f"{{{P_NS}}}par")
        outer_ctn = etree.SubElement(outer_par, f"{{{P_NS}}}cTn", id="3", fill="hold")
        outer_st = etree.SubElement(outer_ctn, f"{{{P_NS}}}stCondLst")
        etree.SubElement(outer_st, f"{{{P_NS}}}cond", delay="indefinite")
        c1 = etree.SubElement(outer_st, f"{{{P_NS}}}cond", evt="onBegin", delay="0")
        etree.SubElement(c1, f"{{{P_NS}}}tn", val="2")
        outer_ch = etree.SubElement(outer_ctn, f"{{{P_NS}}}childTnLst")

        inner_par = etree.SubElement(outer_ch, f"{{{P_NS}}}par")
        inner_ctn = etree.SubElement(inner_par, f"{{{P_NS}}}cTn", id="4", fill="hold")
        inner_st = etree.SubElement(inner_ctn, f"{{{P_NS}}}stCondLst")
        etree.SubElement(inner_st, f"{{{P_NS}}}cond", delay="0")
        inner_ch = etree.SubElement(inner_ctn, f"{{{P_NS}}}childTnLst")

        prev_lst = etree.SubElement(seq, f"{{{P_NS}}}prevCondLst")
        pc = etree.SubElement(prev_lst, f"{{{P_NS}}}cond", evt="onPrev", delay="0")
        etree.SubElement(etree.SubElement(pc, f"{{{P_NS}}}tgtEl"), f"{{{P_NS}}}sldTgt")
        next_lst = etree.SubElement(seq, f"{{{P_NS}}}nextCondLst")
        nc = etree.SubElement(next_lst, f"{{{P_NS}}}cond", evt="onNext", delay="0")
        etree.SubElement(etree.SubElement(nc, f"{{{P_NS}}}tgtEl"), f"{{{P_NS}}}sldTgt")

        cid = 5
        generated_ids = [3, 4]
        first = True
        for sp in specs:
            for spid in sp.shape_ids:
                par_el, used = self._build_effect_par(sp, spid, cid, first_in_seq=first)
                inner_ch.append(par_el)
                generated_ids.extend(used)
                cid = max(used) + 1
                first = False

        self._insert_timing_in_schema_order(sld, timing_el)
        self._write_generated_ctn_ids(sld, generated_ids)
        return len(specs)


def save_motion_presets_json(out_path: str | Path) -> Path:
    p = Path(out_path)
    p.parent.mkdir(parents=True, exist_ok=True)
    payload = {lvl.value: cfg for lvl, cfg in MOTION_PRESETS.items()}
    p.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    return p
