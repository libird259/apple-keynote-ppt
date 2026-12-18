"""5-Stage Motion Timeline & real OOXML easing generator for apple-keynote-ppt v3.3.0."""
from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from typing import Any

from lxml import etree
from pptx.oxml.ns import qn

from .animation_engine import AKP_EXT_URI, AKP_NS, P_NS, MotionDirector
from .exceptions import InvalidParameterError


class TimelineStage(str, Enum):
    """Five-stage semantic animation choreography cadence."""

    ATTENTION_CUE = "attention_cue"  # Stage 1: Subtle scale/emphasis on active subject
    SUBJECT_MOTION = "subject_motion"  # Stage 2: Morph movement / re-framing
    STRUCTURAL_REVEAL = "structural_reveal"  # Stage 3: Secondary containers / cards emerge
    CONTENT_ENTRANCE = "content_entrance"  # Stage 4: Headings, copy, metrics, connectors
    VISUAL_SETTLE = "visual_settle"  # Stage 5: Hold & reading budget


class TimingRelation(str, Enum):
    """Supported execution timing relations."""

    WITH_PREVIOUS = "with_previous"
    AFTER_PREVIOUS = "after_previous"
    PARALLEL = "parallel"
    SEQUENTIAL = "sequential"
    STAGGER = "stagger"
    CASCADE = "cascade"
    DELAYED_START = "delayed_start"
    SYNCHRONIZED_FINISH = "synchronized_finish"


class EasingCurve(str, Enum):
    """Supported physical motion curves (honestly mapped to real OOXML or Bridge Slides)."""

    EASE_IN = "ease_in"
    EASE_OUT = "ease_out"
    EASE_IN_OUT = "ease_in_out"
    DECELERATED_GLIDE = "decelerated_glide"
    SUBTLE_OVERSHOOT = "subtle_overshoot"
    STAGGERED_CASCADE = "staggered_cascade"
    SPRING = "spring"
    MINIMUM_JERK = "minimum_jerk"
    MOMENTUM_CONTINUITY = "momentum_continuity"
    LINEAR = "linear"


EASING_PARAMS: dict[EasingCurve, dict[str, Any]] = {
    EasingCurve.EASE_IN: {"accel": 85000, "decel": 0, "overshoot": 0.0, "ooxml_native": True},
    EasingCurve.EASE_OUT: {"accel": 0, "decel": 95000, "overshoot": 0.0, "ooxml_native": True},
    EasingCurve.EASE_IN_OUT: {"accel": 50000, "decel": 50000, "overshoot": 0.0, "ooxml_native": True},
    EasingCurve.DECELERATED_GLIDE: {"accel": 0, "decel": 100000, "overshoot": 0.0, "ooxml_native": True},
    EasingCurve.SUBTLE_OVERSHOOT: {"accel": 10000, "decel": 90000, "overshoot": 0.16, "ooxml_native": True},
    EasingCurve.STAGGERED_CASCADE: {"accel": 0, "decel": 100000, "overshoot": 0.0, "ooxml_native": True},
    EasingCurve.MOMENTUM_CONTINUITY: {"accel": 30000, "decel": 70000, "overshoot": 0.0, "ooxml_native": True},
    EasingCurve.SPRING: {"accel": 0, "decel": 0, "overshoot": 0.0, "ooxml_native": True},
    EasingCurve.MINIMUM_JERK: {"accel": 0, "decel": 0, "overshoot": 0.0, "ooxml_native": True},
    EasingCurve.LINEAR: {"accel": 0, "decel": 0, "overshoot": 0.0, "ooxml_native": True},
}


@dataclass
class TimelineAction:
    """Single real-OOXML animation action assigned to a slide shape."""

    shape_id: int
    stage: TimelineStage = TimelineStage.CONTENT_ENTRANCE
    relation: TimingRelation = TimingRelation.STAGGER
    duration: int = 520
    delay: int = 0
    stagger_interval: int = 85
    acceleration: int | None = None
    deceleration: int | None = None
    direction: str = "up"  # up | down | left | right | none
    distance: float = 0.026
    easing: EasingCurve = EasingCurve.DECELERATED_GLIDE
    trigger: str = "auto"  # auto | on_click
    scale_cue: float | None = None  # Optional subtle emphasis pulse e.g. 1.04 -> 1.0

    travel: tuple[tuple[float, float], ...] = ()

    fill_to: str | None = None

    def __post_init__(self):
        if self.fill_to is not None:
            import re
            if self.travel or not re.fullmatch("[0-9A-Fa-f]{6}", self.fill_to):
                raise ValueError("A fill animation needs a six-digit RGB target and no travel")
        if self.travel:
            import math
            times = [round(t * 100000) for t, _ in self.travel]
            if (times[0] != 0 or times[-1] != 100000 or self.travel[-1][1] != 0
                    or any(b <= a for a, b in zip(times, times[1:]))
                    or any(not math.isfinite(d) for _, d in self.travel)):
                raise ValueError("Travel needs increasing times 0..1 and a final zero offset")

    def resolved_accel_decel(self) -> tuple[int, int]:
        preset = EASING_PARAMS[self.easing]
        acc = preset["accel"] if self.acceleration is None else max(0, min(100000, int(self.acceleration)))
        dec = preset["decel"] if self.deceleration is None else max(0, min(100000, int(self.deceleration)))
        return acc, dec


@dataclass
class MotionTimeline:
    """Complete multi-stage timeline compiled into real playable PowerPoint `<p:timing>` XML."""

    slide_index: int
    actions: list[TimelineAction] = field(default_factory=list)
    settle_hold_ms: int = 1800

    def add_action(self, action: TimelineAction) -> None:
        if action.duration < 0 or action.delay < 0:
            raise InvalidParameterError("Action duration and delay must be non-negative")
        self.actions.append(action)

    def resolve_schedule(self) -> list[tuple[TimelineAction, int, str]]:
        """Resolve `(action, computed_delay_ms, ooxml_node_type)` honoring TimingRelation semantics."""
        if not self.actions:
            return []

        # First compute raw start times
        raw: list[tuple[TimelineAction, int, str]] = []
        cursor_end = 0
        last_start = 0

        # Precompute max finish for synchronized_finish group
        sync_group = [a for a in self.actions if a.relation == TimingRelation.SYNCHRONIZED_FINISH]
        max_sync_dur = max((a.delay + a.duration for a in sync_group), default=0)

        for idx, act in enumerate(self.actions):
            if act.trigger == "on_click":
                nt = "clickEffect"
            elif idx == 0:
                nt = "afterEffect"
            else:
                nt = "withEffect"

            rel = act.relation
            if rel in (TimingRelation.WITH_PREVIOUS, TimingRelation.PARALLEL):
                st = last_start + act.delay
            elif rel in (TimingRelation.AFTER_PREVIOUS, TimingRelation.SEQUENTIAL):
                st = cursor_end + act.delay
            elif rel in (TimingRelation.STAGGER, TimingRelation.CASCADE):
                st = last_start + act.stagger_interval + act.delay
            elif rel == TimingRelation.DELAYED_START:
                st = max(last_start + 120, act.delay)
            elif rel == TimingRelation.SYNCHRONIZED_FINISH:
                st = max(0, max_sync_dur - act.duration)
            else:
                st = act.delay

            raw.append((act, st, nt))
            last_start = st
            cursor_end = max(cursor_end, st + act.duration)
        return raw

    def total_duration_ms(self) -> int:
        sched = self.resolve_schedule()
        if not sched:
            return 0
        return max(st + a.duration for a, st, _ in sched)

    def apply_to_slide(self, slide, *, reduced_motion: bool = False, mode: str = "replace") -> int:
        """Write the multi-stage timeline directly into slide `<p:timing>` OOXML."""
        if not self.actions:
            return 0
        sld = slide._element
        if mode == "replace":
            MotionDirector().clear_generated_animations(slide)
        elif mode == "preserve" and sld.findall(qn("p:timing")):
            return 0

        sched = self.resolve_schedule()
        timing_el = etree.Element(f"{{{P_NS}}}timing")
        tn_lst = etree.SubElement(timing_el, f"{{{P_NS}}}tnLst")
        root_par = etree.SubElement(tn_lst, f"{{{P_NS}}}par")
        root_ctn = etree.SubElement(root_par, f"{{{P_NS}}}cTn", id="1", dur="indefinite", restart="never", nodeType="tmRoot")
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
        for act, delay_ms, nt in sched:
            eff_dur = min(350, act.duration) if reduced_motion else act.duration
            eff_dist = 0.0 if reduced_motion else act.distance
            eff_dir = "none" if reduced_motion else act.direction
            acc, dec = act.resolved_accel_decel()
            overshoot = 0.0 if reduced_motion else EASING_PARAMS[act.easing]["overshoot"]

            par = etree.SubElement(inner_ch, f"{{{P_NS}}}par")
            ctn = etree.SubElement(
                par,
                f"{{{P_NS}}}cTn",
                id=str(cid),
                presetID="1" if act.fill_to else "10",
                presetClass="emph" if act.fill_to else ("path" if act.travel else "entr"),
                presetSubtype="0",
                fill="hold",
                nodeType=nt,
            )
            generated_ids.append(cid)
            cid += 1
            st = etree.SubElement(ctn, f"{{{P_NS}}}stCondLst")
            etree.SubElement(st, f"{{{P_NS}}}cond", delay=str(max(0, int(delay_ms))))
            ch = etree.SubElement(ctn, f"{{{P_NS}}}childTnLst")

            if act.fill_to:
                color = etree.SubElement(ch, qn("p:animClr"), clrSpc="rgb", dir="cw")
                behavior = etree.SubElement(color, qn("p:cBhvr"))
                etree.SubElement(behavior, qn("p:cTn"), id=str(cid), dur=str(max(1, eff_dur)), fill="hold")
                generated_ids.append(cid)
                cid += 1
                etree.SubElement(etree.SubElement(behavior, qn("p:tgtEl")), qn("p:spTgt"), spid=str(act.shape_id))
                etree.SubElement(etree.SubElement(behavior, qn("p:attrNameLst")), qn("p:attrName")).text = "fillcolor"
                etree.SubElement(etree.SubElement(color, qn("p:to")), qn("a:srgbClr"), val=act.fill_to.upper())
                continue

            # 1. Visibility set
            set_el = etree.SubElement(ch, f"{{{P_NS}}}set")
            bh1 = etree.SubElement(set_el, f"{{{P_NS}}}cBhvr")
            ctn1 = etree.SubElement(bh1, f"{{{P_NS}}}cTn", id=str(cid), dur="1", fill="hold")
            generated_ids.append(cid)
            cid += 1
            etree.SubElement(etree.SubElement(ctn1, f"{{{P_NS}}}stCondLst"), f"{{{P_NS}}}cond", delay="0")
            etree.SubElement(etree.SubElement(bh1, f"{{{P_NS}}}tgtEl"), f"{{{P_NS}}}spTgt", spid=str(act.shape_id))
            etree.SubElement(etree.SubElement(bh1, f"{{{P_NS}}}attrNameLst"), f"{{{P_NS}}}attrName").text = "style.visibility"
            etree.SubElement(etree.SubElement(set_el, f"{{{P_NS}}}to"), f"{{{P_NS}}}strVal", val="visible")

            # 2. Fade in
            if eff_dur > 0 and not act.travel:
                eff = etree.SubElement(ch, f"{{{P_NS}}}animEffect", transition="in", filter="fade")
                bh2 = etree.SubElement(eff, f"{{{P_NS}}}cBhvr")
                etree.SubElement(bh2, f"{{{P_NS}}}cTn", id=str(cid), dur=str(max(120, int(eff_dur * 0.8))))
                generated_ids.append(cid)
                cid += 1
                etree.SubElement(etree.SubElement(bh2, f"{{{P_NS}}}tgtEl"), f"{{{P_NS}}}spTgt", spid=str(act.shape_id))

            # 3. Directional translation with physical easing (plus 3-keyframe subtle overshoot!)
            if eff_dir != "none" and eff_dist > 0 and eff_dur > 0:
                attr = "ppt_y" if eff_dir in ("up", "down") else "ppt_x"
                sign = "+" if eff_dir in ("up", "left") else "-"
                opp_sign = "-" if sign == "+" else "+"
                anim = etree.SubElement(ch, f"{{{P_NS}}}anim", calcmode="lin", valueType="num")
                bh3 = etree.SubElement(anim, f"{{{P_NS}}}cBhvr", additive="base")
                ctn3_attrs = {"id": str(cid), "dur": str(int(eff_dur)), "fill": "hold"}
                if acc > 0:
                    ctn3_attrs["accel"] = str(acc)
                if dec > 0:
                    ctn3_attrs["decel"] = str(dec)
                etree.SubElement(bh3, f"{{{P_NS}}}cTn", **ctn3_attrs)
                generated_ids.append(cid)
                cid += 1
                etree.SubElement(etree.SubElement(bh3, f"{{{P_NS}}}tgtEl"), f"{{{P_NS}}}spTgt", spid=str(act.shape_id))
                etree.SubElement(etree.SubElement(bh3, f"{{{P_NS}}}attrNameLst"), f"{{{P_NS}}}attrName").text = attr
                tav_lst = etree.SubElement(anim, f"{{{P_NS}}}tavLst")
                if act.travel or act.easing in (EasingCurve.SPRING, EasingCurve.MINIMUM_JERK):
                    from .kinetics import progress_keys
                    keys = act.travel or tuple(
                        (t, (1 - value) * eff_dist * (1 if sign == "+" else -1))
                        for t, value in progress_keys(act.easing)
                    )
                    for t, offset in keys:
                        key = etree.SubElement(tav_lst, f"{{{P_NS}}}tav", tm=str(round(t * 100000)))
                        expr = f"#{attr}{offset:+.7f}" if abs(offset) > 1e-8 else f"#{attr}"
                        etree.SubElement(etree.SubElement(key, f"{{{P_NS}}}val"), f"{{{P_NS}}}strVal", val=expr)
                else:
                    t0 = etree.SubElement(tav_lst, f"{{{P_NS}}}tav", tm="0")
                    etree.SubElement(etree.SubElement(t0, f"{{{P_NS}}}val"), f"{{{P_NS}}}strVal", val=f"#{attr}{sign}{eff_dist:.4f}")
                    if overshoot > 0:
                        over_amt = eff_dist * overshoot
                        t_over = etree.SubElement(tav_lst, f"{{{P_NS}}}tav", tm="76000")
                        etree.SubElement(etree.SubElement(t_over, f"{{{P_NS}}}val"), f"{{{P_NS}}}strVal", val=f"#{attr}{opp_sign}{over_amt:.4f}")
                    t1 = etree.SubElement(tav_lst, f"{{{P_NS}}}tav", tm="100000")
                    etree.SubElement(etree.SubElement(t1, f"{{{P_NS}}}val"), f"{{{P_NS}}}strVal", val=f"#{attr}")

            # 4. Optional Stage-1 attention scale cue (e.g., 0.98x -> 1.00x or 1.04x -> 1.00x settle)
            if act.scale_cue and not reduced_motion and abs(act.scale_cue - 1.0) > 1e-3:
                sc = etree.SubElement(ch, f"{{{P_NS}}}animScale")
                bh4 = etree.SubElement(sc, f"{{{P_NS}}}cBhvr")
                etree.SubElement(bh4, f"{{{P_NS}}}cTn", id=str(cid), dur=str(max(180, int(eff_dur * 0.65))), decel="100000", fill="hold")
                generated_ids.append(cid)
                cid += 1
                etree.SubElement(etree.SubElement(bh4, f"{{{P_NS}}}tgtEl"), f"{{{P_NS}}}spTgt", spid=str(act.shape_id))
                pct = int(round(act.scale_cue * 100000))
                etree.SubElement(sc, f"{{{P_NS}}}from", x=str(pct), y=str(pct))
                etree.SubElement(sc, f"{{{P_NS}}}to", x="100000", y="100000")

        # Insert in ECMA-376 order and write manifest extLst
        ext = sld.find(qn("p:extLst"))
        if ext is not None:
            ext.addprevious(timing_el)
        else:
            sld.append(timing_el)

        ext_lst = sld.find(qn("p:extLst"))
        if ext_lst is None:
            ext_lst = etree.SubElement(sld, qn("p:extLst"))
        for ex in list(ext_lst.findall(qn("p:ext"))):
            if ex.get("uri") == AKP_EXT_URI:
                ext_lst.remove(ex)
        ex = etree.SubElement(ext_lst, qn("p:ext"))
        ex.set("uri", AKP_EXT_URI)
        manifest = etree.SubElement(ex, f"{{{AKP_NS}}}animManifest")
        manifest.set("ctnIds", ",".join(str(i) for i in generated_ids))
        return len(sched)

    def to_dict(self) -> dict[str, Any]:
        return {
            "slide_index": self.slide_index,
            "total_duration_ms": self.total_duration_ms(),
            "settle_hold_ms": self.settle_hold_ms,
            "actions": [
                {
                    "shape_id": act.shape_id,
                    "stage": act.stage.value,
                    "relation": act.relation.value,
                    "computed_delay_ms": delay_ms,
                    "duration_ms": act.duration,
                    "easing": act.easing.value,
                    "trigger": act.trigger,
                }
                for act, delay_ms, _ in self.resolve_schedule()
            ],
        }
