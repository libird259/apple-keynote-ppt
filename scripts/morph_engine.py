"""Namespace-aware OOXML Morph engine, cross-slide SceneGraph, and smart text matcher."""
from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from typing import Any

from lxml import etree
from pptx.oxml.ns import qn

from .exceptions import InvalidParameterError

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
P159_NS = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

AKP_DECK_EXT_URI = "{B4F2C91E-8A0D-4E77-9C35-3E8D410A7F12}"
AKP_DECK_NS = "https://github.com/libird259/apple-keynote-ppt/ns/deck"
AKP_CUT_EXT_URI = "{865607EB-197C-4CDE-873F-A32D7918D67A}"

EMU = 914400


def write_deck_meta(
    prs,
    *,
    reduced_motion: bool = False,
    motion_intensity: str = "balanced",
    allow_bridge_slides: bool = True,
    strict_slide_count: bool = False,
    composition_mode: str | None = None,
) -> None:
    """Persist deck-level motion preferences inside `<p:presentation><p:extLst>`.

    ``composition_mode`` distinguishes automatic builds from bespoke hand-tuned ones:
    ``"from_brief"`` is written by :py:meth:`DeckBuilder.from_brief`; direct
    :py:class:`DeckBuilder` construction leaves the default ``"manual"``.
    Inspect with :func:`read_deck_meta` or via ``audit_structure`` JSON output.
    """
    if composition_mode is None:
        composition_mode = read_deck_meta(prs)["composition_mode"]
    if composition_mode not in ("manual", "from_brief", "unknown"):
        raise InvalidParameterError("Unsupported composition mode")
    root = prs._element
    ext_lst = root.find(qn("p:extLst"))
    if ext_lst is None:
        ext_lst = etree.SubElement(root, qn("p:extLst"))
    for ext in list(ext_lst.findall(qn("p:ext"))):
        if ext.get("uri") == AKP_DECK_EXT_URI:
            ext_lst.remove(ext)
    ext = etree.SubElement(ext_lst, qn("p:ext"))
    ext.set("uri", AKP_DECK_EXT_URI)
    meta = etree.SubElement(ext, f"{{{AKP_DECK_NS}}}deckMeta")
    meta.set("reducedMotion", "1" if reduced_motion else "0")
    meta.set("motionIntensity", str(motion_intensity))
    meta.set("allowBridgeSlides", "1" if allow_bridge_slides else "0")
    meta.set("strictSlideCount", "1" if strict_slide_count else "0")
    meta.set("compositionMode", str(composition_mode))


def read_deck_meta(prs) -> dict[str, Any]:
    """Read persisted deck-level motion preferences from `<p:presentation><p:extLst>`."""
    defaults: dict[str, Any] = {
        "reduced_motion": False,
        "motion_intensity": "balanced",
        "allow_bridge_slides": True,
        "strict_slide_count": False,
        "composition_mode": "unknown",
    }
    root = prs._element
    ext_lst = root.find(qn("p:extLst"))
    if ext_lst is None:
        return defaults
    records = [
        meta for ext in ext_lst.findall(qn("p:ext")) if ext.get("uri") == AKP_DECK_EXT_URI
        for meta in ext.findall(f"{{{AKP_DECK_NS}}}deckMeta")
    ]
    if not records:
        return defaults
    meta = records[0]
    mode = meta.get("compositionMode") if len(records) == 1 else None
    return {
        "reduced_motion": meta.get("reducedMotion") == "1",
        "motion_intensity": meta.get("motionIntensity", "balanced"),
        "allow_bridge_slides": meta.get("allowBridgeSlides", "1") == "1",
        "strict_slide_count": meta.get("strictSlideCount") == "1",
        "composition_mode": mode if mode in ("manual", "from_brief") else "unknown",
    }


_LEGACY_COMPOSITE_PAIRS: set[frozenset[str]] = {
    frozenset({"f", "p"}),
    frozenset({"frame", "screen"}),
    frozenset({"frame", "pic"}),
    frozenset({"shadow", "body"}),
    frozenset({"shadow", "product"}),
    frozenset({"bg", "fg"}),
}


@dataclass(frozen=True)
class TransitionInfo:
    """Structured inspection result for a slide's OOXML transition element."""

    present: bool
    kind: str = "none"
    is_morph: bool = False
    morph_option: str | None = None
    has_alternate_content: bool = False
    has_choice: bool = False
    choice_requires: str | None = None
    has_fallback: bool = False
    fallback_kind: str | None = None
    duration_ms: int | None = None
    speed: str | None = None
    adv_click: bool | None = None
    adv_tm_ms: int | None = None
    sound_name: str | None = None
    transition_count: int = 0
    through_black: bool = False
    cut_intent: str | None = None

    @property
    def has_visual_effect(self) -> bool:
        """A dwell timer, sound or plain cut has no intervening visual effect."""
        return self.through_black or self.kind not in ("none", "cut")


def mark_cut_intent(slide, reason: str | None = "user") -> None:
    """Record an intentional direct entry without modifying timing or the chosen effect."""
    if reason not in ("user", "static", None):
        raise InvalidParameterError("Expected 'user', 'static' or None to remove a cut marker")
    root = slide._element
    extensions = root.find(qn("p:extLst"))
    if extensions is None:
        if reason is None:
            return
        extensions = etree.SubElement(root, qn("p:extLst"))
    for ext in extensions.findall(qn("p:ext")):
        if ext.get("uri") == AKP_CUT_EXT_URI:
            extensions.remove(ext)
    if reason is not None:
        ext = etree.SubElement(extensions, qn("p:ext"), uri=AKP_CUT_EXT_URI)
        etree.SubElement(ext, f"{{{AKP_DECK_NS}}}cutIntent", reason=reason)
    elif not len(extensions):
        root.remove(extensions)


def slide_has_video(slide) -> bool:
    return bool(slide._element.xpath(".//a:videoFile | .//p:video"))


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _parse_bool_attr(val: str | None) -> bool | None:
    if val is None:
        return None
    return val in ("1", "true", "True")


def _parse_int_attr(val: str | None) -> int | None:
    if val is None:
        return None
    try:
        return int(val)
    except ValueError:
        return None


def _extract_transition_details(tr_el: etree._Element) -> dict[str, Any]:
    dur = _parse_int_attr(tr_el.get(f"{{{P14_NS}}}dur"))
    if dur is None:
        dur = _parse_int_attr(tr_el.get("dur"))
    speed = tr_el.get("spd")
    adv_click = _parse_bool_attr(tr_el.get("advClick"))
    adv_tm = _parse_int_attr(tr_el.get("advTm"))

    kind = "none"
    through_black = False
    morph_option: str | None = None
    sound_name: str | None = None
    is_morph = False

    for child in tr_el:
        lname = _local_name(child.tag)
        if child.tag == f"{{{P159_NS}}}morph" or (lname == "morph" and child.tag.startswith(f"{{{P159_NS}}}")):
            kind = "morph"
            is_morph = True
            morph_option = child.get("option", "byObject")
        elif lname == "sndAc":
            snd = child.find(f".//{{{P_NS}}}snd")
            if snd is not None:
                sound_name = snd.get("name")
        elif lname != "extLst" and kind == "none":
            kind = lname
            through_black = lname in ("cut", "fade") and bool(_parse_bool_attr(child.get("thruBlk")))

    return {
        "kind": kind,
        "is_morph": is_morph,
        "morph_option": morph_option,
        "duration_ms": dur,
        "speed": speed,
        "adv_click": adv_click,
        "adv_tm_ms": adv_tm,
        "sound_name": sound_name,
        "through_black": through_black,
    }


def _find_direct_transition_nodes(sld: etree._Element) -> list[etree._Element]:
    """Return direct `<p:transition>` or transition-wrapping `<mc:AlternateContent>` children of `<p:sld>`."""
    nodes: list[etree._Element] = []
    for child in sld:
        if child.tag == f"{{{P_NS}}}transition":
            nodes.append(child)
        elif child.tag == f"{{{MC_NS}}}AlternateContent":
            if child.find(f".//{{{P_NS}}}transition") is not None:
                nodes.append(child)
    return nodes


def inspect_transition(slide) -> TransitionInfo:
    """Parse a slide's OOXML transition strictly using XML namespaces (never plain text matching)."""
    sld = slide._element
    marker = sld.find(
        f"{{{P_NS}}}extLst/{{{P_NS}}}ext[@uri='{AKP_CUT_EXT_URI}']/{{{AKP_DECK_NS}}}cutIntent"
    )
    intent = marker.get("reason") if marker is not None else None
    if intent not in ("static", "user"):
        intent = None
    nodes = _find_direct_transition_nodes(sld)
    if not nodes:
        return TransitionInfo(present=False, transition_count=0, cut_intent=intent)

    node = nodes[0]
    if node.tag == f"{{{MC_NS}}}AlternateContent":
        choice = node.find(f"{{{MC_NS}}}Choice")
        fallback = node.find(f"{{{MC_NS}}}Fallback")
        choice_tr = choice.find(f"{{{P_NS}}}transition") if choice is not None else None
        fb_tr = fallback.find(f"{{{P_NS}}}transition") if fallback is not None else None

        primary_tr = choice_tr if choice_tr is not None else fb_tr
        if primary_tr is None:
            return TransitionInfo(
                present=True,
                has_alternate_content=True,
                has_choice=choice is not None,
                choice_requires=choice.get("Requires") if choice is not None else None,
                has_fallback=fallback is not None,
                cut_intent=intent,
                transition_count=len(nodes),
            )
        details = _extract_transition_details(primary_tr)
        fb_details = _extract_transition_details(fb_tr) if fb_tr is not None else {}
        return TransitionInfo(
            present=True,
            **details,
            cut_intent=intent,
            has_alternate_content=True,
            has_choice=choice is not None,
            choice_requires=choice.get("Requires") if choice is not None else None,
            has_fallback=fallback is not None,
            fallback_kind=fb_details.get("kind"),
            transition_count=len(nodes),
        )

    return TransitionInfo(present=True, transition_count=len(nodes), cut_intent=intent, **_extract_transition_details(node))


def _insert_transition_in_schema_order(sld: etree._Element, el: etree._Element) -> None:
    """Insert a transition / AlternateContent element in strict ECMA-376 `<p:sld>` child order.

    Schema order: `p:cSld` -> optional `p:clrMapOvr` -> `p:transition` -> `p:timing` -> `p:extLst`.
    Safely handles slides that do NOT have a `p:clrMapOvr` element.
    """
    after_tags = {qn("p:cSld"), qn("p:clrMapOvr")}
    before_tags = {qn("p:timing"), qn("p:extLst")}
    idx = 0
    for i, child in enumerate(list(sld)):
        if child.tag in after_tags:
            idx = i + 1
        elif child.tag in before_tags:
            idx = i
            break
    else:
        idx = len(sld)
    sld.insert(idx, el)


def set_slide_dwell(slide, milliseconds: int) -> None:
    """Set the auto-advance timer on both the Morph choice and its fallback."""
    if not 0 < milliseconds <= 4294967295:
        raise InvalidParameterError("Invalid slide dwell in milliseconds")
    nodes = _find_direct_transition_nodes(slide._element)
    if not nodes:
        nodes = [etree.Element(qn("p:transition"))]
        _insert_transition_in_schema_order(slide._element, nodes[0])
    for node in nodes:
        for tr in node.iter(qn("p:transition")):
            tr.set("advClick", "0")
            tr.set("advTm", str(milliseconds))


def clear_transition(slide) -> int:
    """Remove all direct transition / transition-AlternateContent elements from a slide."""
    sld = slide._element
    nodes = _find_direct_transition_nodes(sld)
    for n in nodes:
        sld.remove(n)
    return len(nodes)


def set_morph(
    slide,
    dur: int = 950,
    option: str = "byObject",
    speed: str = "med",
    adv_click: bool = True,
    adv_tm_ms: int | None = None,
    mode: str = "replace",
) -> etree._Element | None:
    """Idempotently attach a `<p159:morph>` transition wrapped in `<mc:AlternateContent>`.

    Args:
        slide: Target python-pptx Slide.
        dur: Transition duration in milliseconds (> 0).
        option: Morph mode (`byObject`, `byWord`, `byChar`).
        speed: OOXML speed enum (`slow`, `med`, `fast`).
        adv_click: Advance slide on click.
        adv_tm_ms: Optional automatic advance delay in ms.
        mode: `'replace'` removes existing transition nodes first; `'preserve'` keeps existing if any.
    """
    if dur <= 0 or dur > 60000:
        raise InvalidParameterError(f"Transition dur must be in (0, 60000] ms, got {dur}")
    if option not in ("byObject", "byWord", "byChar"):
        raise InvalidParameterError(f"Unsupported morph option {option!r}")
    if speed not in ("slow", "med", "fast"):
        raise InvalidParameterError(f"Unsupported transition speed {speed!r}")
    if mode not in ("replace", "preserve"):
        raise InvalidParameterError(f"mode must be 'replace' or 'preserve', got {mode!r}")

    sld = slide._element
    existing = _find_direct_transition_nodes(sld)
    if existing and mode == "preserve":
        return existing[0]
    for n in existing:
        sld.remove(n)

    adv_attrs = f' advClick="{"1" if adv_click else "0"}"'
    if adv_tm_ms is not None:
        if adv_tm_ms < 0:
            raise InvalidParameterError("adv_tm_ms must be non-negative")
        adv_attrs += f' advTm="{int(adv_tm_ms)}"'

    xml = (
        f'<mc:AlternateContent xmlns:mc="{MC_NS}" xmlns:p="{P_NS}" xmlns:p14="{P14_NS}">'
        f'<mc:Choice xmlns:p159="{P159_NS}" Requires="p159">'
        f'<p:transition spd="{speed}" p14:dur="{int(dur)}"{adv_attrs}>'
        f'<p159:morph option="{option}"/></p:transition></mc:Choice>'
        f'<mc:Fallback><p:transition spd="{speed}"{adv_attrs}><p:fade/></p:transition></mc:Fallback>'
        f"</mc:AlternateContent>"
    )
    el = etree.fromstring(xml)
    _insert_transition_in_schema_order(sld, el)
    return el


def set_fade_black(
    slide,
    dur: int = 900,
    speed: str = "med",
    thru_black: bool = True,
    mode: str = "replace",
) -> etree._Element | None:
    """Idempotently attach a `<p:fade>` transition (optionally through black)."""
    if dur <= 0 or dur > 60000:
        raise InvalidParameterError(f"Transition dur must be in (0, 60000] ms, got {dur}")
    if speed not in ("slow", "med", "fast"):
        raise InvalidParameterError(f"Unsupported transition speed {speed!r}")
    if mode not in ("replace", "preserve"):
        raise InvalidParameterError(f"mode must be 'replace' or 'preserve', got {mode!r}")

    sld = slide._element
    existing = _find_direct_transition_nodes(sld)
    if existing and mode == "preserve":
        return existing[0]
    for n in existing:
        sld.remove(n)

    thru = "1" if thru_black else "0"
    xml = (
        f'<p:transition xmlns:p="{P_NS}" xmlns:p14="{P14_NS}" spd="{speed}" p14:dur="{int(dur)}">'
        f'<p:fade thruBlk="{thru}"/></p:transition>'
    )
    el = etree.fromstring(xml)
    _insert_transition_in_schema_order(sld, el)
    return el


def set_transition(slide, kind: str = "morph", dur: int = 950, mode: str = "replace", **kwargs: Any):
    """Unified idempotent transition setter (`morph`, `fade_black`, `fade`, `none`)."""
    k = kind.strip().lower()
    if k == "morph":
        return set_morph(slide, dur=dur, mode=mode, **kwargs)
    if k in ("fade_black", "fade-black"):
        return set_fade_black(slide, dur=dur, thru_black=True, mode=mode, **kwargs)
    if k == "fade":
        return set_fade_black(slide, dur=dur, thru_black=False, mode=mode, **kwargs)
    if k == "none":
        clear_transition(slide)
        return None
    raise InvalidParameterError(f"Unsupported transition kind {kind!r}")


# ---------------------------------------------------------------------------
# Composite Object Recognition & Geometry Utilities
# ---------------------------------------------------------------------------

def _box_overlap_ratio(box_a: tuple[float, float, float, float], box_b: tuple[float, float, float, float]) -> float:
    ax0, ay0, ax1, ay1 = box_a
    bx0, by0, bx1, by1 = box_b
    iw = max(0.0, min(ax1, bx1) - max(ax0, bx0))
    ih = max(0.0, min(ay1, by1) - max(ay0, by0))
    inter = iw * ih
    if inter <= 0:
        return 0.0
    area_a = max(1e-6, (ax1 - ax0) * (ay1 - ay0))
    area_b = max(1e-6, (bx1 - bx0) * (by1 - by0))
    return inter / min(area_a, area_b)


def parse_composite_name(name: str) -> tuple[str, str | None]:
    """Split `'!!phone::screen'` into `('!!phone', 'screen')`, or `(name, None)`."""
    if "::" in name:
        prefix, part = name.split("::", 1)
        if prefix.startswith("!!") and part:
            return prefix, part
    return name, None


def are_composite_siblings(
    name_a: str,
    name_b: str,
    box_a: tuple[float, float, float, float] | None = None,
    box_b: tuple[float, float, float, float] | None = None,
    next_box_a: tuple[float, float, float, float] | None = None,
    next_box_b: tuple[float, float, float, float] | None = None,
    metadata: dict[str, dict[str, str]] | None = None,
) -> bool:
    """Strictly determine whether two `!!` shapes are parts of ONE physical composite object.

    Rules:
    1. Explicit metadata `parent_id` or `composite_group` matches (e.g. `parent_id` link or shared group).
    2. Modern explicit `::` separator: `!!phone::frame` and `!!phone::screen` share prefix `!!phone`.
    3. Legacy closed-set device suffixes (`_f/_p`, `_frame/_screen`, `_frame/_pic`, `_shadow/_body`,
       `_shadow/_product`, `_bg/_fg`) ONLY when spatially nested/overlapping >= 45% on BOTH slides.
    4. Never excludes independent numbered siblings such as `!!mod_1` vs `!!mod_2`, `!!card_1` vs `!!card_2`,
       or `!!bento_a` vs `!!bento_b`.
    """
    if name_a == name_b:
        return False

    if metadata:
        ma = metadata.get(name_a, {})
        mb = metadata.get(name_b, {})
        ga = ma.get("composite_group") or ma.get("parent_id")
        gb = mb.get("composite_group") or mb.get("parent_id")
        if ga and gb and ga == gb:
            return True
        if ma.get("parent_id") == name_b or mb.get("parent_id") == name_a:
            return True

    pa, part_a = parse_composite_name(name_a)
    pb, part_b = parse_composite_name(name_b)
    if part_a is not None and part_b is not None and pa == pb:
        return True

    if "_" in name_a and "_" in name_b:
        base_a, suf_a = name_a.rsplit("_", 1)
        base_b, suf_b = name_b.rsplit("_", 1)
        if base_a == base_b and frozenset({suf_a.lower(), suf_b.lower()}) in _LEGACY_COMPOSITE_PAIRS:
            if box_a is not None and box_b is not None:
                ov1 = _box_overlap_ratio(box_a, box_b)
                ov2 = _box_overlap_ratio(next_box_a, next_box_b) if (next_box_a and next_box_b) else ov1
                return ov1 >= 0.45 and ov2 >= 0.45
            return True

    return False


def segments_intersect_or_collinear(
    p1: tuple[float, float],
    p2: tuple[float, float],
    q1: tuple[float, float],
    q2: tuple[float, float],
    eps: float = 1e-6,
) -> bool:
    """2D segment intersection test including collinear overlap (head-on opposing paths)."""

    def orient(a: tuple[float, float], b: tuple[float, float], c: tuple[float, float]) -> float:
        return (b[0] - a[0]) * (c[1] - a[1]) - (b[1] - a[1]) * (c[0] - a[0])

    def on_seg(a: tuple[float, float], b: tuple[float, float], c: tuple[float, float]) -> bool:
        return (
            min(a[0], c[0]) - eps <= b[0] <= max(a[0], c[0]) + eps
            and min(a[1], c[1]) - eps <= b[1] <= max(a[1], c[1]) + eps
        )

    if (
        max(min(p1[0], p2[0]), min(q1[0], q2[0])) > min(max(p1[0], p2[0]), max(q1[0], q2[0])) + eps
        or max(min(p1[1], p2[1]), min(q1[1], q2[1])) > min(max(p1[1], p2[1]), max(q1[1], q2[1])) + eps
    ):
        return False

    o1 = orient(p1, p2, q1)
    o2 = orient(p1, p2, q2)
    o3 = orient(q1, q2, p1)
    o4 = orient(q1, q2, p2)

    if ((o1 > eps and o2 < -eps) or (o1 < -eps and o2 > eps)) and ((o3 > eps and o4 < -eps) or (o3 < -eps and o4 > eps)):
        return True
    if abs(o1) <= eps and on_seg(p1, q1, p2):
        return True
    if abs(o2) <= eps and on_seg(p1, q2, p2):
        return True
    if abs(o3) <= eps and on_seg(q1, p1, q2):
        return True
    if abs(o4) <= eps and on_seg(q1, p2, q2):
        return True
    return False


# ---------------------------------------------------------------------------
# Cross-Slide Scene Object Manager
# ---------------------------------------------------------------------------

@dataclass
class ObjectState:
    """Per-slide geometric & visual state of a persistent SceneObject."""

    slide_index: int
    x: float
    y: float
    w: float
    h: float
    rotation: float = 0.0
    z_index: int = 0
    opacity: float = 1.0
    visible: bool = True
    staging_mode: str = "on_canvas"  # on_canvas | off_canvas | occluded_seed


@dataclass
class SceneObject:
    """Cross-slide persistent actor tracked by SceneGraph."""

    object_id: str
    role: str = "hero"  # hero | card | device | backdrop | glow | text
    parent_id: str | None = None
    composite_group: str | None = None
    states: dict[int, ObjectState] = field(default_factory=dict)


@dataclass(frozen=True)
class TransitionMovePlan:
    """Computed spatial motion vector between two consecutive slides for an actor."""

    object_id: str
    from_slide: int
    to_slide: int
    dx: float
    dy: float
    dw: float
    dh: float
    drot: float
    distance: float
    recommended_duration_ms: int
    crosses_with: tuple[str, ...] = ()


class SceneGraph:
    """Manages persistent actors, hierarchy, spatial states, and Morph path validation across slides."""

    def __init__(self, slide_width: float = 13.333, slide_height: float = 7.5) -> None:
        self.sw = slide_width
        self.sh = slide_height
        self.objects: dict[str, SceneObject] = {}

    def register(
        self,
        object_id: str,
        slide_index: int,
        x: float,
        y: float,
        w: float,
        h: float,
        rotation: float = 0.0,
        z_index: int = 0,
        opacity: float = 1.0,
        parent_id: str | None = None,
        composite_group: str | None = None,
        visible: bool = True,
        role: str = "hero",
        staging_mode: str | None = None,
    ) -> SceneObject:
        """Record an object's state on a given slide index."""
        if not object_id.startswith("!!"):
            object_id = f"!!{object_id}"
        obj = self.objects.get(object_id)
        if obj is None:
            obj = SceneObject(
                object_id=object_id,
                role=role,
                parent_id=parent_id,
                composite_group=composite_group,
            )
            self.objects[object_id] = obj
        if parent_id is not None:
            obj.parent_id = parent_id
        if composite_group is not None:
            obj.composite_group = composite_group

        if staging_mode is None:
            out = (x + w <= 0.0) or (x >= self.sw) or (y + h <= 0.0) or (y >= self.sh)
            staging_mode = "off_canvas" if out else "on_canvas"

        obj.states[slide_index] = ObjectState(
            slide_index=slide_index,
            x=x,
            y=y,
            w=w,
            h=h,
            rotation=rotation,
            z_index=z_index,
            opacity=opacity,
            visible=visible,
            staging_mode=staging_mode,
        )
        return obj

    def composite_metadata(self) -> dict[str, dict[str, str]]:
        meta: dict[str, dict[str, str]] = {}
        for oid, obj in self.objects.items():
            entry: dict[str, str] = {}
            if obj.parent_id:
                entry["parent_id"] = obj.parent_id
            if obj.composite_group:
                entry["composite_group"] = obj.composite_group
            if entry:
                meta[oid] = entry
        return meta

    def plan_transition(self, from_slide: int, to_slide: int) -> list[TransitionMovePlan]:
        """Compute spatial deltas and detect trajectory crossings between consecutive slides."""
        shared = [
            oid
            for oid, obj in self.objects.items()
            if from_slide in obj.states and to_slide in obj.states and obj.role not in ("glow", "backdrop")
        ]
        meta = self.composite_metadata()
        plans: list[TransitionMovePlan] = []
        centers: dict[str, tuple[tuple[float, float], tuple[float, float]]] = {}
        boxes: dict[str, tuple[tuple[float, float, float, float], tuple[float, float, float, float]]] = {}

        for oid in shared:
            sa = self.objects[oid].states[from_slide]
            sb = self.objects[oid].states[to_slide]
            ca = (sa.x + sa.w * 0.5, sa.y + sa.h * 0.5)
            cb = (sb.x + sb.w * 0.5, sb.y + sb.h * 0.5)
            centers[oid] = (ca, cb)
            boxes[oid] = ((sa.x, sa.y, sa.x + sa.w, sa.y + sa.h), (sb.x, sb.y, sb.x + sb.w, sb.y + sb.h))

        cross_map: dict[str, list[str]] = {oid: [] for oid in shared}
        for i in range(len(shared)):
            for j in range(i + 1, len(shared)):
                a, b = shared[i], shared[j]
                ca1, ca2 = centers[a]
                cb1, cb2 = centers[b]
                da = math.hypot(ca2[0] - ca1[0], ca2[1] - ca1[1])
                db = math.hypot(cb2[0] - cb1[0], cb2[1] - cb1[1])
                if da <= 0.3 or db <= 0.3:
                    continue
                if math.hypot(ca1[0] - cb1[0], ca1[1] - cb1[1]) < 0.25:
                    continue
                if are_composite_siblings(a, b, boxes[a][0], boxes[b][0], boxes[a][1], boxes[b][1], meta):
                    continue
                if segments_intersect_or_collinear(ca1, ca2, cb1, cb2):
                    cross_map[a].append(b)
                    cross_map[b].append(a)

        for oid in shared:
            sa = self.objects[oid].states[from_slide]
            sb = self.objects[oid].states[to_slide]
            ca, cb = centers[oid]
            dist = math.hypot(cb[0] - ca[0], cb[1] - ca[1])
            dur = int(max(800, min(1250, 820 + dist * 45)))
            plans.append(
                TransitionMovePlan(
                    object_id=oid,
                    from_slide=from_slide,
                    to_slide=to_slide,
                    dx=cb[0] - ca[0],
                    dy=cb[1] - ca[1],
                    dw=sb.w - sa.w,
                    dh=sb.h - sa.h,
                    drot=sb.rotation - sa.rotation,
                    distance=dist,
                    recommended_duration_ms=dur,
                    crosses_with=tuple(sorted(cross_map[oid])),
                )
            )
        return plans

    def compute_off_canvas_pos(self, edge: str, w: float, h: float, offset: float = 0.45, along: float = 1.5) -> tuple[float, float]:
        """Compute clean non-bleeding coordinates strictly outside `[0, sw] x [0, sh]`."""
        e = edge.lower().strip()
        if e == "left":
            return (-w - offset, along)
        if e == "right":
            return (self.sw + offset, along)
        if e == "top":
            return (along, -h - offset)
        if e == "bottom":
            return (along, self.sh + offset)
        raise InvalidParameterError(f"Unsupported off-canvas edge {edge!r}")

    @staticmethod
    def compute_occluded_seed_box(
        occluder_box: tuple[float, float, float, float],
        margin: float = 0.15,
    ) -> tuple[float, float, float, float]:
        """Return `(x, y, w, h)` strictly inside an opaque occluder bounding box `(x, y, w, h)`."""
        ox, oy, ow, oh = occluder_box
        w = max(0.25, ow - margin * 2)
        h = max(0.25, oh - margin * 2)
        return (ox + (ow - w) * 0.5, oy + (oh - h) * 0.5, w, h)

    @staticmethod
    def assign_non_crossing_slots(
        starts: list[tuple[float, float]],
        targets: list[tuple[float, float]],
    ) -> list[int]:
        """Assign target indices to starts minimizing total travel + crossing risk (exact for N <= 8, greedy otherwise)."""
        n = len(starts)
        if n != len(targets):
            raise InvalidParameterError("starts and targets must have identical length")
        if n == 0:
            return []
        if n <= 8:
            from itertools import permutations

            best_perm: tuple[int, ...] | None = None
            best_score = float("inf")
            for perm in permutations(range(n)):
                crossings = 0
                for i in range(n):
                    for j in range(i + 1, n):
                        if segments_intersect_or_collinear(starts[i], targets[perm[i]], starts[j], targets[perm[j]]):
                            crossings += 1
                dist_sum = sum(math.hypot(targets[perm[i]][0] - starts[i][0], targets[perm[i]][1] - starts[i][1]) for i in range(n))
                score = crossings * 1000.0 + dist_sum
                if score < best_score:
                    best_score = score
                    best_perm = perm
            return list(best_perm)  # type: ignore[arg-type]

        # Angular / spatial monotonic sort fallback for N > 8
        cx_s = sum(p[0] for p in starts) / n
        cy_s = sum(p[1] for p in starts) / n
        cx_t = sum(p[0] for p in targets) / n
        cy_t = sum(p[1] for p in targets) / n
        s_order = sorted(range(n), key=lambda i: math.atan2(starts[i][1] - cy_s, starts[i][0] - cx_s))
        t_order = sorted(range(n), key=lambda i: math.atan2(targets[i][1] - cy_t, targets[i][0] - cx_t))
        mapping = [0] * n
        for si, ti in zip(s_order, t_order):
            mapping[si] = ti
        return mapping


# ---------------------------------------------------------------------------
# Smart Text & Title Matching (Eliminates CJK Morph Ghosting)
# ---------------------------------------------------------------------------

def _normalize_text(txt: str) -> str:
    return re.sub(r"\s+", " ", txt or "").strip()


class SmartTextMatcher:
    """Prevents CJK/Latin Morph ghosting by only assigning persistent `!!` names when text is continuous.

    In PowerPoint Morph, two differently worded CJK textboxes both named `!!title` cross-fade/warp
    overlapping strokes awkwardly during the transition. When text changes, giving each slide's
    textbox a slide-unique non-`!!` name (e.g. `title_s02`) lets the old title exit cleanly during
    transition while the new title enters crisply via MotionDirector (`afterEffect`), fully editable.
    """

    def __init__(self) -> None:
        self._last_text_by_role: dict[str, tuple[int, str, str]] = {}

    def resolve_name(
        self,
        role: str,
        text: str,
        slide_index: int,
        explicit_name: str | None = None,
        force_morph: bool = False,
    ) -> tuple[str, bool]:
        """Return `(shape_name, is_morph_continuous)` for a chrome/title text element."""
        if explicit_name is not None:
            return explicit_name, explicit_name.startswith("!!")

        norm = _normalize_text(text)
        prev = self._last_text_by_role.get(role)

        if force_morph:
            shape_name = f"!!{role}"
            self._last_text_by_role[role] = (slide_index, norm, shape_name)
            return shape_name, True

        if prev is not None and prev[0] == slide_index - 1 and prev[1] == norm and norm != "":
            # Identical text on consecutive slide -> keep continuous !! anchor!
            shape_name = prev[2] if prev[2].startswith("!!") else f"!!{role}"
            self._last_text_by_role[role] = (slide_index, norm, shape_name)
            return shape_name, True

        # Different content -> slide-scoped non-Morph name so PowerPoint never ghosts CJK strokes!
        shape_name = f"{role}_s{slide_index:02d}"
        self._last_text_by_role[role] = (slide_index, norm, shape_name)
        return shape_name, False
