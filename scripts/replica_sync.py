"""Cross-save replica binding, conflict detection, legacy migration, and deterministic sync.

Binds source objects, offstage Morph copies, on-slide preview labels, and chart bars via
``<p:nvSpPr><p:cNvPr><a:extLst>`` metadata verified to survive desktop PowerPoint edit + save.
Never uses slide index, shape_id, text equality, visibility, or name alone to declare a source,
and never silently overwrites manual replica edits, conflicts, or unrelated decks.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import re
import shutil
import sys
import unicodedata
from copy import deepcopy
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
from uuid import uuid4

if not __package__:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
    __package__ = "scripts"

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

from .morph_engine import A_NS, EMU, P_NS, inspect_transition

REPLICA_URI = "{D7A4E312-6C8F-4B52-9E0A-2F8C1D4B6E91}"
REPLICA_NS = "https://github.com/libird259/apple-keynote-ppt/ns/replica"
REPLICA_TAG = f"{{{REPLICA_NS}}}replica"

_NUMBER_RE = re.compile(r"^\s*([+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)\s*([^\d,.]*?)\s*$")
_ARROW_TEXTS = {"→", "->", "➜", "▶", "›"}
_MARGIN_EMU = int(round(0.4 * EMU))
_MIN_PREVIEW_PT = 14
# Collapse to subpixel width without erasing the original gradient at zero.
_MIN_BAR_WIDTH_EMU = 1


def _line_units(text: str) -> float:
    return sum(1.04 if unicodedata.east_asian_width(c) in "WF" else 0.61 for c in text)


def _new_uid(prefix: str = "rep") -> str:
    return f"{prefix}_{uuid4().hex[:12]}"


def _find_cnvpr(shape) -> etree._Element | None:
    el = shape._element
    for path in (
        f"./{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr",
        f"./{{{P_NS}}}nvPicPr/{{{P_NS}}}cNvPr",
        f"./{{{P_NS}}}nvCxnSpPr/{{{P_NS}}}cNvPr",
        f"./{{{P_NS}}}nvGraphicFramePr/{{{P_NS}}}cNvPr",
    ):
        node = el.find(path)
        if node is not None:
            return node
    return None


def read_binding(shape) -> dict[str, str] | None:
    """Read replica binding attributes from `<p:cNvPr><a:extLst>`."""
    cnvpr = _find_cnvpr(shape)
    if cnvpr is None:
        return None
    ext_lst = cnvpr.find(f"{{{A_NS}}}extLst")
    if ext_lst is None:
        return None
    for ext in ext_lst.findall(f"{{{A_NS}}}ext"):
        if ext.get("uri") == REPLICA_URI:
            node = ext.find(REPLICA_TAG)
            if node is not None and node.get("uid") and node.get("role"):
                return dict(node.attrib)
    return None


def write_binding(shape, attrs: dict[str, Any]) -> None:
    """Write replica binding attributes inside `<p:cNvPr><a:extLst>` (idempotent)."""
    cnvpr = _find_cnvpr(shape)
    if cnvpr is None:
        return
    ext_lst = cnvpr.find(f"{{{A_NS}}}extLst")
    if ext_lst is None:
        ext_lst = etree.SubElement(cnvpr, f"{{{A_NS}}}extLst")
    for ext in list(ext_lst.findall(f"{{{A_NS}}}ext")):
        if ext.get("uri") == REPLICA_URI:
            ext_lst.remove(ext)
    ext = etree.SubElement(ext_lst, f"{{{A_NS}}}ext", uri=REPLICA_URI)
    node = etree.SubElement(ext, REPLICA_TAG)
    for k, v in attrs.items():
        if v is not None:
            node.set(str(k), str(v))


def _update_binding(shape, **updates: Any) -> dict[str, str]:
    cur = read_binding(shape) or {}
    cur.update({k: str(v) for k, v in updates.items() if v is not None})
    write_binding(shape, cur)
    return cur


def _shape_text(shape) -> str:
    if not getattr(shape, "has_text_frame", False):
        return ""
    return shape.text_frame.text or ""


def _shape_box_emu(shape) -> tuple[int, int, int, int]:
    return (int(shape.left), int(shape.top), int(shape.width), int(shape.height))


def _is_strictly_outside(box: tuple[int, int, int, int], sw_emu: int, sh_emu: int) -> bool:
    x, y, w, h = box
    return (x + w <= 0) or (x >= sw_emu) or (y + h <= 0) or (y >= sh_emu)


def _is_visible_on_slide(box: tuple[int, int, int, int], sw_emu: int, sh_emu: int) -> bool:
    return not _is_strictly_outside(box, sw_emu, sh_emu)


def _extract_fill_line_sig(sp_el: etree._Element) -> dict[str, Any]:
    sp_pr = sp_el.find(f"{{{P_NS}}}spPr")
    if sp_pr is None:
        return {}
    sig: dict[str, Any] = {}
    for tag in ("solidFill", "gradFill", "noFill"):
        el = sp_pr.find(f"{{{A_NS}}}{tag}")
        if el is not None:
            sig["fill"] = etree.tostring(el, method="c14n").decode("utf-8")
            break
    ln = sp_pr.find(f"{{{A_NS}}}ln")
    if ln is not None:
        sig["ln"] = etree.tostring(ln, method="c14n").decode("utf-8")
    return sig


def _shape_content_hash(shape, *, include_geometry: bool = True, text_only: bool = False) -> str:
    """Canonical SHA-256 of shape text, run styling, and optionally geometry/fill."""
    payload: dict[str, Any] = {}
    has_text = getattr(shape, "has_text_frame", False) and bool(_shape_text(shape).strip())
    if getattr(shape, "has_text_frame", False) and (text_only or has_text):
        if text_only:
            payload["text"] = _shape_text(shape)
        else:
            paras = []
            for p in shape.text_frame.paragraphs:
                p_data: dict[str, Any] = {"align": str(p.alignment) if p.alignment is not None else None}
                runs = []
                for r in p.runs:
                    r_pr = r._r.find(qn("a:rPr"))
                    color_sig = None
                    ea_tf = cs_tf = lang = None
                    if r_pr is not None:
                        for ftag in ("solidFill", "gradFill", "noFill"):
                            fel = r_pr.find(qn(f"a:{ftag}"))
                            if fel is not None:
                                color_sig = etree.tostring(fel, method="c14n").decode("utf-8")
                                break
                        ea_el = r_pr.find(qn("a:ea"))
                        cs_el = r_pr.find(qn("a:cs"))
                        ea_tf = ea_el.get("typeface") if ea_el is not None else None
                        cs_tf = cs_el.get("typeface") if cs_el is not None else None
                        lang = r_pr.get("lang")
                    runs.append(
                        {
                            "t": r.text,
                            "b": r.font.bold,
                            "i": r.font.italic,
                            "u": r.font.underline,
                            "sz": r.font.size.pt if r.font.size is not None else None,
                            "fn": r.font.name,
                            "ea": ea_tf,
                            "cs": cs_tf,
                            "lang": lang,
                            "clr": color_sig,
                        }
                    )
                p_data["runs"] = runs
                paras.append(p_data)
            payload["paras"] = paras
    else:
        payload["kind"] = "shape"
        payload["style"] = _extract_fill_line_sig(shape._element)

    if include_geometry:
        _, _, w, h = _shape_box_emu(shape)
        rot = round(float(getattr(shape, "rotation", 0.0) or 0.0), 3)
        payload["geom"] = {"w": w, "h": h, "rot": rot}

    raw = json.dumps(payload, sort_keys=True, ensure_ascii=False).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()[:24]


def _shape_preview_text_hash(shape) -> str:
    """Hash only text + box/font size for a preview label (so style edits are detected too)."""
    if not getattr(shape, "has_text_frame", False):
        return _shape_content_hash(shape, include_geometry=True)
    x, y, w, h = _shape_box_emu(shape)
    runs = []
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            runs.append(
                {
                    "t": r.text,
                    "b": r.font.bold,
                    "i": r.font.italic,
                    "u": r.font.underline,
                    "sz": r.font.size.pt if r.font.size is not None else None,
                }
            )
    payload = {"text": _shape_text(shape), "runs": runs, "box": (x, y, w, h)}
    return hashlib.sha256(json.dumps(payload, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest()[:24]


def _parse_single_number(text: str) -> tuple[float, str] | None:
    m = _NUMBER_RE.fullmatch(text)
    if not m:
        return None
    try:
        val = float(m.group(1).replace(",", ""))
    except ValueError:
        return None
    if not math.isfinite(val) or val < 0:
        return None
    return val, m.group(2).strip()


# ---------------------------------------------------------------------------
# Public binding helpers used by directed_slides.py
# ---------------------------------------------------------------------------


def ensure_source_binding(shape, *, uid: str | None = None, chart_group: str | None = None) -> str:
    """Ensure a canonical source shape carries a `role='source'` binding and return its uid."""
    # Check duplicate/overwritten role on bind_offstage_replica:
    # A chart bar carries role='chart_bar' (NOT 'source'), so bind_offstage_replica must NOT overwrite it!
    existing = read_binding(shape)
    if existing and existing.get("role") in ("source", "chart_bar"):
        if chart_group and existing.get("chartGroup") != chart_group:
            _update_binding(shape, chartGroup=chart_group, srcHash=_shape_content_hash(shape))
        return existing["uid"]
    src_uid = uid or _new_uid("src")
    attrs: dict[str, Any] = {
        "uid": src_uid,
        "role": "source",
        "srcHash": _shape_content_hash(shape),
    }
    if chart_group:
        attrs["chartGroup"] = chart_group
    write_binding(shape, attrs)
    return src_uid


def _position(shape, prefix):
    return {prefix + "X": int(shape.left), prefix + "Y": int(shape.top)}


def _moved(shape, meta, prefix):
    # Older bindings have no position baseline. Never infer which side moved.
    return any(abs(int(meta.get(k, v)) - v) > 100 for k, v in _position(shape, prefix).items())


def bind_offstage_replica(src_shape, rep_shape, *, dx_emu: int, dy_emu: int) -> str:
    """Bind an offstage Morph replica to its canonical source with exact EMU displacement."""
    # A visible inline label can be both a preview and the parent of a
    # neighbouring offstage copy. Preserve its upstream link and local style.
    parent = read_binding(src_shape) or {}
    src_uid = parent["uid"] if parent.get("role") == "preview" else ensure_source_binding(src_shape)
    src_hash = _shape_content_hash(src_shape)
    rep_hash = _shape_content_hash(rep_shape)
    rep_uid = _new_uid("off")
    write_binding(
        rep_shape,
        {
            "uid": rep_uid,
            "role": "offstage",
            "sourceUid": src_uid,
            "dxEmu": dx_emu,
            "dyEmu": dy_emu,
            "srcHash": src_hash,
            "repHash": rep_hash,
            **_position(src_shape, "src"),
            **_position(rep_shape, "rep"),
        },
    )
    return rep_uid


def bind_preview_replica(
    src_shape,
    preview_shape,
    *,
    anchor_side: str,
    anchor_edge_emu: int,
    max_w_emu: int,
    base_pt: int,
    arrow_shape=None,
) -> str:
    """Bind an on-slide preview label (e.g. upcoming heading or data chip) to its source."""
    src_uid = ensure_source_binding(src_shape)
    src_hash = _shape_content_hash(src_shape, include_geometry=False, text_only=True)
    # A later edge can promote an existing source into a preview.
    # Keep its identity so existing offstage children remain linked.
    existing = read_binding(preview_shape) or {}
    rep_uid = existing["uid"] if existing.get("role") in ("source", "preview") else _new_uid("prv")
    arrow_uid = None
    if arrow_shape is not None:
        arrow_uid = _new_uid("arw")
        write_binding(
            arrow_shape,
            {
                "uid": arrow_uid,
                "role": "preview_arrow",
                "sourceUid": src_uid,
                "ownerUid": rep_uid,
                "gapEmu": int(preview_shape.left) - int(arrow_shape.left),
            },
        )
    write_binding(
        preview_shape,
        {
            "uid": rep_uid,
            "role": "preview",
            "sourceUid": src_uid,
            "anchorSide": anchor_side,
            "anchorEdgeEmu": anchor_edge_emu,
            "maxWEmu": max_w_emu,
            "basePt": int(base_pt),
            "arrowUid": arrow_uid or "",
            "srcHash": src_hash,
            "repHash": _shape_preview_text_hash(preview_shape),
        },
    )
    return rep_uid


def bind_chart_bar(
    value_shape,
    bar_shape,
    *,
    chart_group: str,
    bar_base_x_emu: int,
    bar_max_w_emu: int,
) -> str:
    """Bind a horizontal chart bar rectangle to its numeric value source shape."""
    src_uid = ensure_source_binding(value_shape, chart_group=chart_group)
    parsed = _parse_single_number(_shape_text(value_shape))
    src_hash = _shape_content_hash(value_shape, include_geometry=False, text_only=True)
    rep_uid = _new_uid("bar")
    write_binding(
        bar_shape,
        {
            "uid": rep_uid,
            "role": "chart_bar",
            "sourceUid": src_uid,
            "chartGroup": chart_group,
            "barBaseXEmu": int(bar_base_x_emu),
            "barMaxWEmu": int(bar_max_w_emu),
            "unit": parsed[1] if parsed else None,
            **_position(bar_shape, "rep"),
            "srcHash": src_hash,
            "repHash": _shape_content_hash(bar_shape),
        },
    )
    return rep_uid


# ---------------------------------------------------------------------------
# Sync helpers
# ---------------------------------------------------------------------------


def _copy_txbody(src_shape, dst_shape) -> None:
    """Deep-copy `<p:txBody>` from source to destination, preserving mixed-run formatting."""
    src_tx = src_shape._element.find(f"{{{P_NS}}}txBody")
    dst_tx = dst_shape._element.find(f"{{{P_NS}}}txBody")
    if src_tx is None or dst_tx is None:
        return
    parent = dst_tx.getparent()
    idx = list(parent).index(dst_tx)
    parent.remove(dst_tx)
    parent.insert(idx, deepcopy(src_tx))


def _copy_fill_line(src_shape, dst_shape) -> None:
    src_sp = src_shape._element.find(f"{{{P_NS}}}spPr")
    dst_sp = dst_shape._element.find(f"{{{P_NS}}}spPr")
    if src_sp is None or dst_sp is None:
        return
    for tag in ("solidFill", "gradFill", "noFill", "ln"):
        old = dst_sp.find(f"{{{A_NS}}}{tag}")
        if old is not None:
            dst_sp.remove(old)
        new = src_sp.find(f"{{{A_NS}}}{tag}")
        if new is not None:
            dst_sp.append(deepcopy(new))


def _keep_offstage(x: int, y: int, w: int, h: int, dx: int, dy: int, sw: int, sh: int) -> tuple[int, int, int, int]:
    """Push an offstage replica strictly outside the visible slide canvas along its axis."""
    if _is_strictly_outside((x, y, w, h), sw, sh):
        return x, y, dx, dy
    if abs(dy) >= abs(dx):
        if dy < 0:
            shift = y + h + int(round(0.05 * EMU))
            y -= shift
            dy -= shift
        else:
            shift = sh - y + int(round(0.05 * EMU))
            y += shift
            dy += shift
    else:
        if dx < 0:
            shift = x + w + int(round(0.05 * EMU))
            x -= shift
            dx -= shift
        else:
            shift = sw - x + int(round(0.05 * EMU))
            x += shift
            dx += shift
    return x, y, dx, dy


def _overlaps_any(box: tuple[int, int, int, int], others: list[tuple[int, int, int, int]], pad: int = 0) -> bool:
    x0, y0, w0, h0 = box
    ax0, ay0, ax1, ay1 = x0 - pad, y0 - pad, x0 + w0 + pad, y0 + h0 + pad
    for x1, y1, w1, h1 in others:
        bx0, by0, bx1, by1 = x1, y1, x1 + w1, y1 + h1
        if ax0 < bx1 and ax1 > bx0 and ay0 < by1 and ay1 > by0:
            return True
    return False


def _set_preview_text_preserve_style(preview_shape, new_text: str, pt: int, src_shape=None) -> None:
    """Update preview text while keeping its own font size, color, font family, and alignment."""
    tf = preview_shape.text_frame
    p0 = tf.paragraphs[0]
    align = p0.alignment
    rpr_template = None
    if p0.runs:
        r0_pr = p0.runs[0]._r.find(qn("a:rPr"))
        if r0_pr is not None:
            rpr_template = deepcopy(r0_pr)

    # Clear extra paragraphs/runs cleanly
    tx_body = preview_shape._element.find(f"{{{P_NS}}}txBody")
    for p_el in list(tx_body.findall(f"{{{A_NS}}}p"))[1:]:
        tx_body.remove(p_el)
    p_el = tx_body.find(f"{{{A_NS}}}p")
    for ch in list(p_el):
        if ch.tag in (f"{{{A_NS}}}r", f"{{{A_NS}}}br", f"{{{A_NS}}}fld"):
            p_el.remove(ch)

    lines = new_text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    # Preserve simple inline italic/underline emphasis from source if single-line and source has mixed runs
    src_runs = []
    if src_shape is not None and getattr(src_shape, "has_text_frame", False):
        for sp in src_shape.text_frame.paragraphs:
            for sr in sp.runs:
                if sr.text:
                    src_runs.append((sr.text, sr.font.italic, sr.font.underline))

    for li, line in enumerate(lines):
        if li == 0:
            para = tf.paragraphs[0]
        else:
            para = tf.add_paragraph()
            para.alignment = align
        if li == 0 and len(lines) == 1 and any(i or u for _, i, u in src_runs) and "".join(t for t, _, _ in src_runs) == line:
            segments = src_runs
        else:
            segments = [(line, None, None)]
        for seg_text, ital, under in segments:
            r = para.add_run()
            r.text = seg_text
            if rpr_template is not None:
                old_rpr = r._r.find(qn("a:rPr"))
                if old_rpr is not None:
                    r._r.remove(old_rpr)
                cloned = deepcopy(rpr_template)
                cloned.set("sz", str(int(pt * 100)))
                if ital is not None:
                    cloned.set("i", "1" if ital else "0")
                if under is not None:
                    cloned.set("u", "sng" if under else "none")
                r._r.insert(0, cloned)
            else:
                r.font.size = Pt(pt)


def _reflow_preview(
    preview_shape,
    new_text: str,
    binding: dict[str, str],
    slide,
    sw_emu: int,
    sh_emu: int,
    arrow_shape=None,
) -> tuple[bool, int, tuple[int, int, int, int], str]:
    """Reflow preview textbox for updated text without overlapping other visible shapes.

    Returns ``(ok, chosen_pt, new_box, note)``.
    """
    anchor_side = binding.get("anchorSide", "right")
    anchor_edge = int(binding.get("anchorEdgeEmu", preview_shape.left + preview_shape.width))
    base_pt = int(binding.get("basePt", 22))
    gap_emu = 0
    if arrow_shape is not None:
        gap_emu = int(preview_shape.left) - int(arrow_shape.left)
    arrow_w = int(arrow_shape.width) if arrow_shape is not None else 0

    exclude_ids = {int(preview_shape.shape_id)}
    if arrow_shape is not None:
        exclude_ids.add(int(arrow_shape.shape_id))
    # Other previews and seeds constrain available width just like regular text.
    others = [
        _shape_box_emu(sh)
        for sh in slide.shapes
        if int(sh.shape_id) not in exclude_ids
        and _is_visible_on_slide(_shape_box_emu(sh), sw_emu, sh_emu)
    ]

    cur_y, cur_h = int(preview_shape.top), int(preview_shape.height)
    units = _line_units(new_text.replace("\n", " "))
    pad_emu = int(round(0.01 * EMU))

    def candidate_box(w_emu: int, h_emu: int, y_emu: int) -> tuple[int, int, int, int]:
        if anchor_side == "right":
            x_emu = anchor_edge - w_emu
        else:
            x_emu = anchor_edge
        return (x_emu, y_emu, w_emu, h_emu)

    def box_valid(box: tuple[int, int, int, int]) -> bool:
        x, y, w, h = box
        min_x = _MARGIN_EMU + (gap_emu if arrow_shape is not None else 0)
        if w > int(binding.get("maxWEmu", sw_emu)) or x < min_x or x + w > sw_emu - _MARGIN_EMU:
            return False
        if y < _MARGIN_EMU or y + h > sh_emu - int(round(0.08 * EMU)):
            return False
        if _overlaps_any(box, others, pad=pad_emu):
            return False
        if arrow_shape is not None:
            ar_box = (x - gap_emu, y, arrow_w, int(arrow_shape.height))
            if _overlaps_any(ar_box, others, pad=pad_emu // 2):
                return False
        return True

    # 1. Try single line stepping font down from base_pt to _MIN_PREVIEW_PT
    for pt in range(base_pt, _MIN_PREVIEW_PT - 1, -1):
        w_in = units * pt / 70.0 + 0.30
        w_emu = int(round(w_in * EMU))
        box = candidate_box(w_emu, cur_h, cur_y)
        if len(new_text.splitlines()) <= 1 and box_valid(box):
            return True, pt, box, ("single_line" if pt == base_pt else f"shrunk_to_{pt}pt")

    # 2. Try 2-line wrap at _MIN_PREVIEW_PT..base_pt if vertical room permits
    for pt in range(min(base_pt, 18), _MIN_PREVIEW_PT - 1, -1):
        w_in = (units * 0.56) * pt / 70.0 + 0.40
        h_in = max(cur_h / EMU, 2.0 * pt * 1.40 / 72.0 + 0.08)
        w_emu, h_emu = int(round(w_in * EMU)), int(round(h_in * EMU))
        y_emu = min(cur_y, sh_emu - h_emu - int(round(0.18 * EMU)))
        box = candidate_box(w_emu, h_emu, y_emu)
        if sum(max(1, math.ceil(_line_units(line) * pt / (w_in * 70)))
               for line in new_text.split("\n")) <= 2 and box_valid(box):
            return True, pt, box, f"wrapped_2line_{pt}pt"

    return False, base_pt, _shape_box_emu(preview_shape), "overflow_or_collision"


# ---------------------------------------------------------------------------
# Indexing & legacy detection
# ---------------------------------------------------------------------------


def _collect_bound_shapes(prs: Presentation) -> dict[str, list[tuple[int, Any, dict[str, str]]]]:
    by_uid: dict[str, list[tuple[int, Any, dict[str, str]]]] = {}
    for s_idx, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            meta = read_binding(sh)
            if meta:
                by_uid.setdefault(meta["uid"], []).append((s_idx, sh, meta))
    return by_uid


def _has_any_bindings(prs: Presentation) -> bool:
    for slide in prs.slides:
        for sh in slide.shapes:
            if read_binding(sh) is not None:
                return True
    return False


def _detect_legacy_groups(prs: Presentation) -> dict[str, Any]:
    """Identify unambiguous legacy report/chart groups in un-annotated decks.

    Requires multi-signal corroboration (never name, text, or visibility alone):
    - Only runs on decks containing adjacent Morph transitions sharing `!!report_*` or `!!value_*` names.
    - Distinguishes offstage copies (strictly outside canvas by panel displacement matching adjacent size),
      on-slide previews (smaller lower-margin label adjacent to an arrow matching next slide's heading
      with sibling staged shapes), and unique visible sources.
    - Refuses to guess on ambiguous duplicates, missing sources, or conflicting replica texts.
    """
    sw_emu, sh_emu = int(prs.slide_width), int(prs.slide_height)
    slides = list(prs.slides)
    morph_edges: set[tuple[int, int]] = set()
    name_to_items: dict[str, list[tuple[int, Any, tuple[int, int, int, int], bool]]] = {}

    for s_idx, sl in enumerate(slides, 1):
        if s_idx > 1 and inspect_transition(sl).is_morph:
            morph_edges.add((s_idx - 1, s_idx))
        for sh in sl.shapes:
            nm = sh.name or ""
            if nm.startswith(("!!report_", "!!value_")):
                box = _shape_box_emu(sh)
                vis = _is_visible_on_slide(box, sw_emu, sh_emu)
                name_to_items.setdefault(nm, []).append((s_idx, sh, box, vis))

    # Only consider names that participate in at least one adjacent Morph transition
    candidates: dict[str, list[tuple[int, Any, tuple[int, int, int, int], bool]]] = {}
    for nm, items in name_to_items.items():
        if len(items) < 2:
            continue
        slide_set = {it[0] for it in items}
        if any((a, b) in morph_edges for a in slide_set for b in slide_set if b == a + 1):
            candidates[nm] = items

    groups: list[dict[str, Any]] = []
    conflicts: list[dict[str, Any]] = []

    # Helper: check if a visible shape is a lower-margin preview heading with an arrow beside it
    def _find_preview_arrow(slide, box: tuple[int, int, int, int]):
        x, y, w, h = box
        if y < int(sh_emu * 0.72):
            return None
        for other in slide.shapes:
            if not getattr(other, "has_text_frame", False):
                continue
            txt = _shape_text(other).strip()
            if txt not in _ARROW_TEXTS:
                continue
            ox, oy, ow, oh = _shape_box_emu(other)
            if abs(oy - y) <= int(0.15 * EMU) and 0 <= x - (ox + ow) <= int(0.45 * EMU):
                return other
        return None

    for nm, items in sorted(candidates.items()):
        offstage = [it for it in items if not it[3]]
        visible = [it for it in items if it[3]]

        # Separate lower-margin preview candidate from canonical visible shapes
        previews = []
        canon_visible = []
        for it in visible:
            s_idx, sh, box, _ = it
            arrow = _find_preview_arrow(slides[s_idx - 1], box)
            if arrow is not None:
                previews.append((it, arrow))
            else:
                canon_visible.append(it)

        if len(canon_visible) == 0:
            # Check if a preview exists without its canonical source
            conflicts.append(
                {
                    "code": "REPLICA_ORPHAN_SOURCE_DELETED",
                    "slide": items[0][0],
                    "name": nm,
                    "message": f"Legacy group '{nm}' has no visible canonical source on slides {[it[0] for it in items]}.",
                }
            )
            continue

        if len(canon_visible) > 1:
            conflicts.append(
                {
                    "code": "REPLICA_AMBIGUOUS_SOURCE",
                    "slide": canon_visible[0][0],
                    "name": nm,
                    "message": f"Legacy group '{nm}' has multiple visible canonical shapes on slides {[it[0] for it in canon_visible]}; cannot migrate safely.",
                }
            )
            continue

        src_s_idx, src_sh, src_box, _ = canon_visible[0]
        # Corroborate that every offstage replica matches source slide adjacency + width + axis alignment
        # (PowerPoint auto-recalculates textbox height on text edit while keeping width and anchor stable.)
        adj_ok = True
        for r_s_idx, _r_sh, r_box, _ in offstage:
            if tuple(sorted((r_s_idx, src_s_idx))) not in morph_edges:
                adj_ok = False
                break
            if abs(r_box[2] - src_box[2]) > int(0.15 * EMU):
                adj_ok = False
                break
            src_mid_y = src_box[1] + src_box[3] / 2
            rep_mid_y = r_box[1] + r_box[3] / 2
            if abs(r_box[0] - src_box[0]) > int(0.15 * EMU) and abs(rep_mid_y - src_mid_y) > int(0.50 * EMU):
                adj_ok = False
                break
        if not adj_ok:
            conflicts.append(
                {
                    "code": "REPLICA_AMBIGUOUS_SOURCE",
                    "slide": src_s_idx,
                    "name": nm,
                    "message": f"Legacy group '{nm}' offstage geometry/adjacency does not match source on slide {src_s_idx:02d}.",
                }
            )
            continue

        # Corroborate previews: must sit on src_s_idx - 1 (adjacent Morph) and be smaller than source
        valid_previews = []
        preview_ok = True
        for (p_s_idx, p_sh, p_box, _), arrow in previews:
            if p_s_idx != src_s_idx - 1 or (p_s_idx, src_s_idx) not in morph_edges:
                preview_ok = False
                break
            if p_box[3] > src_box[3] + int(0.05 * EMU):
                preview_ok = False
                break
            valid_previews.append((p_s_idx, p_sh, p_box, arrow))
        if not preview_ok:
            conflicts.append(
                {
                    "code": "REPLICA_AMBIGUOUS_SOURCE",
                    "slide": src_s_idx,
                    "name": nm,
                    "message": f"Legacy group '{nm}' preview does not match expected adjacent heading relation.",
                }
            )
            continue

        # Check whether replicas disagree with each other (possible manual edit or bidirectional conflict)
        src_txt = _shape_text(src_sh)
        rep_texts = [_shape_text(r[1]) for r in offstage] + [_shape_text(p[1]) for p in valid_previews]
        if len(set(rep_texts)) > 1:
            conflicts.append(
                {
                    "code": "REPLICA_BIDIRECTIONAL_CONFLICT",
                    "slide": src_s_idx,
                    "name": nm,
                    "message": f"Legacy group '{nm}' has conflicting replica texts {sorted(set(rep_texts))!r} (source={src_txt!r}).",
                }
            )
            continue

        groups.append(
            {
                "name": nm,
                "source": (src_s_idx, src_sh, src_box),
                "offstage": offstage,
                "previews": valid_previews,
            }
        )

    # Detect legacy chart bars paired with !!value_* sources on the same slide
    charts: list[dict[str, Any]] = []
    for s_idx, sl in enumerate(slides, 1):
        val_shapes = [
            sh for sh in sl.shapes
            if (sh.name or "").startswith("!!value_")
            and _is_visible_on_slide(_shape_box_emu(sh), sw_emu, sh_emu)
            and (read_binding(sh) or {}).get("role") != "preview"
        ]
        if len(val_shapes) < 2:
            continue
        parsed = [(sh, _parse_single_number(_shape_text(sh))) for sh in val_shapes]
        # Find thin horizontal bars positioned just left of each value label
        bar_rects = []
        for sh in sl.shapes:
            if getattr(sh, "has_text_frame", False) and (_shape_text(sh) or "").strip():
                continue
            bx, by, bw, bh = _shape_box_emu(sh)
            if not _is_visible_on_slide((bx, by, bw, bh), sw_emu, sh_emu):
                continue
            if 0.04 * EMU <= bh <= 0.35 * EMU and bw >= 0.05 * EMU and (sh.name or "").startswith(("Rectangle", "Rounded Rectangle", "chart_bar", "!!report_", "!!bar_")):
                bar_rects.append((sh, (bx, by, bw, bh)))
        if len(bar_rects) != len(val_shapes):
            continue
        if any(p is None for _, p in parsed):
            conflicts.append(
                {
                    "code": "CHART_DATA_GRAPHIC_MISMATCH",
                    "slide": s_idx,
                    "name": val_shapes[0].name,
                    "message": f"Slide {s_idx:02d} chart value text cannot be parsed as finite nonnegative numbers.",
                }
            )
            continue
        # Match each value shape vertically to its bar
        pairs = []
        used_bars = set()
        ok_match = True
        for vsh, (val, unit) in parsed:
            vx, vy, vw, vh = _shape_box_emu(vsh)
            best = None
            for bi, (bsh, (bx, by, bw, bh)) in enumerate(bar_rects):
                if bi in used_bars:
                    continue
                if bx < vx and vy <= by <= vy + vh + int(0.3 * EMU):
                    dist = abs((by + bh / 2) - (vy + vh / 2))
                    if best is None or dist < best[0]:
                        best = (dist, bi, bsh, (bx, by, bw, bh))
            if best is None:
                ok_match = False
                break
            used_bars.add(best[1])
            pairs.append((vsh, val, unit, best[2], best[3]))
        if not ok_match or len(pairs) != len(val_shapes):
            continue
        # Check current bar width consistency against numeric values before binding!
        peak = max(p[1] for p in pairs)
        if peak <= 0:
            continue
        max_bw = max(p[4][2] for p in pairs)
        consistent = True
        for _, val, _, _, (_, _, bw, _) in pairs:
            expected_ratio = val / peak
            actual_ratio = bw / max_bw if max_bw else 0.0
            if abs(expected_ratio - actual_ratio) > 0.03:
                consistent = False
                break
        if not consistent or len({p[2] for p in pairs}) != 1:
            conflicts.append(
                {
                    "code": "CHART_DATA_GRAPHIC_MISMATCH",
                    "slide": s_idx,
                    "name": pairs[0][0].name,
                    "message": f"Slide {s_idx:02d} chart bar lengths do not match current numeric values without an existing binding; refusing to guess.",
                }
            )
            continue
        charts.append({"slide": s_idx, "pairs": pairs, "bar_base_x": min(p[4][0] for p in pairs), "bar_max_w": max_bw})

    # Re-gate legacy return only when both groups and charts and conflicts are empty
    return {"groups": groups, "conflicts": conflicts, "charts": charts}


# ---------------------------------------------------------------------------
# Public inspection & sync API
# ---------------------------------------------------------------------------


def _evaluate_bound_deck(prs: Presentation) -> dict[str, Any]:
    """Read-only evaluation of a deck that already contains replica binding metadata."""
    sw_emu, sh_emu = int(prs.slide_width), int(prs.slide_height)
    slides = list(prs.slides)
    by_uid = _collect_bound_shapes(prs)

    sources_by_uid: dict[str, list[tuple[int, Any, dict[str, str]]]] = {}
    replicas: list[tuple[int, Any, dict[str, str]]] = []
    arrows_by_uid: dict[str, tuple[int, Any, dict[str, str]]] = {}
    chart_sources: dict[str, list[tuple[int, Any, dict[str, str]]]] = {}
    chart_bars: dict[str, list[tuple[int, Any, dict[str, str]]]] = {}

    for uid, entries in by_uid.items():
        for s_idx, sh, meta in entries:
            role = meta.get("role")
            if role == "source":
                sources_by_uid.setdefault(uid, []).append((s_idx, sh, meta))
                if meta.get("chartGroup"):
                    chart_sources.setdefault(meta["chartGroup"], []).append((s_idx, sh, meta))
            elif role == "preview_arrow":
                arrows_by_uid[uid] = (s_idx, sh, meta)
            elif role in ("offstage", "preview", "chart_bar"):
                replicas.append((s_idx, sh, meta))
                if role == "chart_bar" and meta.get("chartGroup"):
                    chart_bars.setdefault(meta["chartGroup"], []).append((s_idx, sh, meta))

    findings: list[dict[str, Any]] = []
    sync_actions: list[dict[str, Any]] = []
    in_sync_count = 0

    def add_finding(code: str, severity: str, slide_num: int | None, msg: str, shapes=None, autofixable=False):
        findings.append(
            {
                "code": code,
                "severity": severity,
                "certainty": "deterministic",
                "slide": slide_num,
                "message": msg,
                "shapes": shapes or [],
                "autofixable": autofixable,
            }
        )

    # Check duplicated sources (e.g. user duplicated a slide)
    bad_source_uids: set[str] = set()
    for uid, srcs in sources_by_uid.items():
        if len(srcs) > 1:
            bad_source_uids.add(uid)
            add_finding(
                "REPLICA_DUPLICATE_SOURCE",
                "warning",
                srcs[0][0],
                f"Source binding '{uid}' appears {len(srcs)} times (slides {[s[0] for s in srcs]}), likely from duplicating a slide; sync paused to protect user edits.",
                shapes=[s[1].name for s in srcs],
            )

    # Check chart groups first so invalid numbers / edited bars block bar updates cleanly
    invalid_chart_groups: set[str] = set()
    chart_targets: dict[str, dict[str, int]] = {}  # chart_group -> {src_uid: width_emu}
    bound_chart_slides: set[int] = set()
    for cg in chart_sources.keys() - chart_bars.keys():
        invalid_chart_groups.add(cg)
        add_finding("CHART_DATA_GRAPHIC_MISMATCH", "warning", chart_sources[cg][0][0],
                    "All bound bars are missing. Cannot safely reconstruct this chart.")
    for cg, bars in chart_bars.items():
        for bs_idx, _, _ in bars:
            bound_chart_slides.add(bs_idx)
        srcs = chart_sources.get(cg, [])
        if any(s[2]["uid"] in bad_source_uids for s in srcs):
            invalid_chart_groups.add(cg)
            continue
        if not srcs:
            invalid_chart_groups.add(cg)
            add_finding(
                "REPLICA_ORPHAN_SOURCE_DELETED",
                "warning",
                bars[0][0],
                f"Chart group '{cg}' has no source value shapes.",
                shapes=[b[1].name for b in bars],
            )
            continue
        # Check if any bar was manually edited
        bar_edited = False
        for bs_idx, bsh, bmeta in bars:
            cur_bh = _shape_content_hash(bsh)
            if cur_bh != bmeta.get("repHash") or _moved(bsh, bmeta, "rep"):
                bar_edited = True
                add_finding(
                    "CHART_DATA_GRAPHIC_MISMATCH",
                    "warning",
                    bs_idx,
                    f"Slide {bs_idx:02d}: chart bar '{bsh.name}' geometry/style was edited manually; refusing to overwrite or guess values.",
                    shapes=[bsh.name],
                )
        if bar_edited:
            invalid_chart_groups.add(cg)
            continue
        parsed_vals: dict[str, float] = {}
        units = {m["unit"] for _, _, m in bars if "unit" in m}
        parse_ok = True
        for ss_idx, ssh, smeta in srcs:
            pv = _parse_single_number(_shape_text(ssh))
            if pv is None:
                parse_ok = False
                add_finding(
                    "CHART_DATA_GRAPHIC_MISMATCH",
                    "warning",
                    ss_idx,
                    f"Slide {ss_idx:02d}: chart value '{_shape_text(ssh)!r}' on '{ssh.name}' is not a single nonnegative number; refusing to guess bar length.",
                    shapes=[ssh.name],
                )
            else:
                parsed_vals[smeta["uid"]] = pv[0]
                units.add(pv[1])
        if (len(units) > 1 or len(bars) != len(srcs)
                or {m.get("sourceUid") for _, _, m in bars} != {m["uid"] for _, _, m in srcs}
                or len({s for s, _, _ in bars + srcs}) != 1):
            add_finding("CHART_DATA_GRAPHIC_MISMATCH", "warning", bars[0][0],
                        "Chart units or value/bar bindings disagree. Check the source before syncing.")
            parse_ok = False
        if not parse_ok:
            invalid_chart_groups.add(cg)
            continue
        peak = max(parsed_vals.values(), default=0.0)
        targets: dict[str, int] = {}
        for _, _, bmeta in bars:
            suid = bmeta.get("sourceUid", "")
            max_w = int(bmeta.get("barMaxWEmu", 0))
            val = parsed_vals.get(suid)
            if val is None or max_w <= 0:
                invalid_chart_groups.add(cg)
                add_finding(
                    "CHART_DATA_GRAPHIC_MISMATCH",
                    "warning",
                    None,
                    f"Chart group '{cg}' is missing source value for bar '{bmeta.get('uid')}'.",
                )
                break
            targets[suid] = max(_MIN_BAR_WIDTH_EMU, round(max_w * (val / peak)) if peak else 0)
        else:
            chart_targets[cg] = targets

    # Also detect unbound legacy chart bars on slides that already carry bound text/value groups
    for s_idx, sl in enumerate(slides, 1):
        if s_idx in bound_chart_slides:
            continue
        val_shapes = [
            sh for sh in sl.shapes
            if (sh.name or "").startswith("!!value_")
            and _is_visible_on_slide(_shape_box_emu(sh), sw_emu, sh_emu)
            and (read_binding(sh) or {}).get("role") != "preview"
        ]
        if len(val_shapes) < 2:
            continue
        bar_rects = []
        for sh in sl.shapes:
            if getattr(sh, "has_text_frame", False) and (_shape_text(sh) or "").strip():
                continue
            bx, by, bw, bh = _shape_box_emu(sh)
            if not _is_visible_on_slide((bx, by, bw, bh), sw_emu, sh_emu):
                continue
            if 0.04 * EMU <= bh <= 0.35 * EMU and bw >= 0.05 * EMU and (sh.name or "").startswith(("Rectangle", "Rounded Rectangle", "chart_bar", "!!report_", "!!bar_")):
                bar_rects.append((sh, (bx, by, bw, bh)))
        if len(bar_rects) != len(val_shapes):
            continue
        parsed = [(sh, _parse_single_number(_shape_text(sh))) for sh in val_shapes]
        if any(p is None for _, p in parsed):
            add_finding(
                "CHART_DATA_GRAPHIC_MISMATCH",
                "warning",
                s_idx,
                f"Slide {s_idx:02d} chart value text cannot be parsed as finite nonnegative numbers.",
                shapes=[val_shapes[0].name],
            )
            continue
        pairs = []
        used_bars: set[int] = set()
        ok_match = True
        for vsh, (val, unit) in parsed:
            vx, vy, vw, vh = _shape_box_emu(vsh)
            best = None
            for bi, (bsh, (bx, by, bw, bh)) in enumerate(bar_rects):
                if bi in used_bars:
                    continue
                if bx < vx and vy <= by <= vy + vh + int(0.3 * EMU):
                    dist = abs((by + bh / 2) - (vy + vh / 2))
                    if best is None or dist < best[0]:
                        best = (dist, bi, bsh, (bx, by, bw, bh))
            if best is None:
                ok_match = False
                break
            used_bars.add(best[1])
            pairs.append((vsh, val, unit, best[2], best[3]))
        if not ok_match or len(pairs) != len(val_shapes):
            continue
        peak = max(p[1] for p in pairs)
        if peak <= 0:
            continue
        max_bw = max(p[4][2] for p in pairs)
        for _, val, _, _, (_, _, bw, _) in pairs:
            expected_ratio = val / peak
            actual_ratio = bw / max_bw if max_bw else 0.0
            if abs(expected_ratio - actual_ratio) > 0.03:
                add_finding(
                    "CHART_DATA_GRAPHIC_MISMATCH",
                    "warning",
                    s_idx,
                    f"Slide {s_idx:02d} chart bar lengths do not match current numeric values without an existing binding; refusing to guess.",
                    shapes=[pairs[0][0].name],
                )
                break

    # Evaluate every replica
    for r_s_idx, r_sh, r_meta in replicas:
        role = r_meta["role"]
        src_uid = r_meta.get("sourceUid", "")
        if src_uid in bad_source_uids:
            continue
        srcs = sources_by_uid.get(src_uid, [])
        if not srcs and role == "offstage":
            previews = [e for e in by_uid.get(src_uid, []) if e[2].get("role") == "preview"]
            if len(previews) == 1:
                # A hand edit to a preview is a conflict, never a new source.
                _, preview, meta = previews[0]
                if _shape_preview_text_hash(preview) != meta.get("repHash"):
                    continue
                srcs = previews
        if not srcs:
            # Allow offstage replicas of a chart_bar (sourceUid points to the chart_bar's uid)
            srcs = [entry for entry in by_uid.get(src_uid, []) if entry[2].get("role") in ("source", "chart_bar")]
        if not srcs:
            add_finding(
                "REPLICA_ORPHAN_SOURCE_DELETED",
                "warning",
                r_s_idx,
                f"Slide {r_s_idx:02d}: replica '{r_sh.name}' ({role}) lost its source object '{src_uid}'; left untouched.",
                shapes=[r_sh.name],
            )
            continue
        src_s_idx, src_sh, src_meta = srcs[0]
        if src_meta.get("chartGroup") in invalid_chart_groups:
            continue

        # Check adjacency & Morph continuity (for cross-slide replicas)
        if role in ("offstage", "preview"):
            if abs(r_s_idx - src_s_idx) != 1:
                add_finding(
                    "REPLICA_ADJACENCY_BROKEN",
                    "warning",
                    r_s_idx,
                    f"Slide {r_s_idx:02d}: replica '{r_sh.name}' is no longer adjacent to source on Slide {src_s_idx:02d} (slide inserted or reordered).",
                    shapes=[r_sh.name, src_sh.name],
                )
                continue
            hi_idx = max(r_s_idx, src_s_idx)
            if not inspect_transition(slides[hi_idx - 1]).is_morph:
                add_finding(
                    "REPLICA_ADJACENCY_BROKEN",
                    "warning",
                    hi_idx,
                    f"Slides {hi_idx - 1:02d}->{hi_idx:02d}: Morph transition missing between source and replica '{r_sh.name}'.",
                    shapes=[r_sh.name, src_sh.name],
                )
                continue
            if src_sh.name != r_sh.name:
                add_finding("REPLICA_NAME_CONFLICT", "warning", r_s_idx,
                            "A linked shape was renamed. Review the Morph pair before syncing.",
                            shapes=[src_sh.name, r_sh.name])
                continue

        if role == "offstage":
            cur_src = _shape_content_hash(src_sh)
            cur_rep = _shape_content_hash(r_sh)
            src_changed = cur_src != r_meta.get("srcHash") or _moved(src_sh, r_meta, "src")
            rep_changed = cur_rep != r_meta.get("repHash") or _moved(r_sh, r_meta, "rep")
            if not src_changed and not rep_changed:
                in_sync_count += 1
                continue
            if src_changed and rep_changed:
                add_finding(
                    "REPLICA_BIDIRECTIONAL_CONFLICT",
                    "warning",
                    r_s_idx,
                    f"Slide {r_s_idx:02d}: both source (Slide {src_s_idx:02d}) and offstage replica '{r_sh.name}' changed; refusing to overwrite.",
                    shapes=[src_sh.name, r_sh.name],
                )
                continue
            if rep_changed:
                add_finding(
                    "REPLICA_MANUALLY_EDITED",
                    "warning",
                    r_s_idx,
                    f"Slide {r_s_idx:02d}: offstage replica '{r_sh.name}' was manually edited; refusing to overwrite.",
                    shapes=[r_sh.name],
                )
                continue
            # Slide-local relationship IDs cannot be copied to another slide.
            if src_sh._element.xpath("./p:txBody//*[@r:id]") or r_sh._element.xpath("./p:txBody//*[@r:id]"):
                add_finding("REPLICA_LINK_CONFLICT", "warning", r_s_idx,
                            "Linked text needs a manual check before copying across slides.",
                            shapes=[src_sh.name, r_sh.name])
                continue
            add_finding(
                "STALE_REPLICA_DRIFT",
                "warning",
                r_s_idx,
                f"Slide {r_s_idx:02d}: offstage replica '{r_sh.name}' is stale vs source on Slide {src_s_idx:02d}.",
                shapes=[src_sh.name, r_sh.name],
                autofixable=True,
            )
            sync_actions.append(
                {
                    "action": "sync_offstage",
                    "src_slide": src_s_idx,
                    "rep_slide": r_s_idx,
                    "src": src_sh,
                    "rep": r_sh,
                    "meta": r_meta,
                }
            )

        elif role == "preview":
            cur_src = _shape_content_hash(src_sh, include_geometry=False, text_only=True)
            cur_rep = _shape_preview_text_hash(r_sh)
            src_changed = cur_src != r_meta.get("srcHash")
            rep_changed = cur_rep != r_meta.get("repHash")
            if not src_changed and not rep_changed:
                in_sync_count += 1
                continue
            if src_changed and rep_changed:
                add_finding(
                    "REPLICA_BIDIRECTIONAL_CONFLICT",
                    "warning",
                    r_s_idx,
                    f"Slide {r_s_idx:02d}: both source (Slide {src_s_idx:02d}) and preview '{r_sh.name}' changed; refusing to overwrite.",
                    shapes=[src_sh.name, r_sh.name],
                )
                continue
            if rep_changed:
                add_finding(
                    "REPLICA_MANUALLY_EDITED",
                    "warning",
                    r_s_idx,
                    f"Slide {r_s_idx:02d}: preview '{r_sh.name}' was manually edited; refusing to overwrite.",
                    shapes=[r_sh.name],
                )
                continue
            arrow_entry = arrows_by_uid.get(r_meta.get("arrowUid", ""))
            arrow_sh = arrow_entry[1] if (arrow_entry and arrow_entry[0] == r_s_idx) else None
            new_text = _shape_text(src_sh)
            ok, pt, box, note = _reflow_preview(
                r_sh, new_text, r_meta, slides[r_s_idx - 1], sw_emu, sh_emu, arrow_shape=arrow_sh
            )
            if not ok:
                add_finding(
                    "PREVIEW_OVERFLOW_CONFLICT",
                    "warning",
                    r_s_idx,
                    f"Slide {r_s_idx:02d}: updated text '{new_text[:30]}' cannot fit preview '{r_sh.name}' without overflow or overlap; left unchanged.",
                    shapes=[src_sh.name, r_sh.name],
                )
                continue
            add_finding(
                "STALE_REPLICA_DRIFT",
                "warning",
                r_s_idx,
                f"Slide {r_s_idx:02d}: preview '{r_sh.name}' is stale vs source on Slide {src_s_idx:02d} ({note}).",
                shapes=[src_sh.name, r_sh.name],
                autofixable=True,
            )
            sync_actions.append(
                {
                    "action": "sync_preview",
                    "src_slide": src_s_idx,
                    "rep_slide": r_s_idx,
                    "src": src_sh,
                    "rep": r_sh,
                    "meta": r_meta,
                    "arrow": arrow_sh,
                    "pt": pt,
                    "box": box,
                    "note": note,
                }
            )

        elif role == "chart_bar":
            cg = r_meta.get("chartGroup", "")
            if cg in invalid_chart_groups:
                continue
            target_w = chart_targets.get(cg, {}).get(src_uid)
            cur_src = _shape_content_hash(src_sh, include_geometry=False, text_only=True)
            if target_w is None:
                continue
            cur_w = int(r_sh.width)
            if cur_src == r_meta.get("srcHash") and abs(cur_w - target_w) <= 100:
                in_sync_count += 1
                continue
            add_finding(
                "STALE_REPLICA_DRIFT",
                "warning",
                r_s_idx,
                f"Slide {r_s_idx:02d}: chart bar '{r_sh.name}' width needs update for value '{_shape_text(src_sh).strip()}'.",
                shapes=[src_sh.name, r_sh.name],
                autofixable=True,
            )
            sync_actions.append(
                {
                    "action": "sync_chart_bar",
                    "src_slide": src_s_idx,
                    "rep_slide": r_s_idx,
                    "src": src_sh,
                    "rep": r_sh,
                    "meta": r_meta,
                    "target_w": target_w,
                }
            )

    return {
        "mode": "bound",
        "bound_shapes": sum(len(v) for v in by_uid.values()),
        "in_sync": in_sync_count,
        "stale_count": len(sync_actions),
        "conflict_count": sum(1 for f in findings if f["code"] != "STALE_REPLICA_DRIFT"),
        "findings": findings,
        "sync_actions": sync_actions,
    }


def inspect_replicas(prs: Presentation) -> dict[str, Any]:
    """Read-only inspection of replica bindings, stale drift, conflicts, or legacy migratable decks."""
    if _has_any_bindings(prs):
        res = _evaluate_bound_deck(prs)
        return {k: v for k, v in res.items() if k != "sync_actions"}

    legacy = _detect_legacy_groups(prs)
    findings: list[dict[str, Any]] = []
    for cf in legacy["conflicts"]:
        findings.append(
            {
                "code": cf["code"],
                "severity": "warning",
                "certainty": "deterministic",
                "slide": cf["slide"],
                "message": cf["message"],
                "shapes": [cf["name"]],
                "autofixable": False,
            }
        )
    stale_legacy = 0
    for grp in legacy["groups"]:
        src_s_idx, src_sh, _ = grp["source"]
        src_txt = _shape_text(src_sh)
        for r_s_idx, r_sh, _box, _vis in grp["offstage"]:
            if _shape_text(r_sh) != src_txt:
                stale_legacy += 1
                findings.append(
                    {
                        "code": "STALE_REPLICA_DRIFT",
                        "severity": "warning",
                        "certainty": "deterministic",
                        "slide": r_s_idx,
                        "message": f"Slide {r_s_idx:02d}: legacy offstage copy '{r_sh.name}' differs from Slide {src_s_idx:02d} source.",
                        "shapes": [src_sh.name, r_sh.name],
                        "autofixable": True,
                    }
                )
        for p_s_idx, p_sh, _, _ in grp["previews"]:
            if _shape_text(p_sh) != src_txt:
                stale_legacy += 1
                findings.append(
                    {
                        "code": "STALE_REPLICA_DRIFT",
                        "severity": "warning",
                        "certainty": "deterministic",
                        "slide": p_s_idx,
                        "message": f"Slide {p_s_idx:02d}: legacy preview '{p_sh.name}' differs from Slide {src_s_idx:02d} source.",
                        "shapes": [src_sh.name, p_sh.name],
                        "autofixable": True,
                    }
                )
    if legacy["groups"] and stale_legacy == 0:
        findings.append(
            {
                "code": "LEGACY_REPLICAS_UNBOUND",
                "severity": "info",
                "certainty": "deterministic",
                "slide": legacy["groups"][0]["source"][0],
                "message": f"Detected {len(legacy['groups'])} legacy report group(s) eligible for one-shot binding migration.",
                "shapes": [g["name"] for g in legacy["groups"][:6]],
                "autofixable": True,
            }
        )
    return {
        "mode": "legacy" if (legacy["groups"] or legacy["conflicts"]) else "none",
        "bound_shapes": 0,
        "legacy_groups": len(legacy["groups"]),
        "legacy_charts": len(legacy["charts"]),
        "in_sync": 0,
        "stale_count": stale_legacy,
        "conflict_count": len(legacy["conflicts"]),
        "findings": findings,
    }


def sync_replicas(prs: Presentation) -> list[dict[str, Any]]:
    """Deterministically bind unambiguous legacy groups and sync stale replicas in place.

    Returns a structured list of changes performed (empty when already in sync or nothing to do).
    """
    sw_emu, sh_emu = int(prs.slide_width), int(prs.slide_height)
    changes: list[dict[str, Any]] = []

    if not _has_any_bindings(prs):
        legacy = _detect_legacy_groups(prs)
        if not legacy["groups"] and not legacy["charts"]:
            return []
        # Migrate unambiguous legacy charts FIRST so chart bars keep role="chart_bar"
        # and adjacent offstage bar replicas bind to each bar's bar_... UID.
        for cg_i, ch in enumerate(legacy["charts"], 1):
            cg_name = f"legacy_chart_{ch['slide']}_{cg_i}"
            for vsh, _val, _unit, bsh, _bbox in ch["pairs"]:
                bind_chart_bar(
                    vsh,
                    bsh,
                    chart_group=cg_name,
                    bar_base_x_emu=ch["bar_base_x"],
                    bar_max_w_emu=ch["bar_max_w"],
                )
                changes.append(
                    {
                        "type": "legacy_migrate_chart_bar",
                        "slide": ch["slide"],
                        "shape": bsh.name,
                        "source": vsh.name,
                    }
                )
        # Migrate unambiguous legacy groups once
        for grp in legacy["groups"]:
            src_s_idx, src_sh, src_box = grp["source"]
            src_uid = ensure_source_binding(src_sh)
            changes.append(
                {
                    "type": "legacy_migrate_source",
                    "slide": src_s_idx,
                    "shape": src_sh.name,
                    "uid": src_uid,
                }
            )
            # Record replica hashes matching the *current* replica before syncing so stale drift is detected accurately
            src_hash_old = _shape_content_hash(src_sh)
            for r_s_idx, r_sh, r_box, _vis in grp["offstage"]:
                dx, dy = r_box[0] - src_box[0], r_box[1] - src_box[1]
                rep_uid = _new_uid("off")
                is_stale = _shape_text(r_sh) != _shape_text(src_sh)
                write_binding(
                    r_sh,
                    {
                        "uid": rep_uid,
                        "role": "offstage",
                        "sourceUid": src_uid,
                        "dxEmu": dx,
                        "dyEmu": dy,
                        "srcHash": "" if is_stale else src_hash_old,
                        "repHash": _shape_content_hash(r_sh),
                        **_position(src_sh, "src"),
                        **_position(r_sh, "rep"),
                    },
                )
            for p_s_idx, p_sh, p_box, arrow_sh in grp["previews"]:
                base_pt = 22
                if p_sh.has_text_frame and p_sh.text_frame.paragraphs and p_sh.text_frame.paragraphs[0].runs:
                    rsz = p_sh.text_frame.paragraphs[0].runs[0].font.size
                    if rsz is not None:
                        base_pt = max(_MIN_PREVIEW_PT, int(round(rsz.pt)))
                side = "right" if p_box[0] + p_box[2] > sw_emu * 0.65 else "left"
                edge = (p_box[0] + p_box[2]) if side == "right" else p_box[0]
                is_stale = _shape_text(p_sh) != _shape_text(src_sh)
                rep_uid = bind_preview_replica(
                    src_sh,
                    p_sh,
                    anchor_side=side,
                    anchor_edge_emu=edge,
                    max_w_emu=int(round(sw_emu * 0.55)),
                    base_pt=base_pt,
                    arrow_shape=arrow_sh,
                )
                if is_stale:
                    _update_binding(p_sh, srcHash="")

    def ordered_actions():
        # A bar can itself be a source. Re-evaluate its children after sizing
        # so they go through the same conflict and adjacency checks as text.
        actions = _evaluate_bound_deck(prs)["sync_actions"]
        parents = [a for a in actions if a["action"] in ("sync_chart_bar", "sync_preview")]
        if parents:
            yield from parents
            actions = _evaluate_bound_deck(prs)["sync_actions"]
        yield from (a for a in actions if a["action"] == "sync_offstage")

    for act in ordered_actions():
        kind = act["action"]
        src_sh, rep_sh, meta = act["src"], act["rep"], act["meta"]
        if kind == "sync_offstage":
            old_txt = _shape_text(rep_sh)
            if getattr(src_sh, "has_text_frame", False) and getattr(rep_sh, "has_text_frame", False):
                _copy_txbody(src_sh, rep_sh)
            if not _shape_text(src_sh).strip():
                _copy_fill_line(src_sh, rep_sh)
            sx, sy, sw, sh = _shape_box_emu(src_sh)
            dx = int(meta.get("dxEmu", int(rep_sh.left) - sx))
            dy = int(meta.get("dyEmu", int(rep_sh.top) - sy))
            nx, ny, ndx, ndy = _keep_offstage(sx + dx, sy + dy, sw, sh, dx, dy, sw_emu, sh_emu)
            rep_sh.left, rep_sh.top = Emu(nx), Emu(ny)
            rep_sh.width, rep_sh.height = Emu(sw), Emu(sh)
            rep_sh.rotation = float(getattr(src_sh, "rotation", 0.0) or 0.0)
            new_src_h = _shape_content_hash(src_sh)
            new_rep_h = _shape_content_hash(rep_sh)
            _update_binding(rep_sh, dxEmu=ndx, dyEmu=ndy, srcHash=new_src_h, repHash=new_rep_h,
                            **_position(src_sh, "src"), **_position(rep_sh, "rep"))
            if (read_binding(src_sh) or {}).get("role") == "source":
                _update_binding(src_sh, srcHash=new_src_h)
            changes.append(
                {
                    "type": "sync_offstage",
                    "src_slide": act["src_slide"],
                    "rep_slide": act["rep_slide"],
                    "shape": rep_sh.name,
                    "old_text": old_txt,
                    "new_text": _shape_text(rep_sh),
                }
            )
        elif kind == "sync_preview":
            old_txt = _shape_text(rep_sh)
            new_txt = _shape_text(src_sh)
            _set_preview_text_preserve_style(rep_sh, new_txt, act["pt"], src_shape=src_sh)
            nx, ny, nw, nh = act["box"]
            rep_sh.left, rep_sh.top, rep_sh.width, rep_sh.height = Emu(nx), Emu(ny), Emu(nw), Emu(nh)
            arrow_sh = act.get("arrow")
            if arrow_sh is not None:
                ar_meta = read_binding(arrow_sh) or {}
                gap = int(ar_meta.get("gapEmu", int(round(0.56 * EMU))))
                arrow_sh.left = Emu(nx - gap)
                arrow_sh.top = Emu(ny)
            new_src_h = _shape_content_hash(src_sh, include_geometry=False, text_only=True)
            new_rep_h = _shape_preview_text_hash(rep_sh)
            _update_binding(rep_sh, srcHash=new_src_h, repHash=new_rep_h)
            changes.append(
                {
                    "type": "sync_preview",
                    "src_slide": act["src_slide"],
                    "rep_slide": act["rep_slide"],
                    "shape": rep_sh.name,
                    "old_text": old_txt,
                    "new_text": new_txt,
                    "note": act["note"],
                    "pt": act["pt"],
                }
            )
        elif kind == "sync_chart_bar":
            old_w = int(rep_sh.width)
            target_w = int(act["target_w"])
            rep_sh.width = Emu(target_w)
            new_src_h = _shape_content_hash(src_sh, include_geometry=False, text_only=True)
            new_rep_h = _shape_content_hash(rep_sh)
            _update_binding(rep_sh, srcHash=new_src_h, repHash=new_rep_h)
            changes.append(
                {
                    "type": "sync_chart_bar",
                    "src_slide": act["src_slide"],
                    "rep_slide": act["rep_slide"],
                    "shape": rep_sh.name,
                    "source": src_sh.name,
                    "old_width_in": round(old_w / EMU, 4),
                    "new_width_in": round(int(rep_sh.width) / EMU, 4),
                    "value": _shape_text(src_sh).strip(),
                }
            )

    return changes


def format_change_lines(changes: list[dict[str, Any]]) -> list[str]:
    """Convert structured replica sync change records to concise human-readable log lines."""
    lines = []
    for ch in changes:
        t = ch.get("type")
        if t == "legacy_migrate_source":
            lines.append(f"Slide {ch['slide']:02d}: migrated legacy source '{ch['shape']}' ({ch['uid']})")
        elif t == "legacy_migrate_chart_bar":
            lines.append(f"Slide {ch['slide']:02d}: bound legacy chart bar '{ch['shape']}' -> '{ch['source']}'")
        elif t == "sync_offstage":
            if "old_text" in ch:
                lines.append(f"Slide {ch['rep_slide']:02d}: synced offstage '{ch['shape']}' from Slide {ch['src_slide']:02d} ('{ch['old_text'][:20]}' -> '{ch['new_text'][:20]}')")
            else:
                lines.append(f"Slide {ch['rep_slide']:02d}: synced offstage shape '{ch['shape']}' from Slide {ch['src_slide']:02d}")
        elif t == "sync_preview":
            lines.append(f"Slide {ch['rep_slide']:02d}: synced preview '{ch['shape']}' from Slide {ch['src_slide']:02d} ({ch['note']})")
        elif t == "sync_chart_bar":
            lines.append(f"Slide {ch['rep_slide']:02d}: updated chart bar '{ch['shape']}' ({ch['old_width_in']}in -> {ch['new_width_in']}in for {ch['value']})")
    return lines


def main() -> None:
    ap = argparse.ArgumentParser(description="Inspect or sync cross-slide editable replicas without touching the input.")
    ap.add_argument("pptx", type=Path, help="Input .pptx file (read-only)")
    ap.add_argument("--out-dir", type=Path, default=None, help="Output folder for synced copy and report")
    ap.add_argument("--check-only", action="store_true", help="Inspect only; write no files")
    args = ap.parse_args()

    src = args.pptx.resolve()
    if not src.is_file():
        print(json.dumps({"error": f"File not found: {src}"}, ensure_ascii=False))
        sys.exit(1)

    prs = Presentation(str(src))
    info = inspect_replicas(prs)
    if args.check_only:
        print(json.dumps(info, indent=2, ensure_ascii=False))
        sys.exit(0)

    out_dir = (args.out_dir or (src.parent / f"{src.stem}_synced_{datetime.now(timezone.utc).strftime('%Y%m%d_%H%M%S')}")).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    dst = out_dir / f"{src.stem}_synced.pptx"
    shutil.copy2(src, dst)
    prs_copy = Presentation(str(dst))
    changes = sync_replicas(prs_copy)
    if changes:
        prs_copy.save(str(dst))
    report = {
        "input_pptx": str(src),
        "output_pptx": str(dst) if changes else str(src),
        "changes_count": len(changes),
        "changes": changes,
        "post_sync": inspect_replicas(prs_copy),
    }
    (out_dir / "replica_sync_changes.json").write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
    print(json.dumps(report, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
