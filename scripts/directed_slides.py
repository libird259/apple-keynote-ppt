"""Render a content-driven storyboard using native text, shapes and intact user pictures."""

from __future__ import annotations

import math
import re
import unicodedata
from copy import deepcopy
from pathlib import Path
from typing import Any

from PIL import Image
from pptx.util import Emu, Inches, Pt

from . import prism, prism_focus, prism_glass
from .crop_motion import classify, window
from .exceptions import InvalidParameterError
from .layout_candidates import (
    distance_paced_duration_ms,
    is_contrast_pair,
    is_numeric_hero_title,
    is_parallel_short_items,
    parse_lead_detail_points,
    parse_ordered_steps,
    select_deck_layouts,
)
from .layout_evidence import stamp_layout
from .morph_engine import mark_cut_intent, set_slide_dwell
from .motif_adapters import _ensure_group_clear, _sh_obb, exec_inline_metric_relay, split_inline_quantity_shape
from .motif_choreographer import select_and_execute_photo_edge, select_and_execute_text_edge
from .picture_moves import picture_cover, validate_picture
from .replica_sync import (
    bind_chart_bar,
    bind_offstage_replica,
    bind_preview_replica,
    ensure_source_binding,
    read_binding,
)
from .semantic_relay import as_serializable_dict, match_adjacent_slides


def _paired_captions(metrics, points, width):
    """Pair explicit values one-to-one, or keep ambiguous prose in a full-width block."""
    if len(points) != len(metrics) or any(_required_height(p, width, 18) > 2.15 for p in points):
        return None
    if not any(re.search(r"\d", p) for p in points):
        return points
    mapping = {}
    for line in points:
        hits = [idx for idx, metric in enumerate(metrics) if metric.strip() and re.search(
            r"(?<![\d.+-])" + r"\s*".join(map(re.escape, metric.split())) + r"(?![.\dA-Za-z])", line
        )]
        if len(hits) != 1 or hits[0] in mapping:
            return None
        mapping[hits[0]] = line
    return [mapping[i] for i in range(len(metrics))]


def _line_units(text):
    return sum(1.04 if unicodedata.east_asian_width(c) in "WF" else 0.61 for c in text)


def _text_height(lengths, width, pt):
    lines = sum(max(1, math.ceil(n * pt / (width * 70))) for n in lengths)
    return lines * pt * 1.4 / 72


def _required_height(text, width, pt=12):
    return _text_height(map(_line_units, text.split("\n")), width, pt)


def _fit_size(text, width, height, size):
    """Reserve more room for full-width glyphs and explicitly broken lines."""
    lengths = [_line_units(line) for line in text.split("\n")]
    for pt in range(size, 11, -1):
        if _text_height(lengths, width, pt) <= height + 1e-8:
            return pt
    raise InvalidParameterError(f"Text exceeds the available space. Split this passage: {text[:45]}")


class _Stage:
    def __init__(self, deck, content, spec, language="", total_slides=1, preferred_render_path=None):
        self.deck, self.content, self.spec = deck, content, spec
        self.total_slides = total_slides
        self.preferred_render_path = preferred_render_path
        self.locale = {"zh": "zh-CN", "zh-cn": "zh-CN", "zh-tw": "zh-TW", "zh-hk": "zh-HK",
                       "ja": "ja-JP", "ko": "ko-KR"}.get((language or "").lower().replace("_", "-"))
        self.slide = deck.new_slide(notes=content.speaker_notes)
        self.w, self.h = deck.sw, deck.sh
        self.secondary = deck.theme.color("fg_secondary")
        self.accent = deck.theme.color("accent")
        self.values = content.value_names()
        self.ui = None
        self.ui_scroll = None
        self.boxes = {}
        self.crops = {}
        self.wrapped_phrases = set()
        self.chart_bars = []
        self.metric_shapes = {}
        self.photo_shapes = []
        self.table_shapes = []
        self.framing = 1.0
        # G4: set by draw() / photos() to the actual renderer dispatch branch,
        # so plan.rendered_layouts carries verified evidence instead of proposals.
        self.render_path: str = "pending"

    def text(self, box, text, size, *, key=None, color=None, bold=True, center=False):
        if not text:
            return
        x, y, w, h = box
        if not key and (key := self.spec.phrase_actors.get(text)):
            # PowerPoint can reflow text during Morph. Allow a little spare width.
            limit = min(int(w * 65 / _line_units(text)), int(h * 72 / 1.4))
            if limit < 22:
                self.wrapped_phrases.add(key)
            else:
                heading = text == self.content.title
                size = min(limit, max(size, 58 if heading else 40))
                bold = True
                if not heading:
                    color = self.accent
        if key:
            self.boxes[key] = box
        fitted = _fit_size(text, w, h, size)
        shape = self.deck.text(
            self.slide,
            x,
            y,
            w,
            h,
            text,
            size=fitted,
            color=color,
            bold=bold,
            name=key,
            align="c" if center else "l",
            anchor="m",
        )
        if not any(unicodedata.east_asian_width(ch) in "WF" for ch in text):
            return
        frame = shape.text_frame
        for paragraph in frame.paragraphs:
            # PowerPoint otherwise lets punctuation start a line on some locales.
            props = paragraph._p.get_or_add_pPr()
            props.set("eaLnBrk", "1")
            props.set("hangingPunct", "0")
            if self.locale:
                for run in paragraph.runs:
                    run._r.get_or_add_rPr().set("lang", self.locale)
        # Balance wrapped body copy without inserting line breaks into the user's text.
        if not bold and not key and len(text.splitlines()) == 1:
            lines = _line_units(text) * fitted / (w * 70)
            if lines > 1:
                inset = min(w * 72 * .18, max(fitted * .48, w * 72 * (1 - lines / math.ceil(lines))))
                if _required_height(text, w - inset / 72, fitted) <= h + 1e-8:
                    frame.margin_right = Pt(inset / 2 if center else inset)
                    if center:
                        frame.margin_left = frame.margin_right

    def copy(self, x, y, w, h, *, center=False, size=46):
        c = self.content
        rows = [*c.points, *(f"{a}    {b}" for a, b in c.specs)]
        metrics = list(zip(c.metrics, self.values))
        total = len(rows) + len(metrics)
        if c.summary:
            rows.insert(0, c.summary)
            total += 1
        if not total:
            self.text((x, y, w, h), c.title, size, center=center)
            return
        header = min(1.32, h * 0.40) if c.title else 0
        row_h = min((h - header) / total, 1.32 if metrics else 0.82)
        heights = [header] + [row_h] * total
        # Fit a common body size before shrinking individual rows. Tall screens
        # and diagram sidebars often have several inches of unused vertical space.
        row_units = [[_line_units(line) for line in t.split("\n")] for t in rows]
        metric_min = [_required_height(t, w) for t in c.metrics]
        for pt in range(21, 11, -1):
            title_min = _required_height(c.title, w, min(size, 2 * pt - 12)) if c.title else 0
            needed = [title_min, *(_text_height(units, w, pt) for units in row_units), *metric_min]
            free = h - sum(needed)
            if free >= -1e-8:
                break
        else:
            raise InvalidParameterError("Text exceeds the available space at 12 pt. Split this slide.")
        # Restore the original padding and title space as far as the box permits.
        extra = [max(0, have - need) for have, need in zip(heights, needed)]
        ratio = min(1, max(0, free) / sum(extra)) if sum(extra) else 0
        heights = [need + pad * ratio for need, pad in zip(needed, extra)]
        top = y + (h - sum(heights)) / 2
        self.text((x, top, w, heights[0]), c.title, size, center=center)
        top += heights[0]
        for line, height in zip(rows, heights[1:]):
            self.text((x, top, w, height), line, pt, color=self.secondary, bold=False, center=center)
            top += height
        for m_idx, ((metric, key), height) in enumerate(zip(metrics, heights[len(rows) + 1:])):
            self.text((x, top, w, height), metric, 42, key=key, color=self.accent, center=center)
            self.metric_shapes[m_idx] = self.slide.shapes[-1]
            top += height

    def photo(self, i, gate, *, zoom=None, frame=False):
        path = self.content.assets[i]
        key = self.spec.subjects[i]
        x, y, w, h = gate
        if self.framing != 1:
            scale = self.framing
            gate = (x + w*(1-scale)/2, y + h*(1-scale)/2, w*scale, h*scale)
            x, y, w, h = gate
        if zoom:
            pic = picture_cover(self.slide, path, key, gate, zoom=zoom, focus=self.content.focus)
        else:
            with Image.open(path) as img:
                iw, ih = img.size
                crop = None
                independent = len(self.content.assets) == 1 or self.spec.layout in ("exploded_view", "picture_handoff")
                if independent and self.ui is None and self.content.ui_lens is None and self.content.ui_panel is None and self.content.ui_input is None and self.content.ui_tap is None and "A" in img.getbands() and not frame:
                    crop = img.getchannel("A").getbbox()
            if crop:
                lft, top, right, bottom = crop
                original = iw, ih
                iw, ih = right - lft, bottom - top
            scale = min(w / iw, h / ih)
            gate = (x + (w - iw * scale) / 2, y + (h - ih * scale) / 2, iw * scale, ih * scale)
            if frame:
                px, py, pw, ph = gate
                self.deck.rect(
                    self.slide,
                    px - 0.09,
                    py - 0.09,
                    pw + 0.18,
                    ph + 0.18,
                    fill="10141C",
                    radius=0.12,
                    line="77869C",
                    lw=1,
                )
            self.screen_box = gate
            if self.ui_scroll:
                pic, scroll_gate = prism.place_scroll_strip(self, gate)
                self.crops[key] = window(pic)
                self.boxes[key] = scroll_gate
                return
            if self.ui:
                prism.split_picture(self, path, gate)
                return
            pic = self.slide.shapes.add_picture(str(path), *(Inches(v) for v in gate))
            if crop:
                pic.crop_left, pic.crop_top = lft / original[0], top / original[1]
                pic.crop_right, pic.crop_bottom = 1 - right / original[0], 1 - bottom / original[1]
            if self.content.ui_lens:
                # Different screenshots share a stable workspace through the move.
                key="!!workspace_"+self.content.ui_lens.get("id","primary")+"::screen"
                self.spec.subjects[0]=self.spec.visual_hero=key
            pic.name = key
        self.crops[key] = window(pic)
        self.boxes[key] = gate
        self.photo_shapes.append(pic)

    def chart(self):
        c = self.content
        self.copy(0.8, 0.66, 4.55, 6.1, size=38)
        # A horizontal zero-baseline chart. Values remain editable Morph actors.
        count = len(c.series)
        row = min(1.16, 5.95 / count)
        peak = max(v for _, v in c.series) or 1
        max_bar_w = 4.29
        chart_group = f"chart_s{self.spec.slide_index}"
        self.chart_bars = []
        for i, ((label, value), text) in enumerate(zip(c.series, c.series_text())):
            y = (self.h - row * count) / 2 + i * row
            key = self.values[len(c.metrics) + i]
            self.text((5.92, y, 4.36, row * 0.53), label, 16, color=self.secondary, bold=False)
            label_h = min(.55, row * .83)
            label_w = min(2.26, max(1.46, _line_units(text) * 24 / 70 + .20))
            self.text((10.47, y + (row * .83 - label_h) / 2, label_w, label_h), text, 24, key=key)
            val_sh = next((s for s in self.slide.shapes if s.name == key), None)
            if val_sh is not None:
                bar = self.deck.rect(
                    self.slide,
                    5.92,
                    y + row * 0.59,
                    max(1 / 914400, max_bar_w * (value / peak)) if peak else 1 / 914400,
                    row * 0.13,
                    fill=self.deck.theme.gradient("brand_grad"),
                    radius=0.05,
                    name=f"!!bar_{self.spec.slide_index}_{i}",
                )
                bind_chart_bar(
                    val_sh,
                    bar,
                    chart_group=chart_group,
                    bar_base_x_emu=int(round(5.92 * 914400)),
                    bar_max_w_emu=int(round(max_bar_w * 914400)),
                )
                self.boxes[bar.name] = (
                    bar.left.inches,
                    bar.top.inches,
                    bar.width.inches,
                    bar.height.inches,
                )
                self.chart_bars.append((bar, val_sh, value, text, label))

    def photos(self):
        c = self.content
        layout = self.spec.layout
        count = len(c.assets)
        closing = (
            layout == "closing_statement" and count == 1 and c.title and not (c.points or c.metrics or c.specs)
            and self.deck.motion_intensity.value in ("cinematic", "showcase")
        )
        if self.deck.theme.mode == "dark" and layout not in ("full_bleed", "interface"):
            cx = {"feature_spotlight": 4, "exploded_view": 6.67, "macro_detail": 3.75}.get(layout, 9.25)
            self.deck.glow(self.slide, self.w / 2 if closing else cx, 4.7 if closing else 3.86,
                           5.65, self.accent, alpha=17, slot=1)
        if layout == "interface":
            if any((c.title, c.summary, c.points, c.metrics, c.specs)):
                with Image.open(c.assets[0]) as image:
                    mobile = image.height > image.width
                if mobile:
                    self.copy(1.05, .6, 6.35, 6.3, size=49)
                    self.photo(0, (7.65, .32, 4.7, self.h-.64))
                    self.render_path = "ui_mobile"
                else:
                    self.copy(.76, .6, 4.45, 6.3, size=42)
                    self.photo(0, (5.5, .36, 7.4, self.h-.72))
                    self.render_path = "ui_desktop"
            else:
                self.photo(0, (0, 0, self.w, self.h))
                self.render_path = "ui_canvas"
        elif layout == "picture_handoff":
            # Keep the full product visible while the incoming close-up is introduced.
            self.copy(0.82, 0.46, 5.55, 2.22, size=37)
            self.photo(0, (6.78, 0.94, 5.96, 5.62))
            self.photo(1, (0.84, 2.92, 4.12, 4.10), zoom=1.0)
            self.render_path = "photo_handoff"
        elif count > 1 and c.content_kind.lower().strip() == "assembly":
            # Registered transparent plates under one camera, in supplied back-to-front order.
            self.copy(0.79, 0.6, 4.63, 6.22)
            for i in range(count):
                self.photo(i, (5.04, 0.37, 8.11, 6.76))
            self.render_path = "photo_assembly"
        elif count > 1:
            self.copy(0.73, 0.23, 11.87, 1.92, size=36)
            if layout == "exploded_view" and count <= 8:
                gap = 0.12
                gate = min(4.12, (self.w - 0.96 - (count - 1) * gap) / count)
                for i in range(count):
                    t = i / (count - 1)
                    self.photo(i, (0.48 + t * (self.w - 0.96 - gate), 5.01 - 2.82 * t, gate, 2.1))
                self.render_path = "photo_exploded_view"
            else:
                cols = math.ceil(math.sqrt(count * 1.7))
                cw, ch = (self.w - 1.32) / cols, 4.88 / math.ceil(count / cols)
                for i in range(count):
                    self.photo(i, (0.66 + (i % cols) * cw, 2.23 + (i // cols) * ch, cw - 0.13, ch - 0.12))
                self.render_path = "photo_grid"
        elif closing:
            self.copy(0.76, 0.22, 11.81, 1.95, center=True, size=43)
            self.photo(0, (1.2, 2.36, self.w - 2.4, 4.82))
            self.render_path = "photo_close"
        elif layout == "full_bleed":
            if any([c.summary, c.points, c.metrics, c.specs]):
                self.copy(0.72, 0.12, 11.9, 2.22, size=32)
                self.photo(0, (0.36, 2.4, 12.61, 4.96))
            elif c.title:
                self.text((0.64, 0.12, 12, 1.03), c.title, 33, center=True)
                self.photo(0, (0, 1.21, self.w, 6.29))
            else:
                self.photo(0, (0, 0, self.w, self.h))
            self.render_path = "photo_full_bleed"
        elif layout == "macro_detail":
            self.photo(0, (0, 0, 7.54, self.h), zoom=c.detail_zoom)
            self.copy(8.15, 0.57, 4.57, 6.36, size=41)
            self.render_path = "photo_macro_detail"
        elif layout == "feature_spotlight":
            self.photo(0, (0.48, 0.63, 6.94, 6.24))
            self.copy(8, 0.63, 4.65, 6.24, size=38)
            self.render_path = "photo_feature_spotlight"
        else:
            self.copy(0.78, 0.66, 4.86, 6.18)
            self.photo(0, (5.98, 0.52, 6.93, 6.46), frame=layout == "device_showcase")
            self.render_path = "photo_device_showcase" if layout == "device_showcase" else "photo_hero_product"

    def spec_rows(self):
        """Keep the two fields of a specification aligned when both columns fit."""
        c = self.content
        if len(c.specs) < 2 or c.metrics or c.points or any(not a.strip() or not b.strip() for a, b in c.specs):
            return False
        max_pt = 24 if len(c.specs) <= 4 else 21
        label_w = min(3.85, max(1.95, max(_line_units(a) for a, _ in c.specs) * max_pt / 70 + .16))
        value_w = 11.39 - label_w - .36
        head = 1.06 if c.title else 0
        if c.title and _required_height(c.title, 11.39) > head:
            return False
        for pt in range(max_pt, 16, -1):
            intro = _required_height(c.summary, 11.39, pt) + .20 if c.summary else 0
            rows = [max(_required_height(a, label_w, pt), _required_height(b, value_w, pt)) + .12
                    for a, b in c.specs]
            space = 6.48 - head - intro - sum(rows)
            if space >= 0:
                break
        else:
            return False  # The full-width stack has more room for long values.
        gap = min(.46 if len(c.specs) <= 4 else .35, space / len(rows))
        y = .51 + (space - gap * len(rows)) / 2
        self.text((.97, y, 11.39, head), c.title, 40 if len(c.specs) <= 4 else 39)
        y += head
        if c.summary:
            self.text((.97, y, 11.39, intro), c.summary, pt, color=self.secondary, bold=False)
            y += intro
        for (label, value), h in zip(c.specs, rows):
            self.text((.97, y, label_w, h), label, pt, color=self.accent)
            self.text((1.33 + label_w, y, value_w, h), value, pt, bold=False)
            y += h + gap
        self.render_path = "technical_specification"
        return True

    def point_layout(self):
        """Render short text sequences by role, keeping every supplied point editable."""
        c = self.content
        layout = self.spec.layout
        n = len(c.points)
        if not (2 <= n <= 4 and c.title) or c.specs or c.metrics:
            return False
        if any(len(t) > 48 or "\n" in t for t in [c.title, c.summary, *c.points]):
            return False
        if (layout == "process_flow" and c.title in self.spec.phrase_actors
                and n == 2 and not c.summary and len(c.title) <= 12):
            # The title is the moving subject. Keep it large through the midpoint.
            self.text((0.66, 1.05, 12.01, 3.25), c.title, 92, center=True)
            for i, line in enumerate(c.points):
                x = 1.08 + 5.95 * i
                self.text((x, 4.68, 1.0, 1.4), f"{i + 1:02d}", 30, color=self.accent)
                self.text((x + 1.17, 4.68, 4.16, 1.4), line, 26, bold=False)
            self.render_path = "phrase_steps"
        elif layout == "closing_statement":
            self.copy(1.1, 0.75, 11.13, 6.0, center=True, size=54)
            self.render_path = "centered_close"
        elif layout == "feature_spotlight":
            self.text((0.86, 1.15, 4.8, 5.2), c.title, 46, color=self.accent)
            rows = ([c.summary] if c.summary else []) + list(c.points)
            step = min(1.42, 5.9 / len(rows))
            for i, line in enumerate(rows):
                self.text((6.18, 3.75 + (i - len(rows)/2)*step, 6.3, step), line, 26, bold=False)
            self.render_path = "split_feature"
        elif layout in ("process_flow", "bento_grid"):
            self.text((0.86, 0.58, 11.7, 1.2), c.title, 41)
            self.text((0.86, 1.8, 11.6, 0.75), c.summary, 19, color=self.secondary, bold=False)
            if layout == "process_flow":
                width = 11.8 / n
                for i, line in enumerate(c.points):
                    x = 0.84 + i * width
                    self.text((x, 2.85, width - 0.25, 1.3), f"{i+1:02d}", 54, color=self.accent)
                    self.text((x, 4.22, width - 0.32, 2.12), line, 25, bold=False)
                self.render_path = "numbered_steps"
            else:
                rows = math.ceil(n / 2)
                stride = 4.22 / rows
                for i, line in enumerate(c.points):
                    x = 0.86 + (i % 2) * 6
                    y = 2.73 + (i // 2) * stride
                    width = 11.5 if n == 3 and i == 2 else 5.5
                    self.deck.rect(self.slide, x, y, width, 0.025, fill=self.accent, radius=0,
                                   name=f"rule_s{self.spec.slide_index}_{i}")
                    self.text((x, y+0.08, width, stride-0.22), line, 31)
                self.render_path = "summary_grid"
        else:
            return False
        return True

    def relay_picture(self):
        """Place a registered scan or a native turn at a stable contain-fit gate."""
        from pptx.oxml.xmlchemy import OxmlElement

        from .relay_engine import add_optical_scan_slide
        from .strata_native import inject_scene3d

        c = self.content
        src, key = c.assets[0], self.spec.subjects[0]
        with Image.open(src) as im:
            iw, ih = im.size
        scale = min(self.w / iw, (self.h - 1.45) / ih)
        if c.relay_turn is not None:
            scale *= 0.82
        w, h = iw * scale, ih * scale
        x, y = (self.w - w) / 2, (self.h + 1.2 - h) / 2
        gate = (x, y, w, h)
        self.text((0.65, 0.16, self.w - 1.30, 0.92), c.title, 32, center=True)
        if c.relay_scan is not None:
            u, v, du, dv = c.relay_scan
            box = (x + u * w, y + v * h, du * w, dv * h)
            scan = add_optical_scan_slide(self.slide, src, actor=key, base_box=gate, scan_box=box)
            lum = OxmlElement("a:lum")
            lum.set("bright", "-52000")
            scan["base"]._element.blipFill.blip.append(lum)
            pic = scan["window"]
            key, gate = pic.name, box
            self.spec.subjects[0] = self.spec.visual_hero = key
            self.render_path = "optical_scan"
        else:
            pic = self.slide.shapes.add_picture(str(src), *(Inches(v) for v in gate))
            pic.name = key
            if not self.deck.reduced_motion and not c.must_be_static:
                inject_scene3d(pic, yaw_deg=c.relay_turn[0], pitch_deg=c.relay_turn[1])
                self.render_path = "native_camera_turn"
            else:
                self.render_path = "static_panel"
        self.crops[key], self.boxes[key] = window(pic), gate

    def structured_points(self):
        """Lay out structured ``Lead\\u3000Detail`` or numbered-step points as editable columns or grid."""
        c = self.content
        n = len(c.points)
        if not (2 <= n <= 4 and c.title.strip()) or c.summary or c.specs or c.metrics or c.series or c.assets:
            return False
        if self.spec.phrase_actors:
            return False

        lead_parsed = parse_lead_detail_points(c.points)
        if lead_parsed is not None:
            parsed = lead_parsed
        else:
            step_re = re.compile(r"^([①②③④⑤⑥⑦⑧⑨⑩]|\d{1,2}(?:\.(?!\d)|[、)]))(\s*)(.+)$", re.DOTALL)
            parsed = []
            for raw in c.points:
                if "\n" in raw:
                    return False
                m = step_re.match(raw)
                if m:
                    parsed.append(m.groups())
                    continue
                return False

        def draw_structured_item(box, lead, sep, body, pt):
            x, y, w, h = box
            runs = [
                (lead + sep, {"bold": True, "color": self.accent, "size": pt}),
                (body, {"bold": False, "color": self.secondary, "size": pt}),
            ]
            shape = self.deck.text(
                self.slide,
                x,
                y,
                w,
                h,
                [runs],
                size=pt,
                color=self.secondary,
                bold=False,
                align="l",
                anchor="t",
            )
            if any(unicodedata.east_asian_width(ch) in "WF" for ch in (lead + sep + body)):
                for paragraph in shape.text_frame.paragraphs:
                    props = paragraph._p.get_or_add_pPr()
                    props.set("eaLnBrk", "1")
                    props.set("hangingPunct", "0")
                    if self.locale:
                        for run in paragraph.runs:
                            run._r.get_or_add_rPr().set("lang", self.locale)
            return shape

        head_h = 0.96
        if _required_height(c.title, 11.4, 38) > head_h:
            return False

        if n == 2:
            cw, ch, gap = 5.45, 4.15, 0.50
            for pt in range(20, 14, -1):
                if all(_required_height(lead + sep + body, cw, pt) <= ch - 0.25 for lead, sep, body in parsed):
                    self.text((0.97, 0.55, 11.4, head_h), c.title, 38)
                    for i, (lead, sep, body) in enumerate(parsed):
                        x = 0.97 + i * (cw + gap)
                        self.deck.rect(self.slide, x, 1.72, cw, 0.03, fill=self.accent, radius=0, name=f"rule_s{self.spec.slide_index}_{i}")
                        draw_structured_item((x, 1.94, cw, ch), lead, sep, body, pt)
                    self.render_path = "split_columns"
                    return True
            return False

        if n == 4:
            cw, ch, gx, gy = 5.45, 2.30, 0.50, 0.34
            for pt in range(18, 13, -1):
                if all(_required_height(lead + sep + body, cw, pt) <= ch - 0.18 for lead, sep, body in parsed):
                    self.text((0.97, 0.48, 11.4, head_h), c.title, 38)
                    for i, (lead, sep, body) in enumerate(parsed):
                        col, row = i % 2, i // 2
                        x = 0.97 + col * (cw + gx)
                        y = 1.62 + row * (ch + gy)
                        self.deck.rect(self.slide, x, y, cw, 0.025, fill=self.accent, radius=0, name=f"rule_s{self.spec.slide_index}_{i}")
                        draw_structured_item((x, y + 0.14, cw, ch - 0.14), lead, sep, body, pt)
                    self.render_path = "step_grid"
                    return True
            return False

        if n == 3:
            cw, ch, gap = 3.56, 4.95, 0.36
            for pt in range(18, 14, -1):
                if all(_required_height(lead + sep + body, cw, pt) <= ch - 0.25 for lead, sep, body in parsed):
                    self.text((0.97, 0.55, 11.4, head_h), c.title, 38)
                    for i, (lead, sep, body) in enumerate(parsed):
                        x = 0.97 + i * (cw + gap)
                        self.deck.rect(self.slide, x, 1.72, cw, 0.03, fill=self.accent, radius=0, name=f"rule_s{self.spec.slide_index}_{i}")
                        draw_structured_item((x, 1.94, cw, max(3.85, _required_height(lead + sep + body, cw, pt) + .18)), lead, sep, body, pt)
                    self.render_path = "column_trio"
                    return True
        return False

    def _draw_native_table(self, x, y, w, h):
        """Render ``content.table`` as a real editable PowerPoint table preserving every cell."""
        from pptx.dml.color import RGBColor
        from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
        from pptx.oxml.ns import qn
        from pptx.oxml.xmlchemy import OxmlElement

        table_data = self.content.table
        n_rows = len(table_data)
        n_cols = max((len(r) for r in table_data), default=0)
        if n_rows < 1 or n_cols < 1:
            return None
        col_w = w / n_cols
        pad_w = max(0.3, col_w - 0.18)
        if col_w < 1.35:
            raise InvalidParameterError("Table columns are too narrow. Split this table.")
        for pt in range(16, 11, -1):
            rhs = [
                max(0.42, max((_required_height(str(r[ci]) if ci < len(r) else "", pad_w, pt) + 0.16) for ci in range(n_cols)))
                for r in table_data
            ]
            if sum(rhs) <= h + 1e-6:
                chosen_pt = pt
                row_hs = rhs
                break
        else:
            raise InvalidParameterError("Table exceeds the available space at 12 pt. Split this table.")
        total_h = sum(row_hs)
        scale_h = total_h / sum(row_hs) if sum(row_hs) > 0 else 1.0
        gf = self.slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y), Inches(w), Inches(total_h))
        gf.name = f"table_s{self.spec.slide_index}"
        tbl = gf.table
        for ci in range(n_cols):
            tbl.columns[ci].width = Inches(col_w)
        dark = self.deck.theme.mode == "dark"
        hdr_bg = "1C222D" if dark else "ECEFF3"
        odd_bg = "12161E" if dark else "F7F8FA"
        even_bg = "0C0F15" if dark else "FFFFFF"
        border_hex = "2E3645" if dark else "D0D6DE"
        fg_hex = self.deck.theme.color("fg")
        sec_hex = self.secondary
        accent_hex = self.accent

        def _set_borders(cell, is_header):
            tcPr = cell._tc.get_or_add_tcPr()
            for tag in ("lnL", "lnR", "lnT", "lnB"):
                old = tcPr.find(qn(f"a:{tag}"))
                if old is not None:
                    tcPr.remove(old)
                ln = OxmlElement(f"a:{tag}")
                if tag in ("lnL", "lnR"):
                    ln.set("w", "0")
                    ln.append(OxmlElement("a:noFill"))
                else:
                    ln.set("w", "12700" if (tag == "lnB" and is_header) else "6350")
                    sf = OxmlElement("a:solidFill")
                    clr = OxmlElement("a:srgbClr")
                    clr.set("val", accent_hex if (tag == "lnB" and is_header) else border_hex)
                    sf.append(clr)
                    ln.append(sf)
                tcPr.append(ln)

        for ri, row in enumerate(table_data):
            tbl.rows[ri].height = Inches(row_hs[ri] * scale_h)
            is_hdr = ri == 0
            bg_hex = hdr_bg if is_hdr else (even_bg if ri % 2 == 1 else odd_bg)
            for ci in range(n_cols):
                txt = str(row[ci]) if ci < len(row) else ""
                cell = tbl.cell(ri, ci)
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor.from_string(bg_hex)
                cell.margin_left = Inches(0.10)
                cell.margin_right = Inches(0.10)
                cell.margin_top = Inches(0.05)
                cell.margin_bottom = Inches(0.05)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                _set_borders(cell, is_hdr)
                tf = cell.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.LEFT
                p.line_spacing = 1.12
                run = p.add_run()
                run.text = txt
                run.font.size = Pt(chosen_pt)
                run.font.bold = is_hdr or (ci == 0 and n_cols <= 3 and len(txt) <= 18)
                run.font.name = self.deck.latin
                run.font.color.rgb = RGBColor.from_string(fg_hex if (is_hdr or ci == 0) else sec_hex)
                rPr = run._r.get_or_add_rPr()
                for tag in ("a:ea", "a:cs"):
                    el = rPr.find(qn(tag))
                    if el is None:
                        el = OxmlElement(tag)
                        rPr.append(el)
                    el.set("typeface", self.deck.cjk_bold if run.font.bold else self.deck.cjk_light)
                if any(unicodedata.east_asian_width(ch) in "WF" for ch in txt):
                    pPr = p._p.get_or_add_pPr()
                    pPr.set("eaLnBrk", "1")
                    pPr.set("hangingPunct", "0")
                    if self.locale:
                        rPr.set("lang", self.locale)
        self.table_shapes.append(gf)
        return gf

    def render_table_slide(self, *, split=False):
        c = self.content
        if not c.table:
            return False
        details = list(c.points) + [f"{a}    {b}" for a, b in c.specs]
        if split and max((len(r) for r in c.table), default=0) <= 3:
            pending = []
            lx, lw = 0.78, 4.35
            y = 0.68
            if c.title:
                th = min(1.55, max(0.85, _required_height(c.title, lw, 30) + 0.14))
                pending.append(((lx, y, lw, th), c.title, 34, None, None))
                y += th + 0.14
            for mi, (m_txt, m_key) in enumerate(zip(c.metrics, self.values)):
                mh = min(1.30, max(0.72, _required_height(m_txt, lw, 44) + 0.12))
                pending.append(((lx, y, lw, mh), m_txt, 48, mi, m_key))
                y += mh + 0.10
            text_rows = ([c.summary] if c.summary else []) + details
            if text_rows:
                avail_t = self.h - 0.52 - y
                for cand_pt in range(17, 11, -1):
                    r_hs = [max(0.32, _required_height(ln, lw, cand_pt) + 0.08) + 0.04 for ln in text_rows]
                    if sum(r_hs) <= avail_t + 1e-6:
                        break
                else:
                    split = False
            if split and y <= self.h - 0.52:
                # Commit the split layout only after copy fits, so fallback leaves no duplicates.
                for box, label, size, idx, key in pending:
                    if idx is None:
                        self.text(box, label, size)
                    else:
                        self.text(box, label, size, key=key, color=self.accent)
                        self.metric_shapes[idx] = self.slide.shapes[-1]
                if text_rows:
                    for ln, rh in zip(text_rows, r_hs):
                        self.text((lx, y, lw, rh - 0.04), ln, cand_pt, color=self.secondary, bold=False)
                        y += rh
                self._draw_native_table(5.38, 0.72, 7.20, self.h - 1.40)
                self.render_path = "table_split"
                return True

        # table_focus
        y = 0.45
        if c.title:
            th = min(0.95, max(0.62, _required_height(c.title, 11.4, 34) + 0.10))
            self.text((0.97, y, 11.4, th), c.title, 36)
            y += th + 0.08
        if c.summary:
            sh_h = min(1.05, max(0.42, _required_height(c.summary, 11.4, 16) + 0.10))
            self.text((0.97, y, 11.4, sh_h), c.summary, 17, color=self.secondary, bold=False)
            y += sh_h + 0.08
        if c.metrics:
            col_w = (11.4 - 0.35 * max(0, len(c.metrics) - 1)) / len(c.metrics)
            for mi, (m_txt, m_key) in enumerate(zip(c.metrics, self.values)):
                mx = 0.97 + mi * (col_w + 0.35)
                self.text((mx, y, col_w, 0.68), m_txt, 32, key=m_key, color=self.accent)
                self.metric_shapes[mi] = self.slide.shapes[-1]
            y += 0.76
        pt_line = "  ·  ".join(details)
        pt_font = 14
        pt_h = 0.0
        if pt_line:
            for cand_pt in (14, 13, 12):
                need = _required_height(pt_line, 11.4, cand_pt) + 0.08
                pt_font, pt_h = cand_pt, need
                if self.h - y - need - 0.34 >= 1.55:
                    break
        foot_reserve = (pt_h + 0.26) if pt_line else 0.42
        tbl_h = self.h - y - foot_reserve
        self._draw_native_table(0.97, y, 11.4, tbl_h)
        if pt_line:
            pt_y = min(self.h - pt_h - 0.18, y + tbl_h + 0.14)
            self.text((0.97, pt_y, 11.4, max(0.38, self.h - pt_y - 0.12)), pt_line, pt_font, color=self.secondary, bold=False)
        self.render_path = "table_focus"
        return True

    def render_metric_callout(self):
        c = self.content
        if len(c.metrics) != 1:
            return False
        y = 0.62
        if c.title:
            self.text((0.97, y, 11.4, 1.05), c.title, 40)
            y += 1.25
        # Left prominent accent metric + subtle vertical rail
        self.deck.rect(self.slide, 0.97, y + 0.15, 0.06, 2.35, fill=self.accent, radius=0, name=f"rule_s{self.spec.slide_index}_m")
        self.text((1.22, y, 4.25, 2.65), c.metrics[0], 72, key=self.values[0], color=self.accent)
        self.metric_shapes[0] = self.slide.shapes[-1]
        if c.metric_label:
            self.text((1.22, y + 2.55, 4.25, 0.55), c.metric_label, 18, color=self.secondary, bold=False)
        # Right narrative/evidence column
        rows = ([c.summary] if c.summary else []) + list(c.points) + [f"{a}    {b}" for a, b in c.specs]
        if rows:
            rx, rw, ry = 5.85, 6.52, y + 0.08
            avail = max(1.5, self.h - ry - 0.72)
            for pt in range(22, 11, -1):
                hs = [_required_height(r, rw, pt) + 0.18 for r in rows]
                if sum(hs) <= avail + 1e-6:
                    break
            else:
                hs = [avail / len(rows)] * len(rows)
                pt = 12
            cy = ry + max(0.0, (avail - sum(hs)) * 0.25)
            for line, lh in zip(rows, hs):
                self.text((rx, cy, rw, lh), line, pt, color=self.secondary, bold=False)
                cy += lh + 0.08
        self.render_path = "metric_callout"
        return True

    def render_metric_compare(self):
        c = self.content
        n_met = len(c.metrics)
        if n_met < 2:
            return False
        y = 0.62
        if c.title:
            self.text((0.97, y, 11.4, 0.96), c.title, 40)
            y += 1.24
        if c.summary:
            sh_h = min(0.85, max(0.45, _required_height(c.summary, 11.4, 19) + 0.12))
            self.text((0.97, y, 11.4, sh_h), c.summary, 19, color=self.secondary, bold=False)
            y += sh_h + 0.24
        col_gap = 0.48
        col_w = (11.4 - col_gap * (n_met - 1)) / n_met
        captions = _paired_captions(c.metrics, c.points, col_w) if not c.specs else None
        for mi, (m_txt, m_key) in enumerate(zip(c.metrics, self.values)):
            cx = 0.97 + mi * (col_w + col_gap)
            self.deck.rect(self.slide, cx, y, col_w, 0.04, fill=self.accent, radius=0, name=f"rule_s{self.spec.slide_index}_{mi}")
            self.text((cx, y + 0.22, col_w, 1.85), m_txt, 66, key=m_key, color=self.accent)
            self.metric_shapes[mi] = self.slide.shapes[-1]
            if captions:
                cap_y = y + 2.18
                cap_h = max(0.85, min(2.15, _required_height(captions[mi], col_w, 22) + 0.35))
                self.text((cx, cap_y, col_w, cap_h), captions[mi], 22, color=self.secondary, bold=False)
        if not captions:
            by = y + 2.16
            rows = list(c.points) + [f"{a}    {b}" for a, b in c.specs]
            if rows:
                avail = max(1.0, self.h - by - 0.55)
                for pt in range(21, 11, -1):
                    hs = [_required_height(r, 11.4, pt) + 0.12 for r in rows]
                    if sum(hs) <= avail + 1e-6:
                        break
                else:
                    hs = [avail / len(rows)] * len(rows)
                    pt = 12
                for line, lh in zip(rows, hs):
                    self.text((0.97, by, 11.4, lh), line, pt, color=self.secondary, bold=False)
                    by += lh + 0.08
        self.render_path = "metric_compare"
        return True

    def render_hero_cover(self):
        c = self.content
        title = c.title
        if not title.strip() or c.assets or c.table or c.specs or c.metrics:
            return False
        has_pts = 2 <= len(c.points) <= 4
        if not has_pts and not c.summary:
            self.text((1.0, 2.35, 11.333, 2.65), title, 72, center=True)
            self.render_path = "hero_cover"
            return True
        if not has_pts:
            # Keep exactly 2 shapes when only title + summary exist
            self.text((1.0, 1.85, 11.333, 2.35), title, 68, center=True)
            self.text((1.4, 4.35, 10.533, 1.55), c.summary, 24, color=self.secondary, bold=False, center=True)
            self.render_path = "hero_cover"
            return True
        top_y = 1.45 if c.summary else 1.85
        self.text((1.0, top_y, 11.333, 2.15), title, 72, center=True)
        bar_y = top_y + 2.35
        if c.summary:
            sh_h = min(1.05, max(0.55, _required_height(c.summary, 9.8, 22) + 0.16))
            self.text((1.76, bar_y - 0.12, 9.8, sh_h), c.summary, 22, color=self.secondary, bold=False, center=True)
            bar_y += sh_h + 0.18
        n = len(c.points)
        span_w = 9.6 if n <= 3 else 10.8
        start_x = (self.w - span_w) / 2
        self.deck.rect(self.slide, start_x, bar_y, span_w, 0.03, fill=self.accent, radius=0, name=f"rule_s{self.spec.slide_index}_cover")
        col_w = span_w / n
        for i, pt_txt in enumerate(c.points):
            cx = start_x + i * col_w
            self.text((cx + 0.14, bar_y + 0.24, col_w - 0.28, 0.95), pt_txt, 26, color=self.secondary, bold=True, center=True)
        self.render_path = "hero_cover"
        return True

    def render_parallel_columns(self):
        c = self.content
        if not is_parallel_short_items(c):
            return False
        n = len(c.points)
        self.text((0.97, 0.72, 11.4, 1.15), c.title, 42)
        gap = 0.48
        col_w = (11.4 - gap * (n - 1)) / n
        rule_y = 2.85
        for i, line in enumerate(c.points):
            cx = 0.97 + i * (col_w + gap)
            self.deck.rect(self.slide, cx, rule_y, col_w, 0.04, fill=self.accent, radius=0, name=f"rule_s{self.spec.slide_index}_{i}")
            self.text((cx, rule_y + 0.24, col_w, 1.35), line, 36 if n <= 3 else 30, bold=True)
        self.render_path = "parallel_columns"
        return True

    def render_contrast_pair(self):
        c = self.content
        if not is_contrast_pair(c):
            return False
        self.text((0.97, 0.68, 11.4, 1.15), c.title, 42)
        cw = 5.32
        gap = 0.76
        mid_x = 0.97 + cw + gap / 2
        self.deck.rect(self.slide, mid_x - 0.015, 2.55, 0.03, 3.05, fill=self.accent, radius=0, name=f"rule_s{self.spec.slide_index}_mid")
        for i, line in enumerate(c.points):
            cx = 0.97 + i * (cw + gap)
            self.text((cx, 2.45, cw, 3.25), line, 30, bold=True)
        self.render_path = "contrast_pair"
        return True

    def render_ordered_steps(self, *, rendered_name="ordered_steps"):
        c = self.content
        parsed = parse_ordered_steps(c.points)
        if not parsed or not c.title.strip():
            return False
        n = len(parsed)
        self.text((0.97, 0.60, 11.4, 1.10), c.title, 40)
        y_top = 1.82
        if c.summary:
            sh_h = min(0.78, max(0.45, _required_height(c.summary, 11.4, 19) + 0.10))
            self.text((0.97, y_top, 11.4, sh_h), c.summary, 19, color=self.secondary, bold=False)
            y_top += sh_h + 0.25
        else:
            y_top = 2.48
        gap = 0.44
        col_w = (11.4 - gap * (n - 1)) / n
        for i, (badge, body) in enumerate(parsed):
            cx = 0.97 + i * (col_w + gap)
            self.deck.rect(self.slide, cx, y_top, col_w, 0.035, fill=self.accent, radius=0, name=f"rule_s{self.spec.slide_index}_{i}")
            badge_pt = 36 if len(badge) <= 4 else 28
            self.text((cx, y_top + 0.20, col_w, 0.78), badge, badge_pt, color=self.accent, bold=True)
            self.text((cx, y_top + 1.06, col_w, 1.95), body, 24 if n <= 3 else 20, bold=False)
        self.render_path = rendered_name
        return True

    def render_summary_grid(self):
        c = self.content
        n = len(c.points)
        if not (2 <= n <= 4 and c.title.strip()):
            return False
        self.text((0.86, 0.58, 11.7, 1.2), c.title, 41)
        if c.summary:
            self.text((0.86, 1.8, 11.6, 0.75), c.summary, 19, color=self.secondary, bold=False)
        lead_items = parse_lead_detail_points(c.points)
        rows = math.ceil(n / 2)
        stride = 4.22 / rows
        for i, line in enumerate(c.points):
            x = 0.86 + (i % 2) * 6
            y = 2.68 + (i // 2) * stride
            width = 11.5 if n == 3 and i == 2 else 5.5
            self.deck.rect(self.slide, x, y, width, 0.03, fill=self.accent, radius=0, name=f"rule_s{self.spec.slide_index}_{i}")
            if lead_items is not None:
                lead, sep, body = lead_items[i]
                pt = 26 if n <= 2 else 22
                runs = [
                    (lead + sep, {"bold": True, "color": self.accent, "size": pt}),
                    (body, {"bold": False, "color": self.secondary, "size": pt}),
                ]
                shape = self.deck.text(
                    self.slide, x, y + 0.24, width, stride - 0.36, [runs],
                    size=pt, color=self.secondary, bold=False, align="l", anchor="t",
                )
                if any(unicodedata.east_asian_width(ch) in "WF" for ch in line):
                    for paragraph in shape.text_frame.paragraphs:
                        props = paragraph._p.get_or_add_pPr()
                        props.set("eaLnBrk", "1")
                        props.set("hangingPunct", "0")
                        if self.locale:
                            for run in paragraph.runs:
                                run._r.get_or_add_rPr().set("lang", self.locale)
            else:
                self.text((x, y + 0.16, width, stride - 0.30), line, 29)
        self.render_path = "summary_grid"
        return True

    def render_centered_close(self):
        c = self.content
        if not (c.points or c.summary or c.metrics or c.specs):
            self.text((1.1, 2.25, 11.13, 2.85), c.title, 64, center=True)
        else:
            self.copy(1.1, 0.85, 11.13, 5.8, center=True, size=56)
        self.render_path = "centered_close"
        return True

    def render_centered_title(self):
        self.copy(0.86, 0.8, 11.61, 5.9, center=True, size=56)
        self.render_path = "centered_title"
        return True

    def render_metric_strip(self):
        c = self.content
        n_met = len(c.metrics)
        if n_met < 1:
            return False
        y = 0.58
        if c.title:
            self.text((0.97, y, 11.4, 0.95), c.title, 38)
            y += 1.12
        rows = ([c.summary] if c.summary else []) + list(c.points) + [f"{a}    {b}" for a, b in c.specs]
        if rows:
            avail = 3.25
            for pt in range(21, 11, -1):
                hs = [_required_height(r, 11.4, pt) + 0.12 for r in rows]
                if sum(hs) <= avail + 1e-6:
                    break
            else:
                hs = [avail / len(rows)] * len(rows)
                pt = 12
            cy = y
            for line, lh in zip(rows, hs):
                self.text((0.97, cy, 11.4, lh), line, pt, color=self.secondary, bold=False)
                cy += lh + 0.06
        strip_y = self.h - 1.78
        self.deck.rect(self.slide, 0.97, strip_y - 0.12, 11.4, 0.03, fill=self.accent, radius=0, name=f"rule_s{self.spec.slide_index}_strip")
        col_gap = 0.36
        col_w = (11.4 - col_gap * max(0, n_met - 1)) / n_met
        for mi, (m_txt, m_key) in enumerate(zip(c.metrics, self.values)):
            cx = 0.97 + mi * (col_w + col_gap)
            self.text((cx, strip_y + 0.04, col_w, 1.18), m_txt, 46, key=m_key, color=self.accent)
            self.metric_shapes[mi] = self.slide.shapes[-1]
        self.render_path = "metric_strip"
        return True

    def draw(self):
        c = self.content
        if c.text_motion:
            # A geometry-free title can be drawn after final dwell allocation.
            return self
        if c.relay_scan is not None or c.relay_turn is not None:
            self.relay_picture()
            return self
        if c.series:
            self.chart()
            self.render_path = "chart_bars"
            return self
        pref = self.preferred_render_path
        if c.table:
            if self.render_table_slide(split=(pref == "table_split")):
                return self
        if c.assets:
            if pref in ("photo_hero_product", "photo_feature_spotlight", "photo_full_bleed", "photo_macro_detail"):
                self.spec.layout = pref.removeprefix("photo_")
            self.photos()
            return self
        if pref == "hero_cover" and self.render_hero_cover():
            return self
        if pref == "parallel_columns" and self.render_parallel_columns():
            return self
        if pref == "contrast_pair" and self.render_contrast_pair():
            return self
        if pref == "ordered_steps" and self.render_ordered_steps(rendered_name="ordered_steps"):
            return self
        if pref == "numbered_steps" and self.render_ordered_steps(rendered_name="numbered_steps"):
            return self
        if pref == "summary_grid" and self.render_summary_grid():
            return self
        if pref in ("split_columns", "column_trio", "step_grid") and self.structured_points():
            return self
        if pref == "technical_specification" and self.spec_rows():
            return self
        if pref == "centered_close" and self.render_centered_close():
            return self
        if pref == "centered_title" and self.render_centered_title():
            return self
        if pref == "metric_callout" and self.render_metric_callout():
            return self
        if pref == "metric_compare" and self.render_metric_compare():
            return self
        if pref == "metric_strip" and self.render_metric_strip():
            return self
        if pref == "giant_metric" and is_numeric_hero_title(c):
            if c.summary:
                self.text((0.85, 1.55, 11.63, 2.55), c.title.strip(), 112, color=self.accent, center=True)
                self.text((1.76, 4.32, 9.8, 1.75), c.summary, 25, color=self.secondary, bold=False, center=True)
            else:
                self.text((0.85, 2.25, 11.63, 2.85), c.title.strip(), 116, color=self.accent, center=True)
            self.render_path = "giant_metric"
            return self
        if pref == "giant_metric" and len(c.metrics) == 1 and not (c.points or c.specs):
            if _required_height(c.summary, 10.41) <= 1.3 and _required_height(c.title, 11.63) <= 1.27:
                self.text((0.85, 0.88, 11.63, 1.27), c.title, 32, center=True)
                self.text((0.55, 2.14, 12.23, 2.91), c.metrics[0], 114, color=self.accent, key=self.values[0], center=True)
                self.metric_shapes[0] = self.slide.shapes[-1]
                self.text((0.96, 5.13, 11.41, 1.3), c.summary, 23, color=self.secondary, bold=False, center=True)
                self.render_path = "giant_metric"
                return self
        if pref == "split_feature" and c.title.strip() and not (c.specs or c.table or c.assets):
            title_pt = min(43, max(24, int(4.8 * 67 / max(1.0, _line_units(c.title)))))
            self.text((0.86, 1.15, 4.8, 5.2), c.title, title_pt, color=self.accent)
            rows = ([c.summary] if c.summary else []) + list(c.points)
            all_rows = rows + list(c.metrics)
            if all_rows:
                step = min(1.42, 5.6 / len(all_rows))
                for ri, line in enumerate(rows):
                    self.text((6.18, 3.75 + (ri - len(all_rows) / 2) * step, 6.3, step), line, 22, bold=False)
                for mi, (m_txt, m_key) in enumerate(zip(c.metrics, self.values)):
                    idx_r = len(rows) + mi
                    self.text((6.18, 3.75 + (idx_r - len(all_rows) / 2) * step, 6.3, step), m_txt, 38, key=m_key, color=self.accent)
                    self.metric_shapes[mi] = self.slide.shapes[-1]
            self.render_path = "split_feature"
            return self
        if pref == "editorial_statement" and c.title.strip() and not (c.points or c.metrics or c.specs or c.table or c.assets):
            self.text((0.97, 1.75, 11.39, 1.15), c.title, 44)
            self.deck.rect(self.slide, 0.97, 3.02, 2.20, 0.04, fill=self.accent, radius=0, name=f"rule_s{self.spec.slide_index}_0")
            self.text((0.97, 3.30, 10.20, 3.10), c.summary, 24, color=self.secondary, bold=False)
            self.render_path = "editorial_statement"
            return self
        if pref == "stacked_copy":
            self.copy(0.97, 0.48, 11.39, 6.54, size=39)
            self.render_path = "stacked_copy"
            return self

        if (len(c.metrics) == 1 and not (c.points or c.specs)
              and _required_height(c.summary, 10.41) <= 1.3 and _required_height(c.title, 11.63) <= 1.27):
            self.text((0.85, 0.88, 11.63, 1.27), c.title, 32, center=True)
            self.text((0.55, 2.14, 12.23, 2.91), c.metrics[0], 114, color=self.accent, key=self.values[0], center=True)
            self.metric_shapes[0] = self.slide.shapes[-1]
            self.text((0.96, 5.13, 11.41, 1.3), c.summary, 23, color=self.secondary, bold=False, center=True)
            self.render_path = "giant_metric"
        elif self.spec_rows() or self.structured_points() or self.point_layout():
            return self
        elif (c.content_kind == "auto" and self.spec.slide_index > 1 and c.title.strip()
              and _line_units(c.summary) > 45 and not (c.points or c.metrics or c.specs or c.series or c.assets)
              and not self.spec.phrase_actors and len(c.title.splitlines()) == 1):
            fits_split = (
                _line_units(c.title) * 34 <= 4.8 * 67
                and _required_height(c.summary, 6.3, 21) <= 5.6
            )
            fits_editorial = (
                _required_height(c.title, 11.39, 44) <= 1.35
                and _required_height(c.summary, 10.2, 22) <= 3.8
            )
            if fits_split and (self.spec.slide_index % 2 == 0 or self.spec.slide_index == self.total_slides or not fits_editorial):
                title_pt = min(43, int(4.8 * 67 / _line_units(c.title)))
                self.text((0.86, 1.15, 4.8, 5.2), c.title, title_pt, color=self.accent)
                self.text((6.18, 0.95, 6.3, 5.6), c.summary, 23, bold=False)
                self.render_path = "split_feature"
            elif fits_editorial and self.spec.slide_index % 2 == 1:
                self.text((0.97, 1.75, 11.39, 1.15), c.title, 44)
                self.deck.rect(self.slide, 0.97, 3.02, 2.20, 0.04, fill=self.accent, radius=0, name=f"rule_s{self.spec.slide_index}_0")
                self.text((0.97, 3.30, 10.20, 3.10), c.summary, 22, color=self.secondary, bold=False)
                self.render_path = "editorial_statement"
            else:
                self.copy(0.86, 0.8, 11.61, 5.9, center=True, size=56)
                self.render_path = "centered_title"
        elif c.specs or c.points or c.metrics:
            self.copy(0.97, 0.48, 11.39, 6.54, size=39)
            self.render_path = "stacked_copy"
        else:
            self.copy(0.86, 0.8, 11.61, 5.9, center=True, size=56)
            self.render_path = "centered_title"
        return self


def _validate(items):
    if not items:
        raise InvalidParameterError("Supply slides_input to render. Use ArtDirector.design for an outline.")
    for i, c in enumerate(items, 1):
        prism.validate_ui(c)
        if c.relay_scan is not None or c.relay_turn is not None:
            if len(c.assets) != 1 or (c.relay_scan is not None and c.relay_turn is not None) or any((
                c.series, c.summary, c.metrics, c.specs, c.points, c.ui_region, c.ui_lens, c.ui_panel,
                c.ui_nodes, c.ui_tap, c.ui_input, c.text_motion,
            )):
                raise InvalidParameterError("RELAY takes one picture, an optional title and exactly one pose")
            if c.relay_scan is not None:
                try:
                    prism._box(c.relay_scan)
                except InvalidParameterError as exc:
                    raise InvalidParameterError(f"Slide {i}: invalid relay_scan. {exc}") from exc
            if c.relay_turn is not None and (
                not isinstance(c.relay_turn, (list, tuple)) or len(c.relay_turn) != 2
                or not all(isinstance(v, (float, int)) and math.isfinite(v) for v in c.relay_turn)
            ):
                raise InvalidParameterError(f"Slide {i}: relay_turn needs finite yaw and pitch angles")
        if c.content_kind.lower().strip() == "interface" and (len(c.assets) != 1 or c.series):
            raise InvalidParameterError("An interface slide needs exactly one screenshot")
        if not any([c.title.strip(), c.summary.strip(), c.assets, c.series, c.points, c.specs, c.metrics, c.table]):
            raise InvalidParameterError(f"Slide {i} has no content")
        if c.content_kind.lower().strip() == "handoff" and (
            len(c.assets) != 2 or Path(c.assets[0]).resolve() == Path(c.assets[1]).resolve() or c.series
        ):
            raise InvalidParameterError(f"Slide {i}: handoff needs two distinct pictures in outgoing, incoming order")
        if c.text_motion and (
            c.text_motion not in ("cascade", "tracking", "spring")
            or not c.title.strip()
            or c.summary
            or c.assets
            or c.series
            or c.points
            or c.specs
            or c.metrics
        ):
            raise InvalidParameterError("text_motion needs a title-only slide and cascade, tracking or spring")
        if (not isinstance(c.focus, (list, tuple)) or len(c.focus) != 2
                or any(not isinstance(v, (float, int)) or not 0 <= v <= 1 for v in c.focus)):
            raise InvalidParameterError(f"Slide {i} needs a normalized picture focus")
        if not isinstance(c.detail_zoom, (float, int)) or not math.isfinite(c.detail_zoom) or c.detail_zoom < 1:
            raise InvalidParameterError(f"Slide {i} requires detail_zoom >= 1")
        if c.series and (c.assets or any(not math.isfinite(v) or v < 0 for _, v in c.series)):
            raise InvalidParameterError(f"Slide {i} needs a separate, finite, nonnegative chart series")
        for path in c.assets:
            validate_picture(path)


def _norm_val_token(num: float, unit: str) -> str:
    n_str = str(int(num)) if float(num).is_integer() else f"{num:g}"
    return f"{n_str}{unit.strip()}".lower()


def _text_mentions_value(text: str, value: float, unit: str) -> bool:
    """Return True if ``text`` explicitly contains the supplied numeric value and unit."""
    n_str = str(int(value)) if float(value).is_integer() else f"{value:g}"
    u = unit.strip()
    if u:
        pat = re.compile(rf"(?<![\d.,+\-]){re.escape(n_str)}\s*{re.escape(u)}(?![a-zA-Z0-9])")
    else:
        pat = re.compile(rf"(?<![\d.,+\-]){re.escape(n_str)}(?!\d|[.,]\d)")
    return bool(pat.search(text))


def _report_motion(stages, plan, *, strategy: str = "focal_anchor", hybrid=False, photos_only=False, semantic_matches=None):
    """Resolve report & mixed-media pages with semantic metric/entity relay, distinct-photo handoffs,
    anchored local reflow, distance-aware pacing, and replica bindings.

    Strategies:
    - ``"focal_anchor"`` (default): semantic quantity/entity relays, data-to-chart value/bar growth,
      anchored local reflow with stationary margin rails, sparse heading promotes, horizontal pans,
      vertical scrolls, and perceptual anti-repetition guards.
    - ``"full_canvas"``: full offstage panel staging on non-data transitions (A/B comparison).
    """
    if plan.motion_intensity.value == "minimal":
        return
    originals = [list(s.slide.shapes) for s in stages]
    used_promote = 0
    max_promote = 2 if len(stages) >= 6 else 1

    if semantic_matches is None:
        semantic_matches = [
            match_adjacent_slides(l_st.content, r_st.content)
            for l_st, r_st in zip(stages, stages[1:])
        ]

    def eligible(stage):
        c = stage.content
        return bool(
            not (
                c.must_be_static
                or c.assets
                or c.text_motion
                or c.ui_lens
                or c.ui_region is not None
                or c.ui_panel is not None
                or c.ui_input is not None
                or c.ui_tap is not None
                or c.ui_nodes is not None
                or c.relay_scan is not None
                or c.relay_turn is not None
            )
            and c.title.strip()
            and 1 <= len(c.title.splitlines()) <= 3
        )

    def _is_rejected_phrase_promotion_pair(left, right):
        lt = left.content.title.strip().lower()
        rt = right.content.title.strip().lower()
        if lt and lt == rt:
            return True
        if rt and any((p or "").strip().lower() == rt for p in left.content.points):
            return True
        if len(stages) == 2 and lt and any((p or "").strip().lower() == lt for p in right.content.points):
            return True
        return False

    def _movable_shapes(shapes):
        return [
            s for s in shapes
            if not getattr(s, "has_table", False)
            and (getattr(s, "has_text_frame", False) or (s.name or "").startswith("!!bar_"))
            and not (s.name or "").startswith(("!!prism_", "!!shell_", "!!lens_", "!!glow"))
        ]

    def _is_dark_canvas(stage) -> bool:
        from .theme_engine import hex_to_rgb_tuple

        return sum(hex_to_rgb_tuple(stage.deck.theme.color("bg"))) < 120

    def identify(stage, shape):
        if not shape.name.startswith("!!"):
            shape.name = f"!!report_{stage.spec.slide_index}_{shape.shape_id}"
        stage.boxes[shape.name] = (shape.left.inches, shape.top.inches, shape.width.inches, shape.height.inches)
        existing_b = read_binding(shape)
        if existing_b is None or existing_b.get("role") in ("source", "chart_bar"):
            ensure_source_binding(shape)
        return shape.name

    def stage_panel(src, dst, shapes, dx, dy):
        dx_emu = int(round(dx * 914400))
        dy_emu = int(round(dy * 914400))
        for shape in shapes:
            if getattr(shape, "has_table", False):
                continue
            if not getattr(shape, "has_text_frame", False) and not shape.name.startswith("!!bar_"):
                continue
            key = identify(src, shape)
            el = deepcopy(shape._element)
            el.xpath("./p:nvSpPr/p:cNvPr")[0].set("id", str(dst.slide.shapes._next_shape_id))
            el.x, el.y = shape.left + Emu(dx_emu), shape.top + Emu(dy_emu)
            dst.slide.shapes._spTree.insert_element_before(el, "p:extLst")
            dst_shape = dst.slide.shapes[-1]
            bind_offstage_replica(shape, dst_shape, dx_emu=dx_emu, dy_emu=dy_emu)
            x, y, w, h = src.boxes[key]
            dst.boxes[key] = (x + dx, y + dy, w, h)

    def stage_picture(src, dst, pic, dx, dy, actor_name):
        """Stage a distinct picture shape onto ``dst`` using a fresh slide-local image relationship."""
        import io
        dx_emu = int(round(dx * 914400))
        dy_emu = int(round(dy * 914400))
        pic.name = actor_name
        src.boxes[actor_name] = (pic.left.inches, pic.top.inches, pic.width.inches, pic.height.inches)
        if hasattr(pic, "crop_top"):
            src.crops[actor_name] = window(pic)
        blob = pic.image.blob
        dst_pic = dst.slide.shapes.add_picture(
            io.BytesIO(blob),
            pic.left + Emu(dx_emu),
            pic.top + Emu(dy_emu),
            width=pic.width,
            height=pic.height,
        )
        dst_pic.name = actor_name
        for attr in ("crop_left", "crop_top", "crop_right", "crop_bottom"):
            if hasattr(pic, attr) and hasattr(dst_pic, attr):
                setattr(dst_pic, attr, getattr(pic, attr))
        dst_pic.rotation = float(getattr(pic, "rotation", 0.0) or 0.0)
        x, y, w, h = src.boxes[actor_name]
        dst.boxes[actor_name] = (x + dx, y + dy, w, h)
        if hasattr(dst_pic, "crop_top"):
            dst.crops[actor_name] = window(dst_pic)
        return dst_pic

    def _clear_chip_box(stage, label_txt, *, align_right=False, preferred_top=False):
        """Find a guaranteed non-overlapping slot against ALL live visible shapes on ``stage``."""
        cw = min(4.2, max(1.35, _line_units(label_txt) * 24 / 70 + 0.42))
        ch = 0.48
        live = [
            (s.left.inches, s.top.inches, s.left.inches + s.width.inches, s.top.inches + s.height.inches)
            for s in stage.slide.shapes
            if (s.left.inches + s.width.inches > 0 and s.left.inches < stage.w
                and s.top.inches + s.height.inches > 0 and s.top.inches < stage.h
                and not (s.name or "").startswith("glow_"))
        ]

        def _overlaps_any(x, y, w, h, pad=0.10):
            x0, y0, x1, y1 = x - pad, y - pad, x + w + pad, y + h + pad
            return any(max(x0, bx0) < min(x1, bx1) and max(y0, by0) < min(y1, by1) for bx0, by0, bx1, by1 in live)

        y_candidates = [0.20, stage.h - 0.62, 0.72, stage.h - 1.18] if preferred_top else [stage.h - 0.62, 0.20, stage.h - 1.18, 0.72]
        x_candidates = [stage.w - cw - 0.97, 0.97, (stage.w - cw) / 2, stage.w - cw - 3.6, 3.6] if align_right else [0.97, stage.w - cw - 0.97, (stage.w - cw) / 2, 3.6, stage.w - cw - 3.6]
        for cy in y_candidates:
            for cx in x_candidates:
                cx_c = max(0.62, min(stage.w - cw - 0.62, cx))
                cy_c = max(0.14, min(stage.h - ch - 0.14, cy))
                if not _overlaps_any(cx_c, cy_c, cw, ch, pad=0.08):
                    return (cx_c, cy_c, cw, ch)
        # Fallback: relax padding
        for cy in y_candidates:
            for cx in x_candidates:
                cx_c = max(0.62, min(stage.w - cw - 0.62, cx))
                cy_c = max(0.14, min(stage.h - ch - 0.14, cy))
                if not _overlaps_any(cx_c, cy_c, cw, ch, pad=0.01):
                    return (cx_c, cy_c, cw, ch)
        return None

    def try_metric_or_entity_relay(left, right, a, b, match):
        """Relay a verified shared quantity (value+unit+role) or whole-token entity across pages."""
        from .replica_sync import read_binding
        from .trajectory import _overlap_window

        if match is None or match.kind not in ("quantity", "entity"):
            return None
        if not match.token or left.content.must_be_static or right.content.must_be_static:
            return None
        if match.distinct_pictures:
            return None
        if any(s.content.assets for s in (left, right)):
            return None

        l_idx, r_idx = left.spec.slide_index, right.spec.slide_index
        is_qty = match.kind == "quantity"
        tok = match.token

        l_src_sh = left.metric_shapes.get(match.left_index) if (is_qty and match.left_field == "metrics") else None
        r_src_sh = right.metric_shapes.get(match.right_index) if (is_qty and match.right_field == "metrics") else None

        def sole_text(shapes):
            hits = [sh for sh in shapes if sh.has_text_frame and sh.text.strip() == tok]
            return hits[0] if len(hits) == 1 else None

        # A standalone value in ordinary copy is already a usable actor.
        if l_src_sh is None:
            l_src_sh = sole_text(a)
        if r_src_sh is None:
            r_src_sh = sole_text(b)
        # A number already embedded in a heading should never be printed again
        # in a corner. Stage the two real text groups as one continuous move.
        if (l_src_sh is None or r_src_sh is None) and "title" in (match.left_field, match.right_field):
            outgoing, incoming = _movable_shapes(a), _movable_shapes(b)
            if not outgoing or not incoming:
                return None
            vertical = (r_src_sh is not None and not is_repetitive("deepen_scroll_y")) or is_repetitive("act_pan_x")
            dx, dy = (0, left.h) if vertical else (left.w, 0)
            stage_panel(left, right, outgoing, -dx, -dy)
            stage_panel(right, left, incoming, dx, dy)
            key = (r_src_sh if r_src_sh is not None else incoming[0]).name
            return {
                "action": "continuous_vertical_scroll" if vertical else "continuous_horizontal_pan",
                "family_tag": "deepen_scroll_y" if vertical else "act_pan_x",
                "key": key,
                "ms": distance_paced_duration_ms("canvas_pan", left.boxes[key], right.boxes[key], slide_w=left.w, slide_h=left.h),
                "all_keys": [sh.name for sh in outgoing + incoming],
            }
        # Reserve both slots before changing either page. Never cover existing text.
        slots = {}
        for stage, src, other, top in ((left, l_src_sh, r_src_sh, False), (right, r_src_sh, l_src_sh, True)):
            if src is None:
                label = (other.text.strip() or tok) if other is not None else tok
                box = _clear_chip_box(stage, label, align_right=True, preferred_top=top)
                if box is None:
                    return None
                slots[id(stage)] = box

        # Never rename a shape that already participates in a replica binding!
        l_bound = l_src_sh is not None and read_binding(l_src_sh) is not None
        r_bound = r_src_sh is not None and read_binding(r_src_sh) is not None
        default_key = f"!!{'metric' if is_qty else 'entity'}_relay_{l_idx}_{r_idx}"
        if l_bound and l_src_sh.name.startswith("!!"):
            relay_key = l_src_sh.name
        elif r_bound and r_src_sh.name.startswith("!!"):
            relay_key = r_src_sh.name
        else:
            relay_key = default_key

        # Guard against collision with an unrelated shape on either slide
        existing_l_names = {s.name for s in left.slide.shapes if l_src_sh is None or int(s.shape_id) != int(l_src_sh.shape_id)}
        existing_r_names = {s.name for s in right.slide.shapes if r_src_sh is None or int(s.shape_id) != int(r_src_sh.shape_id)}
        if relay_key in existing_l_names or relay_key in existing_r_names:
            return None

        moved_keys: list[str] = []
        used_l_ids: set[int] = set()
        used_r_ids: set[int] = set()

        def _make_chip(stage, label_txt):
            box = slots[id(stage)]
            stage.text(box, label_txt, 24, key=relay_key, color=stage.accent)
            return stage.slide.shapes[-1]

        def _adopt(stage, sh):
            old_name = sh.name
            if old_name != relay_key:
                sh.name = relay_key
                if old_name in stage.boxes:
                    stage.boxes.pop(old_name, None)
            stage.boxes[relay_key] = (sh.left.inches, sh.top.inches, sh.width.inches, sh.height.inches)

        if l_src_sh is not None and r_src_sh is not None:
            if l_bound and r_bound and l_src_sh.name != r_src_sh.name:
                return None
            _adopt(left, l_src_sh)
            _adopt(right, r_src_sh)
            ensure_source_binding(r_src_sh)
            ensure_source_binding(l_src_sh)
            used_l_ids.add(int(l_src_sh.shape_id))
            used_r_ids.add(int(r_src_sh.shape_id))
            moved_keys.append(relay_key)
        elif r_src_sh is not None:
            _adopt(right, r_src_sh)
            chip_txt = r_src_sh.text.strip() or tok
            l_chip = _make_chip(left, chip_txt)
            bind_preview_replica(
                r_src_sh,
                l_chip,
                anchor_side="right",
                anchor_edge_emu=int(l_chip.left + l_chip.width),
                max_w_emu=int(round(4.4 * 914400)),
                base_pt=24,
            )
            used_r_ids.add(int(r_src_sh.shape_id))
            moved_keys.append(relay_key)
        elif l_src_sh is not None:
            _adopt(left, l_src_sh)
            chip_txt = l_src_sh.text.strip() or tok
            r_chip = _make_chip(right, chip_txt)
            bind_preview_replica(
                l_src_sh,
                r_chip,
                anchor_side="right",
                anchor_edge_emu=int(r_chip.left + r_chip.width),
                max_w_emu=int(round(4.4 * 914400)),
                base_pt=24,
            )
            used_l_ids.add(int(l_src_sh.shape_id))
            moved_keys.append(relay_key)
        else:
            l_chip = _make_chip(left, tok)
            r_chip = _make_chip(right, tok)
            ensure_source_binding(r_chip)
            bind_preview_replica(
                r_chip,
                l_chip,
                anchor_side="right",
                anchor_edge_emu=int(l_chip.left + l_chip.width),
                max_w_emu=int(round(4.2 * 914400)),
                base_pt=24,
            )
            moved_keys.append(relay_key)

        # Helper to compute OBB (x0, y0, x1, y1) and count crossings against relay_key
        def _obb(b_tuple):
            return (b_tuple[0], b_tuple[1], b_tuple[0] + b_tuple[2], b_tuple[1] + b_tuple[3])

        l_rbox = _obb(left.boxes[relay_key])
        r_rbox = _obb(right.boxes[relay_key])
        out_shapes = [s for s in _movable_shapes(a) if int(s.shape_id) not in used_l_ids]
        in_shapes = [s for s in _movable_shapes(b) if int(s.shape_id) not in used_r_ids]

        def _sh_obb(sh, dx=0.0, dy=0.0):
            return (sh.left.inches + dx, sh.top.inches + dy, sh.left.inches + sh.width.inches + dx, sh.top.inches + sh.height.inches + dy)

        def _crosses_relay(sh, dx, dy, is_out):
            s_a, s_b = (_sh_obb(sh), _sh_obb(sh, dx, dy)) if is_out else (_sh_obb(sh, dx, dy), _sh_obb(sh))
            return _overlap_window(s_a, s_b, l_rbox, r_rbox) is not None

        # Choose the quadrant-compliant lane (OUT: LEFT/TOP, IN: RIGHT/BOTTOM) that minimizes crossings
        out_lanes = [(-left.w, 0.0), (0.0, -left.h)]
        in_lanes = [(left.w, 0.0), (0.0, left.h)]
        best_lane = (0.0, -left.h, left.w, 0.0)
        best_cross = 10**9
        for odx, ody in out_lanes:
            for idx_in, idy_in in in_lanes:
                # Also reject lanes where outgoing & incoming cross each other
                c_rel = sum(_crosses_relay(s, odx, ody, True) for s in out_shapes) + sum(_crosses_relay(s, idx_in, idy_in, False) for s in in_shapes)
                c_pair = sum(
                    _overlap_window(_sh_obb(so), _sh_obb(so, odx, ody), _sh_obb(si, idx_in, idy_in), _sh_obb(si)) is not None
                    for so in out_shapes for si in in_shapes
                )
                tot = c_rel * 2 + c_pair
                if tot < best_cross:
                    best_cross = tot
                    best_lane = (odx, ody, idx_in, idy_in)
        odx, ody, idx_in, idy_in = best_lane

        # The moving lead already supplies continuity. Do not send secondary
        # copy across it (or across another incoming line), even on black.
        safe_in = [s for s in in_shapes if not _crosses_relay(s, idx_in, idy_in, False)]
        safe_out = [
            so for so in out_shapes if not _crosses_relay(so, odx, ody, True)
            and not any(_overlap_window(_sh_obb(so), _sh_obb(so, odx, ody), _sh_obb(si, idx_in, idy_in), _sh_obb(si)) is not None for si in safe_in)
        ]
        if safe_out and not left.table_shapes:
            stage_panel(left, right, safe_out, odx, ody)
            for s in safe_out:
                if s.name and s.name not in moved_keys:
                    moved_keys.append(s.name)
        if safe_in:
            stage_panel(right, left, safe_in, idx_in, idy_in)
            for s in safe_in:
                if s.name and s.name not in moved_keys:
                    moved_keys.append(s.name)

        l_box = left.boxes.get(relay_key)
        r_box = right.boxes.get(relay_key)
        base_kind = "local_metric_relay" if is_qty else "entity_relay"
        ms = distance_paced_duration_ms(base_kind, l_box, r_box, slide_w=left.w, slide_h=left.h)
        return {
            "action": "object_to_typography" if (not is_qty and match.right_field == "title") else "multi_actor_reflow",
            "family_tag": "metric_relay" if is_qty else "entity_relay",
            "key": relay_key,
            "ms": ms,
            "all_keys": moved_keys,
            "timing_basis": f"{base_kind}:distance_paced({ms}ms)",
        }

    def try_distinct_photo_handoff(left, right, a, b, match):
        """Stage distinct dominant pictures via run-scoped names (zero asset swap, preserves same-image runs)."""
        if match is None or not match.distinct_pictures:
            return None
        if any(
            s.content.must_be_static or s.content.text_motion or s.content.ui_lens
            or s.content.relay_scan or s.content.relay_turn
            for s in (left, right)
        ):
            return None
        if not left.photo_shapes or not right.photo_shapes:
            return None
        if any(s.name.startswith(("!!prism_", "!!shell_", "!!lens_")) for s in (*left.photo_shapes, *right.photo_shapes)):
            return None
        if len(left.photo_shapes) != 1 or len(right.photo_shapes) != 1:
            return None

        lp = left.photo_shapes[0]
        rp = right.photo_shapes[0]
        out_name, in_name = lp.name, rp.name
        if not out_name or not in_name or out_name == in_name:
            return None
        if out_name in {s.name for s in right.slide.shapes} or in_name in {s.name for s in left.slide.shapes}:
            return None

        # Keep each home picture's canonical run-scoped name & boxes intact so
        # adjacent same-image runs (AAB, BAA, BAAB, ABB, ABBA) stay unbroken!
        stage_picture(left, right, lp, -left.w, 0, out_name)
        stage_picture(right, left, rp, left.w, 0, in_name)

        moved_keys = [in_name, out_name]
        # Coordinate non-table native copy along the same horizontal handoff
        l_txt = [s for s in _movable_shapes(a) if s.name not in {sh.name for sh in right.slide.shapes}]
        r_txt = [s for s in _movable_shapes(b) if s.name not in {sh.name for sh in left.slide.shapes}]
        if l_txt:
            stage_panel(left, right, l_txt, -left.w, 0)
            for s in l_txt:
                if s.name and s.name not in moved_keys:
                    moved_keys.append(s.name)
        if r_txt:
            stage_panel(right, left, r_txt, left.w, 0)
            for s in r_txt:
                if s.name and s.name not in moved_keys:
                    moved_keys.append(s.name)

        l_box = left.boxes.get(in_name)
        r_box = right.boxes.get(in_name)
        ms = distance_paced_duration_ms("dual_photo_handoff", l_box, r_box, slide_w=left.w, slide_h=left.h)
        return {
            "action": "continuous_horizontal_pan",
            "family_tag": "dual_photo_handoff",
            "key": in_name,
            "ms": ms,
            "all_keys": moved_keys,
            "timing_basis": f"dual_photo_handoff:distance_paced({ms}ms)",
        }

    def try_text_photo_handoff(left, right, a, b, *, vertical=False):
        """Coordinate a one-side photo <-> text/table boundary without renaming home pictures or touching native tables."""
        l_pics = left.photo_shapes
        r_pics = right.photo_shapes
        if bool(l_pics) == bool(r_pics):
            return None
        pic = (l_pics or r_pics)[0]
        if len(l_pics or r_pics) != 1:
            return None
        if pic.name.startswith(("!!prism_", "!!shell_", "!!lens_")):
            return None
        if any(
            s.content.must_be_static or s.content.text_motion or s.content.ui_lens
            or s.content.ui_region is not None or s.content.ui_panel is not None
            or s.content.relay_scan is not None or s.content.relay_turn is not None
            for s in (left, right)
        ):
            return None
        pic_name = pic.name
        if not pic_name:
            return None
        if l_pics and pic_name in {s.name for s in right.slide.shapes}:
            return None
        if r_pics and pic_name in {s.name for s in left.slide.shapes}:
            return None

        dx, dy = (0.0, left.h) if vertical else (left.w, 0.0)
        if l_pics:
            stage_picture(left, right, pic, -dx, -dy, pic_name)
        else:
            stage_picture(right, left, pic, dx, dy, pic_name)

        moved_keys = [pic_name]
        l_txt = [s for s in _movable_shapes(a) if s.name not in {sh.name for sh in right.slide.shapes}]
        r_txt = [s for s in _movable_shapes(b) if s.name not in {sh.name for sh in left.slide.shapes}]
        if l_txt:
            stage_panel(left, right, l_txt, -dx, -dy)
            for s in l_txt:
                if s.name and s.name not in moved_keys:
                    moved_keys.append(s.name)
        if r_txt:
            stage_panel(right, left, r_txt, dx, dy)
            for s in r_txt:
                if s.name and s.name not in moved_keys:
                    moved_keys.append(s.name)

        l_box = left.boxes.get(pic_name)
        r_box = right.boxes.get(pic_name)
        ms = distance_paced_duration_ms("dual_photo_handoff", l_box, r_box, slide_w=left.w, slide_h=left.h)
        return {
            "action": "continuous_vertical_scroll" if vertical else "continuous_horizontal_pan",
            "family_tag": "text_photo_y" if vertical else "text_photo_x",
            "key": pic_name,
            "ms": ms,
            "all_keys": moved_keys,
            "timing_basis": f"text_photo_handoff:distance_paced({ms}ms)",
        }

    def reveal_top_rows(left, right, outgoing, incoming):
        """Bring the top band down without sweeping text across the rows below."""
        edge = max((s.top + s.height) / 914400 for s in incoming)
        stage_panel(left, right, outgoing, 0, left.h * 1.3)
        stage_panel(right, left, incoming, 0, -edge - .16)

    def try_data_to_chart(left, right, a, b):
        """If ``left`` mentions >=2 values from ``right``'s chart, glide values into chart and grow bars."""
        if not right.chart_bars or left.content.series != [] or not eligible(left):
            return None
        left_blob = "\n".join([left.content.title, left.content.summary, *left.content.points, *(v for pair in left.content.specs for v in pair)])
        matched = [item for item in right.chart_bars if item[1] is not None and _text_mentions_value(left_blob, item[2], right.content.unit)]
        if len(matched) < 2:
            return None
        n = len(right.chart_bars)
        # Pair each value with its seed in a single line. The chart unfolds
        # from left to right into top-to-bottom order, with no crossing paths.
        if n > 3 or any(v <= 0 for _, _, v, _, _ in right.chart_bars):
            return None
        stride = 3.8
        chip_w = 1.38
        if any(_line_units(item[3]) * 20 / 70 + .15 > chip_w for item in right.chart_bars):
            return None
        chip_y_base = left.h - .95
        rule_y = chip_y_base - .14
        x_start = (left.w - n * stride) / 2
        bottom = max(s.top.inches + s.height.inches for s in a)
        if bottom > rule_y - 0.08:
            return None
        rule_key = f"!!anchor_rule_{left.spec.slide_index}_{right.spec.slide_index}"
        ry_chart = max(0.35, min(s.top.inches for s in b[1:]) - 0.16)
        left_rule = left.deck.rect(left.slide, x_start, rule_y, n * stride - .22, 0.025, fill=left.accent, radius=0, name=rule_key)
        right_rule = right.deck.rect(right.slide, 5.92, ry_chart, 4.29, 0.025, fill=right.accent, radius=0, name=rule_key)
        left.boxes[rule_key] = (left_rule.left.inches, left_rule.top.inches, left_rule.width.inches, left_rule.height.inches)
        right.boxes[rule_key] = (right_rule.left.inches, right_rule.top.inches, right_rule.width.inches, right_rule.height.inches)
        moved_keys = []
        # Ensure clean vertical spacing between left_rule and right_rule so heading/rule paths don't collide
        bar_order = sorted(range(n), key=lambda idx: right.chart_bars[idx][0].top.inches)
        for rank, idx_c in enumerate(bar_order):
            bar, val_sh, _val, val_text, _label = right.chart_bars[idx_c]
            seed_x = x_start + rank * stride
            bkey = bar.name
            seed_bar = left.deck.rect(
                left.slide,
                seed_x,
                chip_y_base + .14,
                .32,
                bar.height.inches,
                fill=left.deck.theme.gradient("brand_grad"),
                radius=0.05,
                name=bkey,
            )
            left.boxes[bkey] = (seed_bar.left.inches, seed_bar.top.inches, seed_bar.width.inches, seed_bar.height.inches)
            moved_keys.append(bkey)
            if val_sh is not None:
                vkey = val_sh.name
                ensure_source_binding(val_sh)
                vx = seed_x + .46
                vw = chip_w
                left.text((vx, chip_y_base, vw, .41), val_text, 20, key=vkey, color=left.accent)
                prv_sh = left.slide.shapes[-1]
                bind_preview_replica(
                    val_sh,
                    prv_sh,
                    anchor_side="left",
                    anchor_edge_emu=int(round(vx * 914400)),
                    max_w_emu=int(round(vw * 914400)),
                    base_pt=20,
                )
                moved_keys.append(vkey)
        # Bring the heading in from the left, clear of the unfolding values.
        key = identify(right, b[0])
        stage_panel(right, left, [b[0]], -left.w, 0)
        lead_key = moved_keys[0] if moved_keys else key
        ms = 920
        return {
            "action": "number_to_chart",
            "family_tag": "data_chart",
            "key": lead_key,
            "ms": ms,
            "all_keys": [*moved_keys, key, rule_key],
        }

    def try_local_reflow(left, right, a, b, is_grid_target=False):
        """Keep a margin accent rail/rule anchored while staggering content along non-crossing paths."""
        if not b or not getattr(b[0], "has_text_frame", False):
            return None
        key = identify(right, b[0])
        left_title = a[0] if a and getattr(a[0], "has_text_frame", False) else None
        if left_title is None:
            return None

        # Check whether the slide background is dark so outgoing/incoming ink avoids black_frames
        dark_canvas = _is_dark_canvas(left) or _is_dark_canvas(right)

        # Content-driven matched spec label previews (only on light canvases so unmatched exits never flash black)
        left_bottom = max(s.top.inches + s.height.inches for s in a)
        spec_matches: list[tuple[str, Any]] = []
        if not is_grid_target and not dark_canvas and right.content.specs and left_bottom <= left.h - 1.05:
            left_blob = "\n".join([left.content.title, left.content.summary, *left.content.points])
            for label, _val in right.content.specs:
                lbl = label.strip()
                if 2 <= len(lbl) <= 10 and lbl in left_blob:
                    target_sh = next((s for s in b[1:] if getattr(s, "has_text_frame", False) and s.text.strip() == lbl), None)
                    if target_sh is not None:
                        spec_matches.append((lbl, target_sh))

        moved_keys = [key]
        anchor_id = -1
        matched_target_ids: set[int] = set()

        if spec_matches:
            chip_y = left.h - 0.78
            next_chip_x = 0.97
            for lbl, target_sh in spec_matches[:2]:
                skey = identify(right, target_sh)
                cw = _line_units(lbl) * 18 / 70 + 0.34
                chip_x = max(next_chip_x, target_sh.left.inches)
                if chip_x + cw > left.w - 0.97:
                    chip_x = next_chip_x
                if chip_x + cw > left.w - 0.97:
                    break
                left.text((chip_x, chip_y, cw, 0.44), lbl, 18, key=skey, color=left.accent)
                prv_sh = left.slide.shapes[-1]
                bind_preview_replica(
                    target_sh,
                    prv_sh,
                    anchor_side="left",
                    anchor_edge_emu=int(round(chip_x * 914400)),
                    max_w_emu=int(round(max(cw, 2.4) * 914400)),
                    base_pt=18,
                )
                moved_keys.insert(0, skey)
                matched_target_ids.add(int(target_sh.shape_id))
                next_chip_x = chip_x + cw + 0.35

        # Strictly enforce quadrant invariant: outgoing in TOP/LEFT, incoming in BOTTOM/RIGHT.
        if is_grid_target:
            stage_panel(left, right, a, 0, -left.h)
            stage_panel(right, left, [b[0]], 0, left.h)
            cols: dict[float, list[Any]] = {}
            for sh in b[1:]:
                if int(sh.shape_id) == anchor_id or not getattr(sh, "has_text_frame", False):
                    continue
                cols.setdefault(round(sh.left.inches, 1), []).append(sh)
            for col_idx, col_key in enumerate(sorted(cols)):
                dy = left.h + 0.30 + col_idx * 0.85
                stage_panel(right, left, cols[col_key], 0, dy)
                for sh in cols[col_key]:
                    if sh.name and sh.name not in moved_keys:
                        moved_keys.append(sh.name)
        elif matched_target_ids:
            ref_bot = max(s.top.inches + s.height.inches for s in b[1:] if int(s.shape_id) in matched_target_ids)
            stage_panel(right, left, [b[0]], left.w, 0)
            for sh in b[1:]:
                if int(sh.shape_id) == anchor_id or int(sh.shape_id) in matched_target_ids:
                    continue
                if not getattr(sh, "has_text_frame", False):
                    continue
                if sh.top.inches >= ref_bot - 0.05:
                    stage_panel(right, left, [sh], 0, left.h)
                else:
                    stage_panel(right, left, [sh], left.w, 0)
                if sh.name and sh.name not in moved_keys:
                    moved_keys.append(sh.name)
        else:
            stage_panel(left, right, a, -left.w, 0)
            # The previous boundary may have left an exiting title on
            # the right rail. Reserve space for the next title as well.
            title_dx, _ = _ensure_group_clear(left, [_sh_obb(b[0])], left.w, 0, axis="x", direction=1, pad=.01)
            stage_panel(right, left, [b[0]], title_dx, 0)
            bands: dict[float, list[Any]] = {}
            for sh in b[1:]:
                if int(sh.shape_id) == anchor_id or not getattr(sh, "has_text_frame", False):
                    continue
                bands.setdefault(round(sh.top.inches * 2) / 2, []).append(sh)
            for row_idx, row_key in enumerate(sorted(bands)):
                dx = left.w + 0.55 * (row_idx + 1)
                stage_panel(right, left, bands[row_key], dx, 0)
                for sh in bands[row_key]:
                    if sh.name and sh.name not in moved_keys:
                        moved_keys.append(sh.name)

        action = "bento_magnetic_merge" if is_grid_target else "multi_actor_reflow"
        family_tag = "grid_assemble" if is_grid_target else "local_reflow"
        lead = moved_keys[0] if matched_target_ids else key
        return {
            "action": action,
            "family_tag": family_tag,
            "key": lead,
            "ms": 780 if is_grid_target else 760,
            "all_keys": moved_keys,
        }

    history: list[str] = []
    used_actions: list[str] = []
    prev_durations: list[int] = []

    def is_repetitive(tag: str) -> bool:
        if history and history[-1] == tag:
            return True
        if len(history) >= 3 and history[-2] == tag and history[-3] == history[-1]:
            return True
        return False

    def _safe_for_photo_adapter(l_stage, r_stage) -> bool:
        return not any(
            s.content.must_be_static or s.content.text_motion or s.content.ui_lens
            or s.content.ui_region is not None or s.content.ui_panel is not None
            or s.content.relay_scan is not None or s.content.relay_turn is not None
            for s in (l_stage, r_stage)
        )

    def _record_beat_result(l_stage, r_stage, beat_obj, res, reason: str, *, track_history: bool = True) -> None:
        if track_history:
            history.append(res["family_tag"])
        used_actions.append(res["action"])
        prev_durations.append(int(res["ms"]))
        beat_obj.transition_kind = "morph"
        beat_obj.reason = reason
        beat_obj.recommended_transition = res["action"]
        beat_obj.duration_ms = res["ms"]
        beat_obj.timing_basis = res.get("timing_basis") or f"{res['family_tag']}:{res['ms']}ms"
        beat_obj.handoff_actor = res["key"]
        persisting = [res["key"]]
        for k in res["all_keys"]:
            if k != res["key"] and k in l_stage.boxes and k in r_stage.boxes and k not in persisting:
                persisting.append(k)
        beat_obj.persisting_actors = persisting
        for st in (l_stage, r_stage):
            st.spec.subjects.extend(k for k in beat_obj.persisting_actors if k not in st.spec.subjects)

    # Pass 0: Pre-split inline single-line quantity shapes before any earlier transition renames them to !!report_*
    if not photos_only:
        for i_p, (l_st, r_st) in enumerate(zip(stages, stages[1:])):
            m_p = semantic_matches[i_p] if i_p < len(semantic_matches) else None
            if m_p is None or m_p.kind != "quantity" or not m_p.token:
                continue
            if l_st.photo_shapes or r_st.photo_shapes or l_st.content.assets or r_st.content.assets:
                continue
            if l_st.content.must_be_static or r_st.content.must_be_static or l_st.content.text_motion or r_st.content.text_motion:
                continue
            tok = m_p.token
            parts = tok.split()
            pat = re.compile(r"(?<![\d.+-])" + r"\s*".join(map(re.escape, parts)) + r"(?![.\dA-Za-z])")
            relay_key = f"!!metric_relay_{l_st.spec.slide_index}_{r_st.spec.slide_index}"
            l_exact = [s for s in originals[i_p] if getattr(s, "has_text_frame", False) and s.text.strip() == tok]
            r_exact = [s for s in originals[i_p + 1] if getattr(s, "has_text_frame", False) and s.text.strip() == tok]
            l_has_metric = m_p.left_field == "metrics" and l_st.metric_shapes.get(m_p.left_index) is not None
            r_has_metric = m_p.right_field == "metrics" and r_st.metric_shapes.get(m_p.right_index) is not None
            if (l_exact or l_has_metric) and not (r_exact or r_has_metric):
                hits = [s for s in originals[i_p + 1] if getattr(s, "has_text_frame", False) and pat.search(s.text or "")]
                if len(hits) == 1:
                    res_sp = split_inline_quantity_shape(r_st, hits[0], tok, relay_key)
                    if res_sp is not None:
                        tok_sh, _comp_sh = res_sp
                        src_sh = l_st.metric_shapes.get(m_p.left_index) if l_has_metric else l_exact[0]
                        old_src_nm = src_sh.name
                        if old_src_nm != relay_key and relay_key not in {s.name for s in l_st.slide.shapes}:
                            src_sh.name = relay_key
                            l_st.boxes.pop(old_src_nm, None)
                            l_st.boxes[relay_key] = (src_sh.left.inches, src_sh.top.inches, src_sh.width.inches, src_sh.height.inches)
                        ensure_source_binding(src_sh)
                        bind_preview_replica(
                            src_sh, tok_sh, anchor_side="left",
                            anchor_edge_emu=int(tok_sh.left),
                            max_w_emu=int(round(max(tok_sh.width.inches, 2.8) * 914400)),
                            base_pt=int(round(tok_sh.text_frame.paragraphs[0].runs[0].font.size.pt)) if tok_sh.text_frame.paragraphs[0].runs and tok_sh.text_frame.paragraphs[0].runs[0].font.size else 24,
                        )
                        originals[i_p + 1] = list(r_st.slide.shapes)
            elif (r_exact or r_has_metric) and not (l_exact or l_has_metric):
                hits = [s for s in originals[i_p] if getattr(s, "has_text_frame", False) and pat.search(s.text or "")]
                if len(hits) == 1:
                    res_sp = split_inline_quantity_shape(l_st, hits[0], tok, relay_key)
                    if res_sp is not None:
                        tok_sh, _comp_sh = res_sp
                        src_sh = r_st.metric_shapes.get(m_p.right_index) if r_has_metric else r_exact[0]
                        old_src_nm = src_sh.name
                        if old_src_nm != relay_key and relay_key not in {s.name for s in r_st.slide.shapes}:
                            src_sh.name = relay_key
                            r_st.boxes.pop(old_src_nm, None)
                            r_st.boxes[relay_key] = (src_sh.left.inches, src_sh.top.inches, src_sh.width.inches, src_sh.height.inches)
                        ensure_source_binding(src_sh)
                        bind_preview_replica(
                            src_sh, tok_sh, anchor_side="left",
                            anchor_edge_emu=int(tok_sh.left),
                            max_w_emu=int(round(max(tok_sh.width.inches, 2.8) * 914400)),
                            base_pt=int(round(tok_sh.text_frame.paragraphs[0].runs[0].font.size.pt)) if tok_sh.text_frame.paragraphs[0].runs and tok_sh.text_frame.paragraphs[0].runs[0].font.size else 24,
                        )
                        originals[i_p] = list(l_st.slide.shapes)

    for i, (left, right, beat) in enumerate(zip(stages, stages[1:], plan.storyboard)):
        match = semantic_matches[i] if i < len(semantic_matches) else None
        if match is not None and not beat.semantic_link:
            beat.semantic_link = as_serializable_dict(match)
        if photos_only:
            if (beat.transition_kind == "fade" and match is not None and match.distinct_pictures
                    and beat.duration_ms >= 280):
                dres = None
                if _safe_for_photo_adapter(left, right):
                    cand = select_and_execute_photo_edge(
                        left, right, originals[i], originals[i + 1],
                        distinct_pair=True,
                        history=history,
                        used_actions=used_actions,
                        prev_durations=prev_durations,
                        identify_fn=identify,
                        beat=beat,
                    )
                    if cand is not None and "fallback_sweep" not in cand:
                        dres = cand
                if dres is None:
                    dres = try_distinct_photo_handoff(left, right, originals[i], originals[i + 1], match)
                if dres is not None:
                    _record_beat_result(left, right, beat, dres, "dual_photo_handoff")
            continue
        if hybrid:
            # 1. Distinct dominant photo boundary in hybrid decks -> choose best photo choreography
            if (beat.transition_kind == "fade" and match is not None and match.distinct_pictures
                    and beat.duration_ms >= 280):
                dres = None
                if _safe_for_photo_adapter(left, right):
                    cand = select_and_execute_photo_edge(
                        left, right, originals[i], originals[i + 1],
                        distinct_pair=True,
                        history=history,
                        used_actions=used_actions,
                        prev_durations=prev_durations,
                        identify_fn=identify,
                        beat=beat,
                    )
                    if cand is not None and "fallback_sweep" not in cand:
                        dres = cand
                if dres is None:
                    dres = try_distinct_photo_handoff(left, right, originals[i], originals[i + 1], match)
                if dres is not None:
                    _record_beat_result(left, right, beat, dres, "dual_photo_handoff")
                    continue
            # 2. One-side photo <-> text/table boundary -> coordinate photo + non-table text cleanly
            if (beat.transition_kind == "fade" and not beat.persisting_actors and beat.duration_ms >= 240
                    and (bool(left.photo_shapes) != bool(right.photo_shapes))):
                tp_res = None
                if _safe_for_photo_adapter(left, right):
                    cand = select_and_execute_photo_edge(
                        left, right, originals[i], originals[i + 1],
                        distinct_pair=False,
                        history=history,
                        used_actions=used_actions,
                        prev_durations=prev_durations,
                        identify_fn=identify,
                        beat=beat,
                    )
                    if cand is not None and "fallback_sweep" not in cand:
                        tp_res = cand
                if tp_res is None:
                    tp_res = try_text_photo_handoff(left, right, originals[i], originals[i + 1], vertical=bool(history and history[-1] == "text_photo_x"))
                if tp_res is not None:
                    _record_beat_result(left, right, beat, tp_res, "text_photo_handoff")
                    continue
            # 3. Metric/entity semantic relay across plain hybrid pages (zero PRISM/image interference)
            if (beat.transition_kind == "fade" and match is not None and match.kind in ("quantity", "entity")
                    and not left.content.assets and not right.content.assets
                    and not left.content.must_be_static and not right.content.must_be_static
                    and not left.content.text_motion and not right.content.text_motion
                    and beat.duration_ms >= 280):
                mres = None
                if match.kind == "quantity":
                    mres = exec_inline_metric_relay(left, right, originals[i], originals[i + 1], match, identify, prev_durations=prev_durations)
                if mres is None:
                    mres = try_metric_or_entity_relay(left, right, originals[i], originals[i + 1], match)
                if mres is not None:
                    _record_beat_result(left, right, beat, mres, f"semantic_{match.kind}_relay")
                    continue
            # 3. At a chapter boundary between media and a plain data page,
            # stage native copy only. Never duplicate a UI screenshot, its
            # slide-local image relationship or a PRISM control.
            if (beat.transition_kind != "fade" or beat.reason != "new_subject"
                    or beat.persisting_actors or beat.duration_ms < 280
                    or (left.render_path not in ("chart_bars", "summary_grid", "table_focus", "table_split")
                        and right.render_path not in ("chart_bars", "summary_grid", "table_focus", "table_split"))
                    or bool(left.content.assets) == bool(right.content.assets)
                    or any(s.content.must_be_static or s.content.text_motion
                           or s.spec.phrase_actors or s.content.relay_scan or s.content.relay_turn
                           or s.content.ui_lens for s in (left, right))):
                continue
            a, b = [
                [s for s in group if s.has_text_frame
                 and (s.text.strip() or s.name.startswith(("!!bar_", "rule_s")))
                 and not s.name.startswith(("!!prism_", "!!shell_"))]
                for group in originals[i:i + 2]
            ]
            if (not a or not b or a[0].text != left.content.title or b[0].text != right.content.title
                    or not b[0].text.strip() or any(s.name in right.boxes for s in a)
                    or any(s.name in left.boxes for s in b)):
                continue
            lateral = left.render_path == "chart_bars"
            dx, dy = (left.w, 0) if lateral else (0, left.h)
            if right.render_path == "summary_grid" and len(right.content.points) > 2:
                b = [s for s in b if s.top.inches < right.h / 2]
                reveal_top_rows(left, right, a, b)
            else:
                stage_panel(left, right, a, -dx, -dy)
                stage_panel(right, left, b, dx, dy)
            beat.transition_kind = "morph"
            beat.reason = "report_reading"
            beat.recommended_transition = "continuous_horizontal_pan" if lateral else "continuous_vertical_scroll"
            beat.duration_ms = 880 if lateral else 820
            beat.timing_basis = f"hybrid_chapter:{beat.duration_ms}ms"
            beat.handoff_actor = b[0].name
            beat.persisting_actors = [shape.name for shape in (b + a)]
            for stage in (left, right):
                stage.spec.subjects.extend(k for k in beat.persisting_actors if k not in stage.spec.subjects)
            history.append("act_pan_x" if lateral else "deepen_scroll_y")
            used_actions.append(beat.recommended_transition)
            prev_durations.append(beat.duration_ms)
            continue

        # Research / general report profile: handle distinct-photo and one-side text<->photo handoffs
        if (beat.transition_kind == "fade" and not beat.persisting_actors and beat.duration_ms >= 240
                and match is not None and match.distinct_pictures
                and not left.content.must_be_static and not right.content.must_be_static
                and not left.content.text_motion and not right.content.text_motion):
            dres = None
            if _safe_for_photo_adapter(left, right):
                cand = select_and_execute_photo_edge(
                    left, right, originals[i], originals[i + 1],
                    distinct_pair=True,
                    history=history,
                    used_actions=used_actions,
                    prev_durations=prev_durations,
                    identify_fn=identify,
                    beat=beat,
                )
                if cand is not None and "fallback_sweep" not in cand:
                    dres = cand
            if dres is None:
                dres = try_distinct_photo_handoff(left, right, originals[i], originals[i + 1], match)
            if dres is not None:
                _record_beat_result(left, right, beat, dres, "dual_photo_handoff")
                continue

        if (beat.transition_kind == "fade" and not beat.persisting_actors and beat.duration_ms >= 240
                and (bool(left.photo_shapes) != bool(right.photo_shapes))):
            tp_res = None
            if _safe_for_photo_adapter(left, right):
                cand = select_and_execute_photo_edge(
                    left, right, originals[i], originals[i + 1],
                    distinct_pair=False,
                    history=history,
                    used_actions=used_actions,
                    prev_durations=prev_durations,
                    identify_fn=identify,
                    beat=beat,
                )
                if cand is not None and "fallback_sweep" not in cand:
                    tp_res = cand
            if tp_res is None:
                tp_res = try_text_photo_handoff(left, right, originals[i], originals[i + 1], vertical=bool(history and history[-1] == "text_photo_x"))
            if tp_res is not None:
                _record_beat_result(left, right, beat, tp_res, "text_photo_handoff")
                continue

        # Never force a generic pan/scroll over a chart->metric boundary with mismatched labels
        if (left.content.series and right.content.metrics
                and not beat.persisting_actors
                and not (match is not None and match.kind == "quantity")):
            history.clear()
            continue

        if _is_rejected_phrase_promotion_pair(left, right) and not beat.persisting_actors:
            history.clear()
            continue

        if (beat.transition_kind != "fade" or beat.reason not in ("research_reading", "reading", "new_subject", "layout", "closing")
                or beat.persisting_actors or not eligible(left) or not eligible(right)):
            # Also allow a verified single-metric relay even when transition_planner proposed morph or fade
            # with empty persisting_actors on non-photo metric pages
            if (beat.transition_kind == "fade" and beat.reason in ("research_reading", "reading", "new_subject", "layout", "closing")
                    and not left.content.must_be_static and not right.content.must_be_static
                    and not left.content.assets and not right.content.assets
                    and not left.content.text_motion and not right.content.text_motion
                    and match is not None and match.kind in ("quantity", "entity") and beat.duration_ms >= 240):
                a_raw, b_raw = _movable_shapes(originals[i]), _movable_shapes(originals[i + 1])
                mres = None
                if match.kind == "quantity":
                    mres = exec_inline_metric_relay(left, right, a_raw, b_raw, match, identify, prev_durations=prev_durations)
                if mres is None:
                    mres = try_metric_or_entity_relay(left, right, a_raw, b_raw, match)
                if mres is not None:
                    _record_beat_result(left, right, beat, mres, f"semantic_{match.kind}_relay")
                    continue
            history.clear()
            continue

        a = _movable_shapes(originals[i])
        b = _movable_shapes(originals[i + 1])
        title = right.content.title
        if (not a or len(b) < 1 or left.content.title == title or beat.duration_ms < 240
                or not b[0].has_text_frame or b[0].text != title
                or set(left.values) & right.boxes.keys() or set(right.values) & left.boxes.keys()):
            # Still allow semantic quantity/entity relay if titles match or layout only had 1 text shape + table
            if match is not None and match.kind in ("quantity", "entity"):
                mres = None
                if match.kind == "quantity":
                    mres = exec_inline_metric_relay(left, right, a, b, match, identify, prev_durations=prev_durations)
                if mres is None:
                    mres = try_metric_or_entity_relay(left, right, a, b, match)
                if mres is not None:
                    _record_beat_result(left, right, beat, mres, f"semantic_{match.kind}_relay")
                    continue
            history.clear()
            continue

        result = None
        is_closing = i + 1 == len(stages) - 1
        is_dense_table_promote = (
            i == 0
            and right.render_path == "technical_specification"
            and len(b) >= 10
            and min(s.top.inches for s in a) > 1.65
            and used_promote < max_promote
            and _line_units(title) <= 16
            and "\n" not in title
            and not any(getattr(s, "has_text_frame", False) and s.text == title for s in a)
            and max(s.top.inches + s.height.inches for s in a) <= left.h - 1.03
        )

        is_dense_stacked_exit = (
            left.render_path == "technical_specification"
            and right.render_path == "stacked_copy"
            and len(a) + len(b) > 12
            and len(b) > 2
        )

        # 0. Data-to-chart whenever left text explicitly names >= 2 chart values
        if right.render_path == "chart_bars":
            result = try_data_to_chart(left, right, a, b)

        # 1. Window-aware MOTIF choreography (inline metric / chart->metric / radial / split / bento / closing settle)
        if result is None and strategy == "focal_anchor" and not is_dense_table_promote and not is_dense_stacked_exit:
            cand = select_and_execute_text_edge(
                left, right, a, b, match,
                is_closing=is_closing,
                is_grid_target=right.render_path in ("split_columns", "step_grid", "column_trio"),
                history=history,
                used_actions=used_actions,
                prev_durations=prev_durations,
                identify_fn=identify,
                beat=beat,
                allow_inline_metric=(not is_repetitive("type_relay")),
            )
            if cand is not None and "fallback_sweep" not in cand:
                result = cand
            elif cand is None and match is not None and match.kind == "quantity" and (left.content.metrics or right.content.metrics):
                result = try_metric_or_entity_relay(left, right, a, b, match)

        # 1b. Existing semantic entity relay when text choreography fell through to sweep
        if result is None and match is not None and match.kind in ("quantity", "entity") and not is_repetitive("metric_relay" if match.kind == "quantity" else "entity_relay"):
            if match.kind == "entity" or (left.content.metrics or right.content.metrics):
                result = try_metric_or_entity_relay(left, right, a, b, match)

        # 1c. Native table slides: keep table intact and use clean non-table title/metric transition
        if result is None and (left.table_shapes or right.table_shapes):
            vertical = not history or history[-1] != "deepen_scroll_y"
            dx, dy = (0, left.h) if vertical else (left.w, 0)
            key = identify(right, b[0])
            stage_panel(left, right, a, -dx, -dy)
            stage_panel(right, left, b, dx, dy)
            ms = distance_paced_duration_ms("canvas_pan", left.boxes.get(key), right.boxes.get(key), slide_w=left.w, slide_h=left.h)
            result = {
                "action": "continuous_vertical_scroll" if vertical else "continuous_horizontal_pan",
                "family_tag": "deepen_scroll_y" if vertical else "act_pan_x",
                "key": key,
                "ms": ms,
                "all_keys": [key, *(k for k in left.boxes if k != key and k in right.boxes)],
                "timing_basis": f"table_boundary:{ms}ms",
            }

        # 2. Strategy A: focal anchor & local reflow (reduces offstage copies & varies visual motion)
        if result is None and strategy == "focal_anchor":
            units = _line_units(title)
            bottom = max(s.top.inches + s.height.inches for s in a)
            body_left = min(s.left.inches for s in b[1:]) if len(b) > 1 else left.w
            side = body_left > left.w * 0.4
            width = units * 22 / 70 + 0.3
            # Reconnect the last column layout to its next section through a
            # visible heading instead of repeating a grid / page-pan cycle.
            column_exit = (left.render_path in ("column_trio", "split_columns")
                           and right.render_path == "editorial_statement"
                           and "act_pan_x" in history[-3:])
            can_promote = (
                used_promote < max_promote
                and (i == 0 or title in left.content.summary or any(title in p for p in left.content.points))
                and not is_repetitive("heading_promote")
                and "heading_promote" not in history[-2:]
                and bottom <= left.h - 1.03
                and (not side or width + 1.6 <= body_left)
                and units <= 16
                and "\n" not in title
                and not any(getattr(s, "has_text_frame", False) and s.text == title for s in a)
                and (
                    (i > 0 and (right.render_path == "split_feature" or column_exit))
                    or (i == 0 and right.render_path == "technical_specification" and len(b) >= 10 and min(s.top.inches for s in a) > 1.65)
                )
            )
            if is_closing and not is_repetitive("closing_settle"):
                # Keep the closing panel out of the previous table's exit lane.
                lateral = bool(history and history[-1] == "deepen_scroll_y")
                dx, dy = (left.w, 0) if lateral else (0, left.h)
                key = identify(right, b[0])
                stage_panel(left, right, a, -dx, -dy)
                stage_panel(right, left, b, dx, dy)
                result = {
                    "action": "continuous_horizontal_pan" if lateral else "continuous_vertical_scroll",
                    "family_tag": "closing_settle",
                    "key": key,
                    "ms": 900,
                    "all_keys": [key, *(k for k in left.boxes if k != key and k in right.boxes)],
                }
            elif right.render_path in ("split_columns", "step_grid", "column_trio") and not is_repetitive("grid_assemble"):
                result = try_local_reflow(left, right, a, b, is_grid_target=True)
            elif can_promote:
                key = identify(right, b[0])
                dense_table = (right.render_path == "technical_specification" and len(b) >= 10
                               and i == 0 and min(s.top.inches for s in a) > 1.65)
                align_left = side or column_exit or dense_table
                x = a[0].left.inches + (0.56 if i == 0 else 0) if align_left else left.w - width - 0.91
                y = .64 if dense_table else left.h - .89
                left.text((x, y, width, 0.52), title, 22, key=key, color=left.accent)
                prv_sh = left.slide.shapes[-1]
                arrow_sh = None
                if i == 0:
                    left.text((x - 0.56, y, 0.45, 0.52), "→", 22, color=left.accent)
                    arrow_sh = left.slide.shapes[-1]
                bind_preview_replica(
                    b[0],
                    prv_sh,
                    anchor_side="left" if align_left else "right",
                    anchor_edge_emu=int(round((x if align_left else x + width) * 914400)),
                    max_w_emu=int(round(left.w * 0.55 * 914400)),
                    base_pt=22,
                    arrow_shape=arrow_sh,
                )
                if dense_table:
                    # Keep the descriptions clear of the moving first column.
                    # Headings and labels enter horizontally on their own lines.
                    stage_panel(left, right, a, left.w * 1.35, 0)
                    for row in b[1:]:
                        if row.left.inches <= b[0].left.inches + .05:
                            stage_panel(right, left, [row], -(row.left + row.width) / 914400 - .18, 0)
                else:
                    stage_panel(left, right, a, 0, -left.h)
                    stage_panel(right, left, b[1:], 0, left.h - min(s.top.inches for s in b[1:]) + 0.25)
                target_x = b[0].left.inches
                if right.render_path == "centered_title":
                    target_x += (b[0].width.inches - width) / 2
                distance = math.hypot(x - target_x, y + 0.26 - b[0].top.inches - b[0].height.inches / 2)
                used_promote += 1
                result = {
                    "action": "object_to_typography",
                    "family_tag": "heading_promote",
                    "key": key,
                    "ms": round((740 + 28 * distance) / 10) * 10 + (210 if dense_table else 0),
                    "all_keys": [key, *(k for k in left.boxes if k != key and k in right.boxes)],
                }
            elif (right.render_path in ("centered_title", "editorial_statement") or left.content.series) and not is_repetitive("act_pan_x"):
                # Major topic / section switch across the horizontal canvas axis
                stage_panel(left, right, a, -left.w, 0)
                stage_panel(right, left, b, left.w, 0)
                key = b[0].name
                result = {
                    "action": "continuous_horizontal_pan",
                    "family_tag": "act_pan_x",
                    "key": key,
                    "ms": 960 + (120 if len(a) + len(b) > 12 else 0),
                    "all_keys": [key, *(k for k in left.boxes if k != key and k in right.boxes)],
                }
            elif right.content.specs and not is_repetitive("local_reflow") and any(
                2 <= len(lbl.strip()) <= 10 and lbl.strip() in "\n".join([left.content.title, left.content.summary, *left.content.points])
                for lbl, _ in right.content.specs
            ):
                result = try_local_reflow(left, right, a, b, is_grid_target=False)
            elif right.render_path in ("technical_specification", "stacked_copy") and not is_repetitive("deepen_scroll_y"):
                # Deepen into structured detail rows along reading axis
                from_top = right.render_path == "stacked_copy" and len(a) + len(b) > 12 and len(b) > 2
                if from_top:
                    reveal_top_rows(left, right, a, b[:2])
                else:
                    stage_panel(left, right, a, 0, -left.h)
                    stage_panel(right, left, b, 0, left.h)
                key = b[0].name
                result = {
                    "action": "continuous_vertical_scroll",
                    "family_tag": "deepen_scroll_y",
                    "key": key,
                    "ms": 880 + (180 if len(a) + len(b) > 12 else 0),
                    "all_keys": [key, *(k for k in left.boxes if k != key and k in right.boxes)],
                }
            elif not is_repetitive("local_reflow"):
                result = try_local_reflow(left, right, a, b, is_grid_target=False)
            else:
                # Fallback alternation guaranteeing no adjacent perceptual repeat
                vertical = not history or history[-1] != "deepen_scroll_y"
                dx, dy = (0, left.h) if vertical else (left.w, 0)
                stage_panel(left, right, a, -dx, -dy)
                stage_panel(right, left, b, dx, dy)
                key = b[0].name
                result = {
                    "action": "continuous_vertical_scroll" if vertical else "continuous_horizontal_pan",
                    "family_tag": "deepen_scroll_y" if vertical else "act_pan_x",
                    "key": key,
                    "ms": (860 if vertical else 960),
                    "all_keys": [key, *(k for k in left.boxes if k != key and k in right.boxes)],
                }

        # 3. Strategy B (full_canvas): always pan/scroll full panels with direction alternation
        if result is None:
            vertical = (not history or history[-1] != "deepen_scroll_y") and not left.content.series
            dx, dy = (0, left.h) if vertical else (left.w, 0)
            stage_panel(left, right, a, -dx, -dy)
            stage_panel(right, left, b, dx, dy)
            key = b[0].name
            result = {
                "action": "continuous_vertical_scroll" if vertical else "continuous_horizontal_pan",
                "family_tag": "deepen_scroll_y" if vertical else "act_pan_x",
                "key": key,
                "ms": (880 if vertical else 1000) + (120 if len(a) + len(b) > 12 else 0),
                "all_keys": [key, *(k for k in left.boxes if k != key and k in right.boxes)],
            }

        history.append(result["family_tag"])
        used_actions.append(result["action"])
        prev_durations.append(int(result["ms"]))
        beat.transition_kind = "morph"
        beat.reason = (
            f"semantic_{match.kind}_relay"
            if result["family_tag"] in ("metric_relay", "entity_relay", "type_relay") and match is not None
            else "report_reading"
        )
        beat.recommended_transition, beat.duration_ms = result["action"], result["ms"]
        beat.timing_basis = result.get("timing_basis") or f"{result['family_tag']}:{result['ms']}ms"
        beat.handoff_actor = result["key"]
        # Ensure lead key is first and all persisted actors exist on both sides
        persisting = [result["key"]]
        for k in result["all_keys"]:
            if k != result["key"] and k in left.boxes and k in right.boxes and k not in persisting:
                persisting.append(k)
        beat.persisting_actors = persisting
        for stage in (left, right):
            stage.spec.subjects.extend(k for k in beat.persisting_actors if k not in stage.spec.subjects)

    for left, right, beat in zip(stages, stages[1:], plan.storyboard):
        # A safe fallback may use the existing layout planner. Keep the
        # recorded choice consistent with the action that actually ran.
        if beat.candidates_considered:
            found = False
            for row in beat.candidates_considered:
                if row["transition_id"] == beat.recommended_transition and beat.transition_kind == "morph":
                    row.update(selected=True, elimination_reason="")
                    found = True
                elif row["selected"] or not row["elimination_reason"]:
                    row.update(selected=False, elimination_reason="layout_fallback")
            if not found and beat.transition_kind == "morph":
                beat.candidates_considered.append({
                    "transition_id": beat.recommended_transition, "motion_family": "layout_fallback",
                    "estimated_ms": beat.duration_ms, "score": None, "auto_tier": "auto_conditional",
                    "selected": True, "elimination_reason": "",
                })
        if beat.reason in ("report_reading", "semantic_quantity_relay", "semantic_entity_relay", "dual_photo_handoff", "text_photo_handoff"):
            beat.exiting_actors = [k for k in left.spec.subjects if k not in beat.persisting_actors]
            beat.entering_actors = [k for k in right.spec.subjects if k not in beat.persisting_actors]


def render_brief(deck, items, plan, *, auto_advance, brief=None, _report_strategy="focal_anchor"):
    """Resolve proposed movement against the actual geometry before encoding timings."""
    _validate(items)
    plan.prism_lenses = prism_focus.resolve(items)
    language = brief.language if brief else ""
    total_slides = len(items)
    semantic_matches = [match_adjacent_slides(l_si, r_si) for l_si, r_si in zip(items, items[1:])]
    for match, beat in zip(semantic_matches, plan.storyboard):
        beat.semantic_link = as_serializable_dict(match)
    layout_choices = select_deck_layouts(
        items, plan.slides, semantic_matches, sw=deck.sw, sh=deck.sh,
        reduced_motion=bool(deck.reduced_motion or plan.motion_intensity.value == "minimal"),
    )
    stages = []
    for item, spec, (pref_path, cand_audit, sel_note) in zip(items, plan.slides, layout_choices):
        spec.layout_candidates = cand_audit
        spec.layout_selection_note = sel_note
        stages.append(_Stage(deck, item, spec, language, total_slides=total_slides, preferred_render_path=pref_path))
    # A run of repeated product poses can make a continuous push, without cropping the source.
    # Under balanced intensity, apply gentle push only on auto-laid-out same-image runs so
    # explicit device slides keep their exact geometry for stationary / native-3D checks.
    if plan.motion_intensity.value in ("balanced", "cinematic", "showcase"):
        balanced_only = plan.motion_intensity.value == "balanced"
        start = 0
        while start < len(stages):
            stop = start + 1
            head = stages[start]
            while (stop < len(stages) and len(head.content.assets) == 1
                   and not head.content.must_be_static
                   and head.spec.layout in ("device_showcase", "hero_product", "feature_spotlight", "closing_statement")
                   and (stages[stop].spec.layout == head.spec.layout or stages[stop].spec.layout == "closing_statement")
                   and stages[stop].content.assets == head.content.assets
                   and plan.storyboard[stop-1].transition_kind == "morph"
                   and (not balanced_only or (
                       head.content.content_kind.lower().strip() == "auto"
                       and stages[stop].content.content_kind.lower().strip() == "auto"
                   ))):
                stop += 1
            if stop - start == 2:
                head.framing = 0.86
            elif stop - start >= 3:
                for i in range(start, stop):
                    stages[i].framing = .72 + .28 * (i-start)/(stop-start-1)
            start = stop
    if plan.prism_enabled:
        prism.prepare(stages, plan, interface_only=bool(brief and brief.product_type.strip().lower() == "hybrid"))
    for stage in stages:
        try:
            stage.draw()
        except InvalidParameterError as exc:
            raise InvalidParameterError(f"Slide {stage.spec.slide_index}: {exc}") from exc
        prism.draw_panel(stage)
        prism_glass.draw_native(stage)
    prism_glass.link_lenses(stages, plan, auto_advance)
    if plan.prism_enabled:
        prism.link_panels(stages, plan)
    if brief:
        from .art_director import _profile

        prof = _profile(brief)
        if prof == "research" and not deck.reduced_motion:
            _report_motion(stages, plan, strategy=_report_strategy, semantic_matches=semantic_matches)
        elif prof == "hybrid" and not deck.reduced_motion:
            _report_motion(stages, plan, hybrid=True, semantic_matches=semantic_matches)
        elif not deck.reduced_motion:
            # General/hardware/software decks: handle pure-text & photo continuity uniformly
            # without touching PRISM, RELAY, static, reduced_motion, or explicit transitions.
            _report_motion(stages, plan, strategy=_report_strategy, semantic_matches=semantic_matches)
    from .morph_engine import inspect_transition
    from .relay_engine import check_actor_identity
    from .transition_planner import motion_family_for

    for left, right, beat in zip(stages, stages[1:], plan.storyboard):
        if any(s.content.relay_scan is not None or s.content.relay_turn is not None for s in (left, right)):
            beat.prev_hero, beat.next_hero = left.spec.visual_hero, right.spec.visual_hero
            beat.persisting_actors = [key for key in left.spec.subjects if key in right.spec.subjects]
            beat.exiting_actors = [key for key in left.spec.subjects if key not in beat.persisting_actors]
            beat.entering_actors = [key for key in right.spec.subjects if key not in beat.persisting_actors]
            if (left.render_path == right.render_path and left.render_path in ("optical_scan", "native_camera_turn")
                    and beat.prev_hero == beat.next_hero and not deck.reduced_motion
                    and not left.content.must_be_static and not right.content.must_be_static):
                beat.transition_kind = "morph"
                beat.handoff_actor = beat.next_hero
                beat.duration_ms = 820 if left.render_path == "optical_scan" else 1050
                beat.reason, beat.fallback_reason = "explicit_relay", ""
                beat.intended_pace = f"{plan.motion_intensity.value}:{beat.duration_ms}ms"
        if beat.transition_kind != "morph":
            beat.resolved_path = beat.transition_kind
            if not beat.fallback_reason:
                beat.fallback_reason = beat.reason
            continue
        moving = []
        crop_moves = {}
        rot3d_moves = {}
        rot2d_moves = {}
        text_moves = {}
        rejected_reasons = {}
        right_tr = inspect_transition(right.slide)
        for key in beat.persisting_actors:
            if key in left.wrapped_phrases or key in right.wrapped_phrases:
                rejected_reasons[key] = "phrase_reflow"
                continue
            if key not in left.boxes or key not in right.boxes:
                rejected_reasons[key] = "missing_box"
                continue
            ident = check_actor_identity(left.slide, right.slide, key, sw=left.w, sh=left.h)
            lb, rb = left.boxes[key], right.boxes[key]
            box_moved = max(abs(a - b) for a, b in zip(lb, rb)) >= 0.10
            if not ident["verified"] and not (
                box_moved and key.startswith(("!!prism_", "!!panel_", "!!lens_", "!!workspace_", "!!shell_"))
                and ident["fallback_reason"] == "picture_sha1_mismatch_without_native_3d"
            ):
                rejected_reasons[key] = ident["fallback_reason"]
                continue
            motion = classify(left.crops[key], right.crops[key]) if key in left.crops and key in right.crops else None
            if box_moved:
                moving.append(key)
            elif motion:
                moving.append(key)
                crop_moves[key] = motion
            elif ident.get("kind") == "picture" and ident.get("scene3d_rot_deg", 0.0) >= 1.0 and ident.get("same_sha1"):
                moving.append(key)
                rot3d_moves[key] = "camera_rotation_3d"
            elif abs(ident["flat_a"].rotation_deg - ident["flat_b"].rotation_deg) >= 1.0:
                moving.append(key)
                rot2d_moves[key] = "rotate_orbit"
            elif ident.get("kind") == "text" and ident.get("text_a") != ident.get("text_b") and (
                key.startswith("!!phrase_") or right_tr.morph_option in ("byWord", "byChar")
            ):
                moving.append(key)
                text_moves[key] = "type_relay"
        if moving:
            key = beat.handoff_actor if beat.handoff_actor in moving else moving[0]
            beat.handoff_actor = key
            beat.lead_actor = key
            beat.resolved_path = "morph"
            beat.eye_path = f"{left.boxes[key]} -> {right.boxes[key]}"
            if key.endswith("::scan_win"):
                beat.recommended_transition = "optical_scan"
                u, v, w, h = left.crops[key]
                beat.local_anchor = (u + w / 2, v + h / 2)
                u, v, w, h = right.crops[key]
                beat.target_local_anchor = (u + w / 2, v + h / 2)
            elif key.startswith("!!phrase_"):
                promoted = right.spec.phrase_actors.get(right.content.title) == key
                beat.recommended_transition = "object_to_typography" if promoted else "typography_to_object"
            elif key in crop_moves:
                beat.recommended_transition = crop_moves[key]
                beat.eye_path = f"crop {left.crops[key]} -> {right.crops[key]}"
            elif key in rot3d_moves:
                beat.recommended_transition = "camera_rotation_3d"
                beat.eye_path = f"scene3d {left.boxes[key]} -> {right.boxes[key]}"
            elif key in rot2d_moves:
                beat.recommended_transition = "rotate_orbit"
                beat.eye_path = f"rotate {left.boxes[key]} -> {right.boxes[key]}"
            elif key in text_moves:
                beat.recommended_transition = "type_relay"
                beat.eye_path = f"text {left.boxes[key]} -> {right.boxes[key]}"
            elif left.framing != right.framing and left.spec.layout == right.spec.layout:
                beat.recommended_transition = "infinite_push_in"
                beat.duration_ms = min(beat.duration_ms, 850)
            beat.motion_family = motion_family_for(beat.recommended_transition)
        else:
            beat.transition_kind = beat.recommended_transition = "fade"
            beat.duration_ms = min(350, beat.duration_ms)
            beat.handoff_actor = ""
            beat.lead_actor = ""
            beat.motion_family = "cut_or_fade"
            beat.resolved_path = "fade"
            beat.reason = "phrase_reflow" if any(
                k in left.wrapped_phrases or k in right.wrapped_phrases for k in beat.persisting_actors
            ) else "stationary"
            beat.fallback_reason = beat.reason
            if rejected_reasons and beat.reason == "stationary":
                first_reason = next(iter(rejected_reasons.values()))
                if first_reason not in ("missing_box", "phrase_reflow"):
                    beat.fallback_reason = first_reason
    if plan.prism_enabled:
        prism_focus.beat_timing(stages,plan)
    plan.balance_timing()
    for beat in plan.storyboard:
        if beat.transition_kind == "none" and beat.reason == "time_budget":
            raise InvalidParameterError(
                f"Slide {beat.to_slide}: no time for a transition. Increase duration_min or reduce minimum holds."
            )
    for entry in plan.prism_matches:
        beat = plan.storyboard[entry["from_slide"] - 1]
        entry.update(resolved=beat.transition_kind, reason=beat.reason)
    for i, stage in enumerate(stages):
        c = stage.content
        if c.text_motion:
            count = len(c.title) if c.text_motion == "tracking" else len(c.title.splitlines())
            required_ms = 680 + (count - 1) * 88 + 350
            if (
                deck.reduced_motion
                or c.must_be_static
                or (auto_advance and round(stage.spec.estimated_hold_sec * 1000) < required_ms)
            ):
                stage.copy(0.86, 0.8, 11.61, 5.9, center=True, size=56)
                stage.render_path = "centered_title"
            else:
                deck.kinetic_title(stage.slide, c.title, style=c.text_motion)
                stage.spec.text_motion = c.text_motion
                stage.render_path = f"kinetic_{c.text_motion}"
        if i and stage.spec.transition_kind != "none":
            deck.set_transition(stage.slide, kind=stage.spec.transition_kind, dur=plan.storyboard[i - 1].duration_ms)
        elif i and c.must_be_static:
            mark_cut_intent(stage.slide, "static")
        if auto_advance:
            set_slide_dwell(stage.slide, round(stage.spec.estimated_hold_sec * 1000))

    # Record actual branches only after timed or reduced-motion title fallback.
    for stage in stages:
        prism.cues(stage, auto_advance)
        stamp_layout(stage.slide, stage.render_path)
        stage.spec.rendered_layout = stage.render_path
    plan.rendered_layouts = [stage.render_path for stage in stages]
    plan.rendered_layout_diversity_score = round(
        len(set(plan.rendered_layouts)) / max(1, len(stages)), 3
    )
