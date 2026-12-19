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
from .layout_evidence import stamp_layout
from .morph_engine import mark_cut_intent, set_slide_dwell
from .picture_moves import picture_cover, validate_picture
from .replica_sync import (
    bind_chart_bar,
    bind_offstage_replica,
    bind_preview_replica,
    ensure_source_binding,
)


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
    def __init__(self, deck, content, spec, language="", total_slides=1):
        self.deck, self.content, self.spec = deck, content, spec
        self.total_slides = total_slides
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
        for (metric, key), height in zip(metrics, heights[len(rows) + 1:]):
            self.text((x, top, w, height), metric, 42, key=key, color=self.accent, center=center)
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
        label_w = min(3.55, max(1.85, max(_line_units(a) for a, _ in c.specs) * 20 / 70 + .14))
        value_w = 11.39 - label_w - .34
        head = 1.06 if c.title else 0
        if c.title and _required_height(c.title, 11.39) > head:
            return False
        for pt in range(21, 16, -1):
            intro = _required_height(c.summary, 11.39, pt) + .20 if c.summary else 0
            rows = [max(_required_height(a, label_w, pt), _required_height(b, value_w, pt)) + .12
                    for a, b in c.specs]
            space = 6.48 - head - intro - sum(rows)
            if space >= 0:
                break
        else:
            return False  # The full-width stack has more room for long values.
        gap = min(.35, space / len(rows))
        y = .51 + (space - gap * len(rows)) / 2
        self.text((.97, y, 11.39, head), c.title, 39)
        y += head
        if c.summary:
            self.text((.97, y, 11.39, intro), c.summary, pt, color=self.secondary, bold=False)
            y += intro
        for (label, value), h in zip(c.specs, rows):
            self.text((.97, y, label_w, h), label, pt, color=self.accent)
            self.text((1.31 + label_w, y, value_w, h), value, pt, bold=False)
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

        step_re = re.compile(r"^([①②③④⑤⑥⑦⑧⑨⑩]|\d{1,2}(?:\.(?!\d)|[、)]))(\s*)(.+)$", re.DOTALL)
        parsed = []
        for raw in c.points:
            if "\n" in raw:
                return False
            if "\u3000" in raw:
                lead, body = raw.split("\u3000", 1)
                if 1 <= len(lead.strip()) <= 18 and body.strip():
                    parsed.append((lead, "\u3000", body))
                    continue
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

    def draw(self):
        c = self.content
        if c.text_motion:
            # A geometry-free title can be drawn after final dwell allocation.
            return self
        if c.relay_scan is not None or c.relay_turn is not None:
            self.relay_picture()
        elif c.series:
            self.chart()
            self.render_path = "chart_bars"
        elif c.assets:
            self.photos()
            # render_path is set inside photos() per layout branch
        elif (len(c.metrics) == 1 and not (c.points or c.specs)
              and _required_height(c.summary, 10.41) <= 1.3 and _required_height(c.title, 11.63) <= 1.27):
            self.text((0.85, 0.88, 11.63, 1.27), c.title, 32, center=True)
            self.text((0.55, 2.14, 12.23, 2.91), c.metrics[0], 114, color=self.accent, key=self.values[0], center=True)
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
        if not any([c.title.strip(), c.summary.strip(), c.assets, c.series, c.points, c.specs, c.metrics]):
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


def _report_motion(stages, plan, *, strategy: str = "focal_anchor", hybrid=False):
    """Resolve quiet report pages with varied, content-driven choreography and replica bindings.

    Strategies:
    - ``"focal_anchor"`` (default): data-to-chart value/bar growth, anchored local reflow with
      stationary accent rules (fewer offstage copies), sparse heading promotes (max 1-2 per deck),
      horizontal pans reserved for major topic shifts, vertical scrolls for dense detail drill-down,
      and perceptual anti-repetition guards.
    - ``"full_canvas"``: same layouts and data-to-chart growth, but stages full outgoing/incoming
      panels offstage on every non-data transition (used for A/B comparison).
    """
    if plan.motion_intensity.value == "minimal":
        return
    originals = [list(s.slide.shapes) for s in stages]
    used_promote = 0
    max_promote = 2 if len(stages) >= 6 else 1

    def eligible(stage):
        c = stage.content
        return bool(not (c.must_be_static or c.assets or c.text_motion or c.metrics)
                and c.title.strip() and len(c.title.splitlines()) == 1
                and (c.summary or c.points or c.specs or c.series))

    def identify(stage, shape):
        if not shape.name.startswith("!!"):
            shape.name = f"!!report_{stage.spec.slide_index}_{shape.shape_id}"
        stage.boxes[shape.name] = (shape.left.inches, shape.top.inches, shape.width.inches, shape.height.inches)
        ensure_source_binding(shape)
        return shape.name

    def stage_panel(src, dst, shapes, dx, dy):
        dx_emu = int(round(dx * 914400))
        dy_emu = int(round(dy * 914400))
        for shape in shapes:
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
        def _is_dark_canvas(stage) -> bool:
            bg = stage.deck.theme.color("bg") if hasattr(stage.deck, "theme") else None
            if bg is None:
                return False
            try:
                r, g, bl = bg[0], bg[1], bg[2]
                return (r + g + bl) / 3.0 < 40.0
            except Exception:
                return False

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

        # Dedicated margin accent rule/rail (never reuse mid-slide rules that cross moving text)
        rule_key = f"!!anchor_rule_{left.spec.slide_index}_{right.spec.slide_index}"
        use_left_rail = (is_grid_target or bool(spec_matches)) and min(s.left.inches for s in (*a, *b)) >= 0.62
        if use_left_rail:
            l_rule = left.deck.rect(left.slide, 0.42, 0.82, 0.04, 1.10, fill=left.accent, radius=0, name=rule_key)
            r_rule = right.deck.rect(right.slide, 0.42, 0.82, 0.04, 3.00, fill=right.accent, radius=0, name=rule_key)
        else:
            rx = max(0.65, min(0.97, b[0].left.inches))
            ly = 0.24 if use_left_rail or is_grid_target or spec_matches else 0.28
            l_rule = left.deck.rect(left.slide, rx, ly, 2.60, 0.03, fill=left.accent, radius=0, name=rule_key)
            r_rule = right.deck.rect(right.slide, rx, ly, 4.20, 0.03, fill=right.accent, radius=0, name=rule_key)
        left.boxes[rule_key] = (l_rule.left.inches, l_rule.top.inches, l_rule.width.inches, l_rule.height.inches)
        right.boxes[rule_key] = (r_rule.left.inches, r_rule.top.inches, r_rule.width.inches, r_rule.height.inches)

        moved_keys = [key, rule_key]
        anchor_id = int(r_rule.shape_id)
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
            stage_panel(right, left, [b[0]], left.w, 0)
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

    def is_repetitive(tag: str) -> bool:
        if history and history[-1] == tag:
            return True
        if len(history) >= 3 and history[-2] == tag and history[-3] == history[-1]:
            return True
        return False

    for i, (left, right, beat) in enumerate(zip(stages, stages[1:], plan.storyboard)):
        if hybrid:
            # At a chapter boundary between media and a plain data page,
            # stage native copy only. Never duplicate a UI screenshot, its
            # slide-local image relationship or a PRISM control.
            if (beat.transition_kind != "fade" or beat.reason != "new_subject"
                    or beat.persisting_actors or beat.duration_ms < 280
                    or (left.render_path not in ("chart_bars", "summary_grid")
                        and right.render_path not in ("chart_bars", "summary_grid"))
                    or bool(left.content.assets) == bool(right.content.assets)
                    or any(s.content.must_be_static or s.content.text_motion or s.content.metrics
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
            beat.handoff_actor = b[0].name
            beat.persisting_actors = [shape.name for shape in (b + a)]
            for stage in (left, right):
                stage.spec.subjects.extend(k for k in beat.persisting_actors if k not in stage.spec.subjects)
            continue
        if (beat.transition_kind != "fade" or beat.reason not in ("research_reading", "reading", "new_subject")
                or beat.persisting_actors or not eligible(left) or not eligible(right)):
            history.clear()
            continue
        a, b = originals[i : i + 2]
        title = right.content.title
        if (not a or len(b) < 2 or left.content.title == title or beat.duration_ms < 280
                or any(not s.has_text_frame for s in a) or not b[0].has_text_frame or b[0].text != title
                or set(left.values) & right.boxes.keys() or set(right.values) & left.boxes.keys()):
            history.clear()
            continue

        result = None
        is_closing = i + 1 == len(stages) - 1

        # 1. Data-to-chart whenever left text explicitly names >= 2 chart values
        if right.render_path == "chart_bars":
            result = try_data_to_chart(left, right, a, b)

        # 2. Strategy A: focal anchor & local reflow (reduces offstage copies & varies visual motion)
        if result is None and strategy == "focal_anchor":
            units = _line_units(title)
            bottom = max(s.top.inches + s.height.inches for s in a)
            body_left = min(s.left.inches for s in b[1:])
            side = body_left > left.w * 0.4
            width = units * 22 / 70 + 0.3
            # Reconnect the last column layout to its next section through a
            # visible heading instead of repeating a grid / page-pan cycle.
            column_exit = (left.render_path in ("column_trio", "split_columns")
                           and right.render_path == "editorial_statement"
                           and "act_pan_x" in history[-3:])
            can_promote = (
                used_promote < max_promote
                and not is_repetitive("heading_promote")
                and "heading_promote" not in history[-2:]
                and bottom <= left.h - 1.03
                and (not side or width + 1.6 <= body_left)
                and units <= 16
                and not any(getattr(s, "has_text_frame", False) and s.text == title for s in a)
                and (i == 0 or right.render_path == "split_feature" or column_exit)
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
        beat.transition_kind = "morph"
        beat.reason = "report_reading"
        beat.recommended_transition, beat.duration_ms = result["action"], result["ms"]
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
        if beat.reason == "report_reading":
            beat.exiting_actors = [k for k in left.spec.subjects if k not in beat.persisting_actors]
            beat.entering_actors = [k for k in right.spec.subjects if k not in beat.persisting_actors]


def render_brief(deck, items, plan, *, auto_advance, brief=None, _report_strategy="focal_anchor"):
    """Resolve proposed movement against the actual geometry before encoding timings."""
    _validate(items)
    plan.prism_lenses = prism_focus.resolve(items)
    language = brief.language if brief else ""
    total_slides = len(items)
    stages = [_Stage(deck, item, spec, language, total_slides=total_slides) for item, spec in zip(items, plan.slides)]
    # A run of repeated product poses can make a continuous push, without cropping the source.
    if plan.motion_intensity.value in ("cinematic", "showcase"):
        start = 0
        while start < len(stages):
            stop = start + 1
            head = stages[start]
            while (stop < len(stages) and len(head.content.assets) == 1
                   and not head.content.must_be_static
                   and head.spec.layout in ("device_showcase", "hero_product", "feature_spotlight")
                   and stages[stop].spec.layout == head.spec.layout
                   and stages[stop].content.assets == head.content.assets
                   and plan.storyboard[stop-1].transition_kind == "morph"):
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

        if _profile(brief) == "research":
            _report_motion(stages, plan, strategy=_report_strategy)
        elif _profile(brief) == "hybrid" and not deck.reduced_motion:
            _report_motion(stages, plan, hybrid=True)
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
    plan.rendered_layouts = [stage.render_path for stage in stages]
    plan.rendered_layout_diversity_score = round(
        len(set(plan.rendered_layouts)) / max(1, len(stages)), 3
    )
