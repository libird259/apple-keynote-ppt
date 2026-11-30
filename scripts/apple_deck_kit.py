#!/usr/bin/env python3
"""Reusable Apple Keynote Spatial-Morph PowerPoint Builder Kit (`python-pptx` + `lxml` OOXML).

Provides:
- Dual-script typography (`a:latin` + `a:ea` + `a:cs`) with character tracking (`spc`) & inline `<a:gradFill>`
- True OOXML circular `<a:path path="circle">` radial light glows (zero rectangular boundary artifacts)
- Rounded-rectangle picture cropping (`round_pic`), bezel-framed `phone()` & `display()` actors
- `add_morph()` (`p159:morph option="byObject"` with `p:fade` fallback) & `add_fade_black()`
- `add_builds()`: automatic spatial container containment grouping + zero-click post-Morph micro-glide `<p:timing>`
"""
from __future__ import annotations
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
EMU = 914400

# Standard Apple Dark Keynote Design Tokens
TOKENS = {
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


def rgb(hex6: str) -> RGBColor:
    return RGBColor.from_string(hex6.lstrip("#"))


class DeckBuilder:
    def __init__(
        self,
        deck_title: str = "",
        bg: str = TOKENS["BG"],
        cjk_bold: str = "Microsoft YaHei",
        cjk_light: str = "Microsoft YaHei Light",
        latin: str = "Segoe UI",
        mono: str = "Consolas",
        morph_container_prefixes: tuple[str, ...] = ("!!card_", "!!hw_", "!!in_", "!!pill", "!!bento_", "!!core_", "!!mod_", "!!oled_c"),
    ):
        self.prs = Presentation()
        self.prs.slide_width = Inches(13.333)
        self.prs.slide_height = Inches(7.5)
        self.sw = 13.333
        self.sh = 7.5
        self.blank = self.prs.slide_layouts[6]
        self.deck_title = deck_title
        self.default_bg = bg
        self.cjk_bold = cjk_bold
        self.cjk_light = cjk_light
        self.latin = latin
        self.mono = mono
        self.morph_container_prefixes = morph_container_prefixes

    def new_slide(self, notes: str = "", bg: str | None = None):
        s = self.prs.slides.add_slide(self.blank)
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = rgb(bg or self.default_bg)
        if notes:
            s.notes_slide.notes_text_frame.text = notes
        return s

    def _style_run(self, run, size: float, color: str, bold: bool, font: str, ea_font: str, grad: tuple[str, str] | None):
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
            c0, c1 = grad[0].lstrip("#"), grad[1].lstrip("#")
            g = etree.fromstring(
                '<a:gradFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:gsLst>'
                f'<a:gs pos="0"><a:srgbClr val="{c0}"/></a:gs><a:gs pos="100000"><a:srgbClr val="{c1}"/></a:gs>'
                '</a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>'
            )
            rPr.insert(0, g)
        else:
            f.color.rgb = rgb(color)

    def text(
        self, s, x: float, y: float, w: float, h: float, content,
        size: float = 18, color: str = TOKENS["WHITE"], bold: bool = False,
        font: str | None = None, align: str = "l", grad: tuple[str, str] | None = None,
        anchor: str = "t", spacing: float = 1.04, char_sp: int | None = None,
        name: str | None = None, rot: float = 0.0,
    ):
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
                self._style_run(r, opts.get("size", size), opts.get("color", color), rb, rf, rea, opts.get("grad", grad))
                sp = opts.get("char_sp", char_sp)
                if sp is not None:
                    r._r.get_or_add_rPr().set("spc", str(sp))
        return tb

    def rect(
        self, s, x: float, y: float, w: float, h: float,
        fill: tuple[str, str] | str | None = TOKENS["CARD"], line: str | None = None,
        radius: float = 0.14, shape=MSO_SHAPE.ROUNDED_RECTANGLE, lw: float = 0.9,
        angle: float = 90, name: str | None = None, rot: float = 0.0,
        alpha: float | None = None, dash: bool = False,
    ):
        sh = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
        if name:
            sh.name = name
        if rot:
            sh.rotation = rot
        if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
            sh.adjustments[0] = min(0.5, radius / max(0.01, min(w, h)))
        if fill is None:
            sh.fill.background()
        elif isinstance(fill, tuple):
            sh.fill.gradient()
            sh.fill.gradient_angle = angle
            st = sh.fill.gradient_stops
            st[0].color.rgb = rgb(fill[0]); st[0].position = 0.0
            st[1].color.rgb = rgb(fill[1]); st[1].position = 1.0
            if alpha is not None:
                for gs in sh._element.spPr.findall(".//" + qn("a:srgbClr")):
                    etree.SubElement(gs, qn("a:alpha")).set("val", str(int(alpha * 1000)))
        else:
            sh.fill.solid()
            sh.fill.fore_color.rgb = rgb(fill)
            if alpha is not None:
                clr = sh._element.spPr.find(".//" + qn("a:srgbClr"))
                if clr is not None:
                    etree.SubElement(clr, qn("a:alpha")).set("val", str(int(alpha * 1000)))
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

    def glow(self, s, cx: float, cy: float, r: float, color: str, alpha: int = 32, slot: int | None = None):
        c = color.lstrip("#")
        sh = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - r), Inches(cy - r), Inches(2 * r), Inches(2 * r))
        sh.line.fill.background()
        sh.shadow.inherit = False
        spPr = sh._element.spPr
        for e in spPr.findall(qn("a:solidFill")) + spPr.findall(qn("a:noFill")):
            spPr.remove(e)
        g = etree.fromstring(
            '<a:gradFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" rotWithShape="1"><a:gsLst>'
            f'<a:gs pos="0"><a:srgbClr val="{c}"><a:alpha val="{alpha * 1000}"/></a:srgbClr></a:gs>'
            f'<a:gs pos="35000"><a:srgbClr val="{c}"><a:alpha val="{int(alpha * 300)}"/></a:srgbClr></a:gs>'
            f'<a:gs pos="68000"><a:srgbClr val="{c}"><a:alpha val="0"/></a:srgbClr></a:gs>'
            f'<a:gs pos="100000"><a:srgbClr val="{c}"><a:alpha val="0"/></a:srgbClr></a:gs></a:gsLst>'
            '<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>'
        )
        spPr.insert(list(spPr).index(spPr.find(qn("a:prstGeom"))) + 1, g)
        idx = slot if slot is not None else (1 + sum(1 for x in s.shapes if x.name.startswith("!!glow")))
        sh.name = f"!!glow{idx}"
        return sh

    def line(self, s, x1: float, y1: float, x2: float, y2: float, color: str = TOKENS["DGRAY"], w: float = 1.25, arrow: bool = False, dash: bool = False):
        c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        c.line.color.rgb = rgb(color)
        c.line.width = Pt(w)
        ln = c.line._get_or_add_ln()
        if dash:
            etree.SubElement(ln, qn("a:prstDash")).set("val", "dash")
        if arrow:
            t = etree.SubElement(ln, qn("a:tailEnd"))
            t.set("type", "triangle"); t.set("w", "med"); t.set("h", "med")
        return c

    @staticmethod
    def round_pic(pic, radius_in: float):
        pic.auto_shape_type = MSO_SHAPE.ROUNDED_RECTANGLE
        av = pic._element.spPr.find(qn("a:prstGeom")).find(qn("a:avLst"))
        m = min(pic.width, pic.height) / EMU
        gd = etree.SubElement(av, qn("a:gd"))
        gd.set("name", "adj")
        gd.set("fmla", f"val {int(min(50000, radius_in / max(0.01, m) * 100000))}")
        return pic

    def phone(self, s, x: float, y: float, h: float, img_path: str, tag: str | None = None, aspect: float = 390 / 844, bezel: float = 0.085, r_frame: float = 0.42, r_img: float = 0.34, lw: float = 1.25):
        w = h * aspect
        frame = self.rect(s, x - bezel, y - bezel, w + bezel * 2, h + bezel * 2, ("1C1C20", "0C0C0E"), line="63636A", radius=r_frame, lw=lw, name=f"!!{tag}_f" if tag else None)
        pic = s.shapes.add_picture(img_path, Inches(x), Inches(y), Inches(w), Inches(h))
        self.round_pic(pic, r_img)
        if tag:
            pic.name = f"!!{tag}_p"
        return frame, pic, w

    def eyebrow(self, s, label_text: str, y: float = 0.72, grad: tuple[str, str] = TOKENS["BRAND"], x: float = 0.9, align: str = "l", w: float | None = None):
        width = w if w is not None else max(2.0, self.sw - 0.9 - x)
        return self.text(s, x, y, width, 0.38, label_text, 13, bold=True, grad=grad, align=align, char_sp=240, name="!!eyebrow")

    def title(self, s, headline: str, y: float = 1.08, size: float = 44, x: float = 0.9, align: str = "l", w: float | None = None, grad: tuple[str, str] | None = None, h: float = 1.05, spacing: float = 1.04):
        width = w if w is not None else max(3.0, self.sw - 0.9 - x)
        return self.text(s, x, y, width, h, headline, size, bold=True, align=align, grad=grad, spacing=spacing, name="!!title")

    def footer(self, s, left_text: str | None = None):
        n = len(self.prs.slides._sldIdLst)
        self.text(s, 0.9, 7.02, 7.0, 0.28, left_text or self.deck_title, 10, TOKENS["GRAY"], name="!!foot")
        self.text(s, self.sw - 1.9, 7.02, 1.0, 0.28, f"{n:02d}", 10, TOKENS["GRAY"], align="r", name="!!num")

    @staticmethod
    def add_fade_black(s, dur: int = 900):
        xml = (f'<p:transition xmlns:p="{P_NS}" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" '
               f'spd="med" p14:dur="{dur}"><p:fade thruBlk="1"/></p:transition>')
        sld = s._element
        sld.insert(list(sld).index(sld.find(qn("p:clrMapOvr"))) + 1, etree.fromstring(xml))

    @staticmethod
    def add_morph(s, dur: int = 950):
        xml = (
            f'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
            f'xmlns:p="{P_NS}" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">'
            '<mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">'
            f'<p:transition spd="med" p14:dur="{dur}"><p159:morph option="byObject"/></p:transition></mc:Choice>'
            '<mc:Fallback><p:transition spd="med"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>'
        )
        sld = s._element
        sld.insert(list(sld).index(sld.find(qn("p:clrMapOvr"))) + 1, etree.fromstring(xml))

    def _build_groups(self, s):
        shapes = [sh for sh in s.shapes if not sh.name.startswith("!!")]
        geo = lambda sh: (sh.left / EMU, sh.top / EMU, sh.width / EMU, sh.height / EMU)
        conts = [sh for sh in shapes if sh.shape_type == 1 and geo(sh)[2] >= 1.2 and geo(sh)[3] >= 0.55]
        morph_cards = [sh for sh in s.shapes if sh.name.startswith(self.morph_container_prefixes)]
        all_conts = conts + morph_cards
        owner = {}
        for sh in shapes:
            x, y, w, h = geo(sh)
            cx, cy = x + w / 2, y + h / 2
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
            while owner.get(cur.shape_id) is not None:
                cur = owner[cur.shape_id]
            return cur

        groups = {}
        for sh in shapes:
            r = root(sh)
            key = ("c", r.shape_id) if (r is not sh or r in all_conts) else ("row", round(geo(sh)[1] / 0.32))
            groups.setdefault(key, []).append(sh)

        ordered = [m for _, m in sorted(groups.items(), key=lambda kv: (round(min(geo(m)[1] for m in kv[1]) / 0.45), min(geo(m)[0] for m in kv[1])))]
        is_line = lambda g: all(m.shape_type == 9 for m in g)
        return [g for g in ordered if not is_line(g)] + [g for g in ordered if is_line(g)]

    def add_builds(self, s, start: int = 40, total: int = 780, max_step: int = 115, fade_dur: int = 500, move_dur: int = 620):
        groups = self._build_groups(s)
        if not groups:
            return
        step = min(max_step, total // max(1, len(groups)))
        effs, cid = [], 5
        for gi, g in enumerate(groups):
            delay = start + gi * step
            for m in g:
                nt = "afterEffect" if not effs else "withEffect"
                tg = f'<p:tgtEl><p:spTgt spid="{m.shape_id}"/></p:tgtEl>'
                effs.append(
                    f'<p:par><p:cTn id="{cid}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" nodeType="{nt}">'
                    f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>'
                    f'<p:set><p:cBhvr><p:cTn id="{cid+1}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>{tg}'
                    '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>'
                    f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{cid+2}" dur="{fade_dur}"/>{tg}</p:cBhvr></p:animEffect>'
                    f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{cid+3}" dur="{move_dur}" decel="100000" fill="hold"/>{tg}'
                    '<p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>'
                    '<p:tav tm="0"><p:val><p:strVal val="#ppt_y+0.026"/></p:val></p:tav>'
                    '<p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav></p:tavLst></p:anim>'
                    '</p:childTnLst></p:cTn></p:par>'
                )
                cid += 4

        xml = (
            f'<p:timing xmlns:p="{P_NS}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
            '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
            '<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst>'
            '<p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst>'
            f'<p:childTnLst>{"".join(effs)}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>'
            '</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
            '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
            '</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'
        )
        sld = s._element
        ext = sld.find(qn("p:extLst"))
        el = etree.fromstring(xml)
        if ext is not None:
            ext.addprevious(el)
        else:
            sld.append(el)

    def save(self, out_path: str):
        self.prs.save(out_path)
        return out_path
