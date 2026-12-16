"""Build the Sona Dial live and timed decks using the public v3.1 media pack."""

import argparse
import json
import math
import os
import sys
import wave
from pathlib import Path

import numpy as np
from lxml import etree as ET

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from pptx.enum.shapes import MSO_SHAPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn
from pptx.parts.media import MediaPart as Part
from pptx.util import Inches, Pt

from scripts import DeckBuilder, PresentationBrief, SlideInput
from scripts.actor_registry import ActorRecord
from scripts.art_director import ArtDirector
from scripts.morph_engine import set_slide_dwell
from scripts.motion_timeline import EasingCurve, MotionTimeline, TimelineAction, TimingRelation
from scripts.picture_moves import picture_cover
from scripts.powerpoint_com import run_com_pipeline
from scripts.product_stage import insert_studio_clip

ap = argparse.ArgumentParser()
ap.add_argument("--out-dir", type=Path, default=ROOT / "build" / "sona")
ap.add_argument("--media-dir", type=Path, required=True, help="Unpacked Sona media folder")
ap.add_argument("--export", action="store_true")
ap.add_argument("--png", action="store_true")
ap.add_argument("--verify", action="store_true")
args = ap.parse_args()
R = args.media_dir.resolve()
A = R / "assets"
ST = R / "stage31"
OUT = args.out_dir.resolve()
OUT.mkdir(exist_ok=True, parents=True)
if not (ST / "dolly.mp4").is_file():
    ap.error("Missing stage31/dolly.mp4 in --media-dir")
entries = [
    (
        "Sona Dial",
        "想象你正在剪昨晚的演出。今天我们用一只桌面旋钮，从一段录音里取出两个小节。Sona Dial 是为这次演示设计的概念产品。",
        3600,
        "none",
        0,
        "lead",
    ),
    (
        "第一拍在哪儿？",
        "在小军鼓响起之前，台下还有掌声。闭上眼睛，试着听出乐手落下第一拍的那一刻。",
        2630,
        "morph",
        1300,
        "drum",
    ),
    ("先听这 8 秒", "请听完整段落。开头的掌声渐渐散去，鼓和低音进来，随后掌声又响起来了。", 8650, "morph", 1320, ""),
    (
        "只留下中间的鼓点",
        "剪得早，掌声会混进来。晚一点，又会吃掉第一下鼓的起音。我们要找的是两者之间的缝隙。",
        2470,
        "morph",
        1050,
        "",
    ),
    ("Sona Dial", "把手放到旋钮上。沿着金属外圈往上看，刻度和波形都在手边。", 4000, "morph", 1430, ""),
    (
        "转动找位置，轻按做标记",
        "这只旋钮把两种动作分开。手指沿着侧面转动来试听，找到合适的位置，再按下中央的显示盘。",
        3250,
        "none",
        0,
        "",
    ),
    (
        "外圈的 172 道竖纹",
        "这一圈有 172 道细纹，指腹接触的是凸起的纹路。转动时，手指可以沿着外圈继续走。",
        3150,
        "morph",
        1620,
        "complete",
    ),
    ("外圈转，底座不动", "从侧面看，一道细缝把能转的外圈和下方的底座分开。", 3100, "morph", 1600, "complete"),
    (
        "旋钮里的四层结构",
        "最上面是显示波形的圆盘。下方的外圈负责转动，灯环指示标记状态，最底下是支撑整个旋钮的底座。",
        5600,
        "morph",
        1400,
        "complete",
    ),
    (
        "按下时，灯环亮起",
        "把四层合回去。按下中央显示盘，灯环给出橙色反馈，表示已经记下一个剪辑点。",
        2610,
        "morph",
        1300,
        "complete",
    ),
    (
        "一圈 96 格",
        "外圈从细纹过渡到表面的刻度。这里一圈分成 96 格，每四格有一道长刻度。橙色指针标出旋转角度。",
        3870,
        "morph",
        1410,
        "blank",
    ),
    (
        "波形留在正中",
        "转动外圈时，中央的波形始终朝向你。橙色表示已听过的部分，白色表示接下来会听到的声音。",
        3800,
        "morph",
        1480,
        "blank",
    ),
    (
        "先找到鼓声",
        "把表盘上的波形铺开。现在听到的是掌声，往前转，注意第一下明显突起的低音鼓。",
        3250,
        "morph",
        1220,
        "",
    ),
    ("起点", "播放线停在两秒的位置。听到鼓声的起音，轻按一下，把这里记作片段的开头。", 3400, "morph", 1000, ""),
    ("终点", "沿着同一条波形走到第六秒。下一阵掌声就要进来，在这里再按一下，记下结尾。", 3600, "morph", 1370, ""),
    (
        "两个小节，正好 4 秒",
        "从第二秒到第六秒，刚好是两个小节。把选中的部分单独拿出来，听听最后一拍如何接上第一拍。",
        2360,
        "morph",
        1120,
        "",
    ),
    ("听听接缝", "这次我们把这四秒连放两遍。留意中间的交界，下一轮的第一拍有没有接上？", 8260, "morph", 1340, ""),
    (
        "掌声留在原录音里",
        "剪出的片段首尾都落在节拍上。原录音还在，以后想把观众的掌声加回来，仍然可以重新选取。",
        3310,
        "morph",
        970,
        "drum",
    ),
    ("石墨", "深色外壳把高光收窄。关灯工作时，刻度与灯环是最容易辨认的部分。", 2670, "morph", 1520, "carbon"),
    ("钛银", "回到旋钮本身。钛银色的外圈把光线铺开，侧面的竖纹在明暗之间交替出现。", 2520, "morph", 1450, "pearl"),
    ("赤铜", "再换一种偏暖的表面，外圈的金属色和橙色指针靠得更近。", 2470, "morph", 1450, "copper"),
    ("三种配色", "三个版本采用同一套操作方式。挑一个适合自己工作台的颜色。", 1870, "morph", 1580, "pearl"),
    ("Sona Dial", "最后，再听一次我们刚刚剪下来的两个小节。谢谢。", 4900, "morph", 1680, "pearl"),
]


def assets(key):
    return [str(A / (key + ".png"))] if key else []


brief = PresentationBrief(
    "Sona Dial 音频剪辑旋钮",
    product_type="hardware",
    duration_min=sum(x[2] + x[4] for x in entries) / 60000,
    motion_intensity="cinematic",
    strict_slide_count=True,
    allow_bridge_slides=False,
    slides_input=[SlideInput(t, speaker_notes=n, assets=assets(k)) for t, n, hold, kind, dur, k in entries],
)
plan = ArtDirector().design(brief)
(OUT / "storyboard.json").write_text(
    json.dumps({"proposal": plan.to_dict(), "show": entries}, ensure_ascii=False, indent=1), encoding="utf8"
)
d = DeckBuilder(
    "Sona Dial",
    theme="keynote_dark",
    bg="040405",
    latin="Segoe UI",
    cjk_light="Microsoft YaHei",
    cjk_bold="Microsoft YaHei",
    strict_slide_count=True,
    allow_bridge_slides=False,
    motion_intensity="cinematic",
    slide_width_in=40 / 3,
    cache_dir=OUT / ".cache",
)
W, H = d.sw, d.sh
X = W / 2
WHITE = "F8F8F6"
MUTED = "B6B6BD"
OR = "FF803B"
LIGHT = "EFEEEB"
BLACK = "131314"


def notes(s, n):
    p = s.notes_slide.notes_text_frame
    p.clear()
    h = p.paragraphs[0]
    h.text = "讲者备注"
    h.runs[0].font.bold = True

    def bullet(msg):
        b = p.add_paragraph()
        b.text = msg
        ET.SubElement(b._p.get_or_add_pPr(), qn("a:buChar"), char="•")

    bullet(entries[n - 1][1])
    src = {
        1: "原创 Sona Dial 概念模型与渲染。操作方式为概念演示。",
        2: "鼓手场景为生成式概念插图。",
        3: "原创合成声音，48 kHz。波形来自本页嵌入的 8 秒音频。",
        5: "Sona Dial 原创模型，Blender Cycles 渲染，共 240 帧。",
        7: "Sona Dial 三维模型的滚花外圈由 172 道竖纹组成。",
        9: "原创模型分层渲染。此图展示外观结构，未包含内部电子元件。",
        11: "模型表盘共 96 格，每四格一条长刻度。",
        16: "示例音频为每分钟 120 拍，四四拍。两个小节共 8 拍，时长 4 秒。",
        17: "取原音第 2 至第 6 秒，连续播放两次。",
        18: "鼓手场景为生成式概念插图。",
    }
    if n in src:
        p.add_paragraph()
        p.add_paragraph()
        h = p.add_paragraph()
        h.text = "素材说明"
        h.runs[0].font.bold = True
        bullet(src[n])


def page(n, bg="040405"):
    assert len(d.prs.slides) == n - 1
    t, c, hold, k, dur, _ = entries[n - 1]
    if n == 5:
        s = insert_studio_clip(d, ST / "dolly.mp4", ST / "poster.png", milliseconds=hold)
    else:
        s = d.new_slide(bg=bg)
        if k != "none":
            d.set_transition(s, kind=k, dur=dur)
        set_slide_dwell(s, hold)
    if n == 5:
        d.set_transition(s, kind=k, dur=dur)
        set_slide_dwell(s, hold)
    for node in s._element.xpath(".//a:hlinkClick"):
        if node.get(qn("r:id")) == "":
            node.attrib.pop(qn("r:id"))
    s._element.cSld.set("name", t)
    notes(s, n)
    return s


def snd(s, key):
    bg = key == "underscore"
    fn = R / (key + (".mp3" if bg else ".wav"))
    wav = Part(
        PackURI("/ppt/media/" + fn.name), "audio/mpeg" if bg else "audio/wav", d.prs.part.package, fn.read_bytes()
    )
    rid = s.part.relate_to(wav, RT.AUDIO)
    rid2 = s.part.relate_to(wav, "http://schemas.microsoft.com/office/2007/relationships/media")
    # A native media command and an existing artwork thumbnail keep the show self-contained.
    tpl = ET.fromstring(
        '<root><p:audio xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cMediaNode vol="80000" showWhenStopped="0"><p:cTn id="7" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:endCondLst><p:cond evt="onStopAudio" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst></p:cTn><p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cMediaNode></p:audio><p:par xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cTn id="5" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="6" dur="8000" fill="hold"/><p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par></root>'
    )
    pic = s.shapes.add_picture(str(A / "lead.png"), Inches(0.021), Inches(0.021), Pt(0.5), Pt(0.5))
    pic.name = "Audio " + key
    nv = pic._element.xpath("./p:nvPicPr/p:nvPr")[0]
    ET.SubElement(nv, qn("a:audioFile"), {qn("r:link"): rid})
    ext = ET.SubElement(ET.SubElement(nv, qn("p:extLst")), qn("p:ext"), uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}")
    ET.SubElement(
        ext,
        "{http://schemas.microsoft.com/office/powerpoint/2010/main}media",
        {qn("r:embed"): rid2},
        nsmap={"p14": "http://schemas.microsoft.com/office/powerpoint/2010/main"},
    )
    time = s._element.xpath("./p:timing")[0]
    root = time.xpath('.//p:cTn[@nodeType="tmRoot"]/p:childTnLst')[0]
    cid = 1 + max(int(t.get("id")) for t in time.xpath(".//p:cTn"))
    src = tpl.find(".//" + qn("p:audio"))
    src.find(".//" + qn("p:cTn")).set("id", str(cid))
    src.find(".//" + qn("p:spTgt")).set("spid", str(pic.shape_id))
    root.append(src)
    if bg:
        src.find(".//" + qn("p:cMediaNode")).set("numSld", "23")
        src.find(".//" + qn("p:cTn")).set("fill", "hold")
        src.find(".//" + qn("p:cond")).set("delay", "0")
        return
    command = tpl.find(".//" + qn("p:cmd")).getparent().getparent().getparent()
    c = command.find(qn("p:cTn"))
    c.set("id", str(cid + 1))
    c.set("nodeType", "withEffect")
    child = c.find(".//" + qn("p:cTn"))
    child.set("id", str(cid + 2))
    child.set("dur", "4000" if key == "solo" else "8000")
    command.find(".//" + qn("p:spTgt")).set("spid", str(pic.shape_id))
    startgrp = time.xpath('.//p:cTn[@id="4"]/p:childTnLst')[0]
    startgrp.insert(1, command)


def tx(s, t, x, y, w, h, pt, col=WHITE, bold=True, align="l", name="Title", **kw):
    assert not (name in ("Title", "Subtitle") and t.endswith(("。", ".")))
    z = d.text(s, x, y, w, h, t, size=pt, color=col, bold=bold, anchor="m", align=align, name=name, **kw)
    z.text_frame.word_wrap = False
    return z


def mid(s, t, y, h, pt, col=WHITE, bold=True, name="Title", **kw):
    return tx(s, t, 0.32, y, W - 0.64, h, pt, col, bold, "c", name, **kw)


def art(s, k, x, y, w, id=None, rot=0, shadow=False):
    file = (ST if k in ["ring", "wheel", "ringon", "ringoff", "base"] else A) / (k + ".png")
    pic = s.shapes.add_picture(str(file), Inches(x), Inches(y), width=Inches(w))
    pic.name = "!!" + (id or k)
    if rot:
        pic.rotation = rot
    if shadow:
        effects = ET.SubElement(pic._element.spPr, qn("a:effectLst"))
        sh = ET.SubElement(
            effects, qn("a:outerShdw"), blurRad="426000", dist="196000", dir="5400000", algn="ctr", rotWithShape="0"
        )
        ET.SubElement(ET.SubElement(sh, qn("a:srgbClr"), val="0D0906"), qn("a:alpha"), val="24500")
    return pic


def fill(s, k, zoom=1, focus=(0.5, 0.5)):
    return picture_cover(s, A / (k + ".png"), "!!" + k, (0, 0, W, H), zoom=zoom, focus=focus)


def enter(s, shapes, dur=760, gap=115, delay=0, curve=EasingCurve.MINIMUM_JERK, dist=0.039):
    tl = MotionTimeline(d._slide_num(s))
    for i, z in enumerate(shapes):
        tl.add_action(
            TimelineAction(
                z.shape_id,
                duration=dur,
                easing=curve,
                direction="up",
                distance=dist,
                relation=TimingRelation.WITH_PREVIOUS,
                delay=gap if i else delay,
            )
        )
    tl.apply_to_slide(s)


def line(s, x, y, h, col, name, w=0.035):
    return d.rect(s, x - w / 2, y - h / 2, w, h, fill=col, name="!!" + name, radius=0.5)


with wave.open(str(R / "original.wav"), "rb") as audio:
    signal = np.frombuffer(audio.readframes(audio.getnframes()), "<i2").astype(float) / 32768


def levels(a, b, n):
    parts = np.array_split(signal[round(a * 48000) : round(b * 48000)], n)
    vs = np.array([np.sqrt((p * p).mean()) * 0.64 + np.max(abs(p)) * 0.36 for p in parts])
    return 0.055 + 0.945 * (vs / np.max(vs)) ** 0.82


def bars(s, a, b, n, x, y, w, h, color=lambda i: WHITE, group="sample", *_, heights=None, thick=0.54):
    heights = levels(a, b, n) if heights is None else heights
    return [
        line(s, x + (i + 0.5) * w / n, y, h * level, color(i), f"{group}{i + round(a * 16):03}", w / n * thick)
        for i, level in enumerate(heights)
    ]


def player(s, x, y, w, h, objects, duration=8000):
    head = line(s, x, y, h + 0.66, OR, "playhead", 0.047)
    tl = MotionTimeline(d._slide_num(s))
    tl.add_action(
        TimelineAction(
            head.shape_id,
            relation=TimingRelation.WITH_PREVIOUS,
            duration=duration,
            easing=EasingCurve.LINEAR,
            direction="left",
            travel=((0.0, -w / W), (1.0, 0.0)),
        )
    )
    last = 0
    for i, bar in enumerate(objects):
        t = round((i + 0.5) * duration / len(objects))
        tl.add_action(
            TimelineAction(bar.shape_id, relation=TimingRelation.WITH_PREVIOUS, delay=t - last, duration=74, fill_to=OR)
        )
        last = t
    tl.apply_to_slide(s)
    # The rest pose for a player is its first visible sample, even during a Morph.
    keys = s._element.xpath(".//p:anim/p:tavLst/p:tav/p:val/p:strVal")
    assert len(keys) == 2
    attr = keys[1].get("val")
    keys[0].set("val", attr)
    keys[1].set("val", attr + f"+{w / W:.7f}")


def tick(s, text, x, y, c=MUTED, size=16, tag=None):
    return tx(s, text, x - 0.84, y, 1.68, 0.48, size, c, False, "c", tag or "time")


def times(s, x, w, y):
    for i in (0, 2, 4, 6, 8):
        tick(s, "0:0" + str(i), x + i * w / 8, y, MUTED, 16, "!!t" + str(i))


def crop_to_stage(pic, extend=False):
    x, y, w, h = [getattr(pic, z) / 914400 for z in ("left", "top", "width", "height")]
    u, v = max(0, x), max(0, y)
    a, b = min(W, x + w), min(H, y + h)
    if extend:
        u, v, a, b = 0, 0, W, H
    pic.crop_left = (u - x) / w
    pic.crop_top = (v - y) / h
    pic.crop_right = (x + w - a) / w
    pic.crop_bottom = (y + h - b) / h
    pic.left = Inches(u)
    pic.top = Inches(v)
    pic.width = Inches(a - u)
    pic.height = Inches(b - v)


def iris(s, full):
    if d._slide_num(s) > 3:
        from copy import deepcopy

        bg = s._element.cSld.find(qn("p:bg")).find(qn("p:bgPr"))
        pic = picture_cover(s, ST / "poster.png", "!!knurl", (0, 0, W, H))
        src = deepcopy(pic._element.find(qn("p:blipFill")))
        src.tag = qn("a:blipFill")
        bg.replace(bg[0], src)
        pic._element.getparent().remove(pic._element)
    z = 0.001 if full else X + 0.003
    for x, side in [(0, "left"), (W - z, "right")]:
        d.rect(s, x, 0, z, H, shape=MSO_SHAPE.RECTANGLE, fill="040405", radius=0, name="!!blade_" + side)


def stack(s, x, y, w, seps):
    for k, delta in zip(["base", "ring", "wheel", "display"], seps):
        img = (
            ("ringon" if d._slide_num(s) == 10 else "ringoff" if d._slide_num(s) == 8 else "ring") if k == "ring" else k
        )
        n = d._slide_num(s)
        if k == "display":
            ww = w * 0.971
            hh = ww * math.sin(0.365)
            cy = y + delta + (0.30808 - 0.216 * math.cos(0.365) / 2.12) * w
            z = art(s, "face", x + (w - ww) / 2, cy - hh / 2, ww, id="encoder")
            z.height = Inches(hh)
        else:
            z = art(s, img, x, y + delta, w, id="stack::" + k)
        crop_to_stage(z, n in (6, 7, 8))


def caption(s, l1, l2, x, y, w, pt=46):
    p = tx(s, l1, x, y, w, 0.91, pt)
    q = tx(s, l2, x, y + 0.96, w, 0.91, pt, OR, True, "l", "Subtitle")
    return [p, q]


# Opening
s = page(1, "000000")
fill(s, "drum", 3.33, (0.15, 0.51))
fill(s, "lead")
t1 = tx(s, "Sona", 0.80, 1.96, 4.36, 1.34, 88, char_sp=-275)
t2 = tx(s, "Dial", 0.81, 3.20, 4.14, 1.36, 88, OR, char_sp=-240)
t3 = tx(s, "桌面音频剪辑旋钮", 0.89, 4.94, 4.35, 0.49, 20, "D7D7D7", False, "l", "Subtitle")
t4 = tx(s, "概念设计", 0.91, 6.74, 3, 0.34, 13, "ABA9A5", False, "l", "caption", char_sp=130)
enter(s, [t1, t2, t3, t4], 860, 133)
s = page(2, "000000")
fill(s, "drum")
picture_cover(s, A / "lead.png", "!!lead", (W - 4.4, 0, 4.4, H), focus=(0, 0.5))
p = caption(s, "第一拍", "在哪儿？", 0.88, 2.18, 5.2, 56)
bars(s, 0, 8, 128, 0.97, 4.98, 3.88, 0.77, lambda i: "F79455" if 32 <= i < 96 else "8D8985", thick=0.59)

# Play the same PCM that was used to build every sample.
s = page(3)
iris(s, False)
mid(s, "先听这 8 秒", 0.80, 1.02, 49)
left = 1.04
length = W - 2 * left
v = bars(s, 0, 8, 128, left, 3.99, length, 2.62, lambda i: "A7A8AE")
times(s, left, length, 5.96)
player(s, left, 3.99, length, 2.62, v)
snd(s, "original")
s = page(4)
iris(s, False)
mid(s, "只留下中间的鼓点", 0.82, 1.02, 45)
bars(s, 0, 8, 128, left, 4.18, length, 2.42, lambda i: OR if 32 <= i < 96 else "66676B")
for j, (msg, f) in enumerate([("掌声", 0.125), ("两个小节", 0.5), ("掌声", 0.875)]):
    tx(s, msg, left + f * length - 1.26, 2.06, 2.52, 0.55, 20, OR if j == 1 else MUTED, False, "c", "segment")
times(s, left, length, 5.95)
s = page(5)
iris(s, True)
s = page(6, "000000")
top = H / 2 - 5.43 * 1220 / 1980 / 2
stack(s, 6.14, top, 5.43, [0] * 4)
picture_cover(s, ST / "tail.png", "!!dolly", (0, 0, W, H))
p = caption(s, "转动找位置", "轻按做标记", 1.88, 2.66, 5.08, 43)
enter(s, p, 800, 260, 30, EasingCurve.SPRING)
s = page(7, "000000")
# A tight, optically correct crop of the real knurling.
stack(s, 5.43, -2.53, 17.95, [0] * 4)
# The photographed scene and isolated components share the projection while the lighting changes.
shot = s.shapes.add_picture(str(ST / "tail.png"), 0, 0, Inches(W), Inches(H))
shot.name = "!!dolly"
rx = 17.95 / 5.43
ry = rx
shot.crop_left = (6.14 - 5.43 / rx) / W
shot.crop_top = (top + 2.53 / ry) / H
shot.crop_right = 1 - shot.crop_left - 1 / rx
shot.crop_bottom = 1 - shot.crop_top - 1 / ry
ET.SubElement(shot._element.find(".//" + qn("a:blip")), qn("a:alphaModFix"), amt="0")
p = tx(s, "172", 0.76, 2.02, 4.53, 1.99, 99, OR, char_sp=-250)
q = tx(s, "道竖纹围成一圈", 0.96, 4.26, 4.30, 0.68, 27, WHITE, True, "l", "Subtitle")
# Hold the typography still as the dial passes beneath it.
s = page(8)
stack(s, 5.33, 1.52, 7.56, [0] * 4)
p = caption(s, "外圈转", "底座不动", 0.8, 2.55, 4.6, 46)
s = page(9)
stack(s, 1.31, 2.37, 4.15, [2.23, 0.68, -0.96, -2.32])
for i, (t, e, y) in enumerate(
    [
        ("显示盘", "查看波形，按下做标记", 0.46),
        ("滚花外圈", "左右转动，回听或快进", 2.24),
        ("灯环", "亮起表示标记成功", 3.92),
        ("底座", "支撑旋钮，贴合桌面", 5.51),
    ]
):
    tx(s, t, 7.47, y, 5.4, 0.56, 27, OR if i == 2 else WHITE, True, "l", "Panel heading")
    tx(s, e, 7.47, y + 0.62, 5.4, 0.51, 18, MUTED, False, "l", "detail")
s = page(10)
stack(s, 0.21, 1.65, 7.66, [0] * 4)


# The dial is foreshortened in the assembled position, then tips up to face us.
def dial(s, cx, cy, w, angle, f, pitch=1):
    hh = w * pitch
    disk = art(s, "face", cx - w / 2, cy - hh / 2, w, id="encoder", rot=angle)
    disk.height = Inches(hh)
    d.rect(
        s, cx - 0.284 * w, cy - 0.284 * w, 0.568 * w, 0.568 * w, shape=MSO_SHAPE.OVAL, fill="06080B", name="!!screen"
    )
    bars(s, 0, 8, 128, cx - 0.256 * w, cy, 0.512 * w, 0.149 * hh, lambda i: OR if i < 128 * f else WHITE, thick=0.60)


caption(s, "按下时", "灯环亮起", 8.30, 2.65, 4.57, 43)
# The waveform on the fixed display keeps its orientation while the outer rim turns.
s = page(11)
dial(s, 4.04, 3.74, 6.62, 0, 0.0625)
p = tx(s, "96", 8.02, 1.68, 4.5, 1.98, 110, OR, char_sp=-250)
q = tx(s, "格刻度环绕表盘", 8.14, 3.88, 5.06, 0.69, 28)
r = tx(s, "每四格有一道长刻度。", 8.16, 4.85, 5.05, 0.54, 18, MUTED, False, "l", "detail")

s = page(12)
dial(s, 9.43, 3.74, 6.93, 31, 0.15625)
tx(s, "转动外圈", 0.94, 2.27, 5.1, 0.92, 40)
tx(s, "波形始终朝上", 0.94, 3.16, 5.1, 0.92, 40, OR, True, "l", "Subtitle")
tx(s, "听过的部分会变成橙色。", 1, 4.56, 5.02, 0.54, 18, MUTED, False, "l", "detail")
# Same 128 named bars travel from the center of the dial to the full audio view.
s = page(13)
mid(s, "往前转，找到第一下鼓声", 0.81, 1.04, 41)
bars(s, 0, 8, 128, left, 4.08, length, 2.50, lambda i: OR if i < 20 else "D3D3D6")
line(s, left + length * 0.15625, 4.08, 3.36, OR, "playhead::sample", 0.045)
times(s, left, length, 6.01)


def cut(n, title, clock, at):
    s = page(n)
    tx(s, title, 0.97, 0.80, 4.2, 0.98, 41)
    tx(s, clock, 6.01, 0.35, 6.26, 1.70, 72, OR, True, "r", "timecode", char_sp=-120)
    bars(
        s, 0, 8, 128, left, 4.18, length, 2.46, lambda i: "737479" if i < 32 or i >= 96 else (OR if n == 15 else WHITE)
    )
    if n == 15:
        line(s, left + length * 0.25, 4.18, 3.37, "A75730", "in", 0.041)
    line(s, left + length * at, 4.18, 3.37, OR, "playhead::sample", 0.044)
    times(s, left, length, 6.16)
    return s


cut(14, "按下，标记起点", "00:02.000", 0.25)
cut(15, "再按，标记终点", "00:06.000", 0.75)
s = page(16)
mid(s, "两个小节，正好 4 秒", 0.77, 1.05, 47)
bars(s, 2, 6, 64, left, 4.01, length, 2.55, lambda i: OR, "second", thick=0.46)
bars(s, 2, 6, 64, left, 4.01, length, 2.55, lambda i: OR, thick=0.52)
line(s, left, 4.01, 3.40, OR, "in", 0.041)
line(s, left + length, 4.01, 3.40, OR, "playhead::sample", 0.041)
for i in range(5):
    tick(s, "0:0" + str(i + 2), left + i * length / 4, 6.07, MUTED, 16, "!!t" + str(i + 2))
s = page(17)
mid(s, "连放两遍，听听接缝", 0.68, 1.1, 45)
v = bars(s, 2, 6, 64, left, 4.31, length / 2, 2.71, lambda i: "CBCBD1", "sample")
v += bars(s, 2, 6, 64, X, 4.31, length / 2, 2.71, lambda i: "97979E", "second")
tick(s, "第一遍", left + length * 0.25, 2.13, WHITE, 19)
tick(s, "第二遍", left + length * 0.75, 2.13, WHITE, 19)
for i in (0, 4, 8):
    tick(s, "0:0" + str(i), left + i * length / 8, 6.32, MUTED, 16)
player(s, left, 4.31, length, 2.71, v)
snd(s, "loop")
s = page(18, "000000")
fill(s, "drum", 1.17, (0.56, 0.59))
art(s, "carbon", 0.82, 4.56, 1.90, "finish_carbon")
for j, g in enumerate(["sample", "second"]):
    bars(s, 2, 6, 64, 2.91 + j * 1.05, 5.35, 1.05, 0.63, lambda i: OR, group=g)
p = caption(s, "掌声还在", "原录音里", 0.81, 1.47, 4.85, 46)
q = tx(s, "剪出的片段可以单独循环。", 0.85, 3.57, 4.87, 0.58, 18, "D6D4D1", False, "l", "detail")

# Finish carousel. The same three cutouts move between full and thumbnail views.
finishes = [
    ("carbon", "石墨", "000000", "F2F3F6", "C0C1C7"),
    ("pearl", "钛银", "25282D", "F4F5F8", "D0D4DE"),
    ("copper", "赤铜", "271914", "FFDDC9", "DDC0B2"),
]
for k, (key, title, bg, fg, secondary) in enumerate(finishes):
    s = page(19 + k, bg)
    if k == 0:
        picture_cover(s, A / "drum.png", "!!drum", (W - 2.4, 0, 2.4, H), focus=(0, 0.5))
    tx(s, title + "色", 0.97, 2.31, 3.62, 1.55, 68, fg, char_sp=-170)
    tx(s, "Sona Dial", 1.17, 4.18, 3.3, 0.53, 25, secondary, False, "l", "label")
    for i, (sku, _, *_) in enumerate(finishes):
        if i < k:
            art(s, sku, 1.2 + 1.22 * i, 5.39, 1.04, "finish_" + sku)
        if i == k:
            art(s, sku, 4.45, 0.87, 7.05, "finish_" + sku)
        if i > k:
            art(s, sku, 11.98, 2.1 if i == 1 else 5.85, 1.04, "finish_" + sku)
s = page(22, "0D0E10")
mid(s, "三种配色", 0.71, 1.05, 47, WHITE)
for i, (sku, zh, *_) in enumerate(finishes):
    x = X + (i - 1) * 4.09
    front = art(s, sku, x - 1.84, 2.20, 3.68, "finish_" + sku, shadow=False)
    if i == 1:
        front.crop_bottom = 1 - (H - 2.20) / (front.height / 914400)
        front.height = Inches(H - 2.2)
for i, (sku, zh, *_) in enumerate(finishes):
    x = X + (i - 1) * 4.09
    tx(s, zh, x - 1.8, 5.94, 3.6, 0.57, 23, WHITE, True, "c", "label")
s = page(23, "000000")
crop_to_stage(art(s, "pearl", X - 4.80, 3.77, 9.60, "finish_pearl", shadow=False))
tt = mid(s, "Sona Dial", 0.80, 1.62, 86, WHITE, char_sp=-260)
u = mid(s, "桌面音频剪辑旋钮", 2.59, 0.59, 22, "CECDCB", False, "Subtitle")
enter(s, [tt, u], 870, 245, 0, EasingCurve.MINIMUM_JERK)
snd(s, "solo")
assert len(d.prs.slides) == len(entries)
for n, slide in enumerate(d.prs.slides, 1):
    ids = set()
    for shape in slide.shapes:
        if shape.name.startswith("!!"):
            assert shape.name not in ids, (n, shape.name)
            ids.add(shape.name)
            d.actors.register_actor(
                ActorRecord(
                    actor_id=shape.name,
                    source_slide=n,
                    position=(shape.left / 914400, shape.top / 914400),
                    size=(shape.width / 914400, shape.height / 914400),
                    rotation=shape.rotation,
                )
            )
    for tr in slide._element.xpath(".//p:transition"):
        tr.set("advClick", "1")
d.prs.core_properties.title = "Sona Dial"
d.prs.core_properties.author = "Sona"
d.prs.core_properties.subject = "桌面音频剪辑旋钮概念发布会"
d.prs.core_properties.comments = ""
auto = OUT / "Sona-Dial.pptx"
live = OUT / "Sona-Dial-Live.pptx"
for slide in d.prs.slides:
    for tr in slide._element.xpath(".//p:transition"):
        tr.attrib.pop("advTm", None)
d.save(live)
for slide, entry in zip(d.prs.slides, entries):
    for tr in slide._element.xpath(".//p:transition"):
        tr.set("advTm", str(entry[2]))
if not os.environ.get("NO_MUSIC"):
    snd(d.prs.slides[0], "underscore")
d.save(auto)
print(len(entries), "slides planned", sum(x[2] + x[4] for x in entries) / 1000, flush=True)
if args.png or args.export:
    report = run_com_pipeline(
        auto,
        export_png_dir=OUT / "png",
        png_width=1440,
        png_height=810,
        export_mp4_path=(OUT / "office.mp4") if args.export else None,
        mp4_resolution=1080,
        mp4_fps=60,
        mp4_quality=96,
        use_timings=True,
        video_timeout_sec=800,
    )
    (OUT / "office.json").write_text(json.dumps(report, default=str, indent=2), encoding="utf8")
    print("Office export done", flush=True)
if args.verify:
    info = run_com_pipeline(live, verify_slideshow=True)
    (OUT / "show.json").write_text(json.dumps(info, default=str, indent=2), encoding="utf8")
    print("Show done", flush=True)
