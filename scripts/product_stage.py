"""Editable, camera-registered product poses and a full-frame media insert."""
from pathlib import Path

from PIL import Image
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn

from .assembly import PARTS, add_assembly
from .morph_engine import set_morph
from .motion_timeline import MotionTimeline, TimelineAction, TimingRelation

GRAPHITE = Path(__file__).resolve().parents[1] / "assets" / "graphite"
# Plate centres in a 13 1/3 x 7 1/2 design space. The next subject stays in
# the corner of the frame during each inspection, preparing the next move.
POSES = {
    "hero": [(9.02, 3.92, 8.4)] * 6,
    "spread": [(1.56, 5.65, 3.27), (3.36, 4.82, 3.34), (5.19, 4.16, 3.43),
               (7.22, 3.68, 3.65), (9.74, 2.85, 3.05), (11.7, 1.84, 3.38)],
    "impeller": [(0, 12, 6), (1, 10.8, 7), (1.42, 7.81, 7.9),
                 (9.44, 4.45, 14.22), (13.85, -.99, 3.12), (15, -2, 4.5)],
    "heat_sink": [(-2, 11.2, 5.8), (-.5, 9.72, 6.4), (3.87, 3.92, 15.45),
                  (11.79, .18, 7.38), (16, -2.2, 5.68), (18, -4, 6.4)],
    "return": [(4.12, 3.95, 8.38)] * 6,
}
DURATIONS = {"hero": 900, "spread": 1360, "impeller": 1080, "heat_sink": 1240, "return": 1550}


def product_pose(deck, slide, pose, *, actor="product", plates=GRAPHITE, light=True):
    """Place one pose on a slide. Accept a folder of six registered 4:3 PNGs."""
    if pose not in POSES:
        raise ValueError(f"Expected one of {tuple(POSES)}, got {pose!r}")
    for part in PARTS:
        with Image.open(Path(plates) / f"plate_{part}.png") as im:
            if abs(im.width - im.height * 4 / 3) > 1 or "A" not in im.getbands():
                raise ValueError(f"{part} needs a 4:3 transparent plate")
    unit = min(deck.sw / (40/3), deck.sh / 7.5)
    dx, dy = (deck.sw - (40/3)*unit)/2, (deck.sh - 7.5*unit)/2
    boxes = {part: (dx+x*unit, dy+y*unit, w*unit)
             for part, (x, y, w) in zip(PARTS, POSES[pose])}
    if light:
        hot = pose == "heat_sink"
        key = "copper" if hot else "rotor"
        x, y, _ = boxes[key]
        deck.glow(slide, x, y, 7.4*unit, "B3552B" if hot else "4678A7", alpha=43, slot=1)
        deck.glow(slide, x, y+3.5*unit, 5.7*unit, "844129" if hot else "293F61", alpha=32, slot=2)
    return add_assembly(slide, actor, boxes, plates=plates)


def stage_transition(deck, slide, pose, *, text=(), duration_ms=None):
    """Set a native transition and stagger only the supplied editable text."""
    if deck.reduced_motion:
        deck.set_transition(slide, kind="fade", dur=350)
        return
    if deck._slide_num(slide) > 1:
        set_morph(slide, dur=duration_ms if duration_ms is not None else DURATIONS[pose])
    if text:
        tl = MotionTimeline(slide_index=deck._slide_num(slide))
        for i, shape in enumerate(text):
            tl.add_action(TimelineAction(shape.shape_id, duration=445, distance=.012,
                                         delay=75 if i == 0 else 0, stagger_interval=90,
                                         relation=TimingRelation.STAGGER if i else TimingRelation.WITH_PREVIOUS))
        tl.apply_to_slide(slide)


def insert_studio_clip(deck, clip, poster, *, milliseconds, notes=""):
    """Insert a self-contained, muted 16:9 movie slide without COM or an external link."""
    if milliseconds <= 0:
        raise ValueError("A positive clip duration is required")
    if abs(deck.sw/deck.sh - 16/9) > .001:
        raise ValueError("This full-frame insert requires a 16:9 deck")
    clip, poster = Path(clip), Path(poster)
    if not clip.is_file() or not poster.is_file():
        raise FileNotFoundError("Both the clip and its poster must be present")
    slide = deck.new_slide(notes=notes, bg="05070B")
    if deck.reduced_motion:
        slide.shapes.add_picture(str(poster), 0, 0, deck.prs.slide_width, deck.prs.slide_height)
        return slide
    video = slide.shapes.add_movie(str(clip), 0, 0, deck.prs.slide_width, deck.prs.slide_height,
                                   poster_frame_image=str(poster), mime_type="video/mp4")
    video.name = "Studio shot"
    media = slide._element.find(".//" + qn("p:cMediaNode"))
    media.set("vol", "0")
    media.find(".//" + qn("p:cond")).set("delay", "0")
    timing = slide._element.find(qn("p:timing"))
    timing.addprevious(parse_xml(f'<p:transition {nsdecls("p")} advClick="1" advTm="{int(milliseconds)}"/>'))
    return slide
