"""Native picture transforms. All crops reference the intact source media."""
from pathlib import Path

from PIL import Image
from pptx.oxml.ns import qn
from pptx.util import Inches

from .exceptions import InvalidParameterError
from .product_stage import GRAPHITE

PICTURE_MOVES = {
    "infinite_push_in", "infinite_pull_out", "continuous_horizontal_pan",
    "continuous_vertical_scroll", "diagonal_camera_travel", "multi_layer_parallax",
    "portal_zoom", "split_gate", "accordion_reveal", "shape_mask_expansion",
}


def validate_artwork(effect, artwork):
    if artwork is None:
        return
    if effect not in PICTURE_MOVES:
        raise InvalidParameterError(f"{effect} does not accept a single artwork image")
    validate_picture(artwork)


def validate_picture(artwork):
    """Validate a scene image even when it has no named camera effect."""
    with Image.open(artwork) as im:
        if im.format not in ("JPEG", "PNG"):
            raise InvalidParameterError("Use a PNG or JPEG for picture moves")
        im.verify()


def picture_cover(slide, path, name, box, *, zoom=1., focus=(.5, .5), strip=(0., 1.), geometry="rect"):
    """Cover a box without stretching. A strip is a normalized slice of the same virtual canvas."""
    x, y, w, h = box
    left, right = strip
    if not 0 <= left < right <= 1 or min(w, h) <= 0 or zoom < 1:
        raise ValueError("Invalid crop or zoom")
    pic = slide.shapes.add_picture(str(path), *(Inches(v) for v in box))
    pic.name = name
    iw, ih = pic.image.size
    ratio = (w / (right-left) / h) / (iw/ih)
    cw, ch = min(1., ratio) / zoom, min(1., 1/ratio) / zoom
    u = min(1-cw, max(0., focus[0]-cw/2))
    v = min(1-ch, max(0., focus[1]-ch/2))
    pic.crop_left, pic.crop_right = u+cw*left, 1-u-cw*right
    pic.crop_top, pic.crop_bottom = v, 1-v-ch
    pic._element.spPr.find(qn("a:prstGeom")).set("prst", geometry)
    return pic


def picture_move(effect, actor, page, step, width, height, *, artwork=None, captioned=True):
    """Draw one of the two poses and return exact geometry for the actor registry."""
    path = Path(artwork) if artwork else GRAPHITE/"land.png"
    focus = (.5, .5) if artwork else (.695, .46)
    # Keep the gallery's header clear. Supplied images can use the full canvas.
    box = (.075, .253, .85, .626) if captioned else (0., 0., 1., 1.)
    x, y, w, h = [value * factor for value, factor in zip(box, (width, height)*2)]
    objects = {}

    def place(suffix, coords, *, source=path, **options):
        name = actor + ("::" + suffix if suffix else "")
        picture_cover(page, source, name, coords, **options)
        objects[name] = coords

    # The gallery demonstrates three focal lengths. Custom pictures
    # remain self-contained and never pick up unrelated sample assets.
    views = [path]*3 if artwork else [GRAPHITE/"lead.png", path, GRAPHITE/"plate_rotor.png"]
    if effect in ("infinite_push_in", "infinite_pull_out"):
        tight = step == int(effect == "infinite_push_in")
        if tight:
            place("", (x, y, w, h), focus=focus, zoom=2.05)
        else:
            place("", (x+w*.18, y+h*.03, w*.64, h*.94))
    elif effect == "continuous_horizontal_pan":
        for i in range(3):
            place(f"rail{i}", (x+(.508*(i-step))*w if 0 <= i-step < 2 else (-w*.5 if step else width+.01), y, .492*w, h),
                  source=views[i], focus=(.28+i*.28 if artwork else (.69 if i == 1 else .5), .46), zoom=[1.18, 1., 1.35][i])
    elif effect == "continuous_vertical_scroll":
        for i in range(3):
            place(f"band{i}", (x, y+(.52*(i-step))*h if 0 <= i-step < 2 else (-h*.5 if step else height+.01), w, .48*h),
                  source=views[i], focus=(.5, .26+i*.24 if artwork else [.52,.31,.41][i]), zoom=1.08)
    elif effect == "diagonal_camera_travel":
        place("", (x+w*(.33-.33*step), y+h*(.28-.28*step), w*.67, h*.72),
              focus=(focus[0], .72-.42*step), zoom=1.45)
    elif effect == "multi_layer_parallax":
        place("background", (x+step*w*.075, y, w*.716, h*.86), focus=focus)
        place("detail", (x+w*(.12+.52*step), y+.54*h, .36*w, h*.46), focus=focus, zoom=2.55)
    elif effect == "portal_zoom":
        diameter = min(w, h)*.92
        if step:
            place("iris", (x, y, w, h), focus=focus)
        else:
            place("iris", (x+(w-diameter)/2, y+(h-diameter)/2, diameter, diameter),
                  focus=focus, zoom=1.36, geometry="ellipse")
    elif effect == "split_gate":
        place("inside", (x, y, w, h), focus=focus, zoom=1. if step else 1.26)
        for i in range(2):
            start = x+w*i/2
            if step:
                start = -w*.52 if not i else width+w*.02
            place(f"gate{i}", (start, y, w/2, h), focus=focus, zoom=2.35,
                  strip=(i/2, (i+1)/2))
    elif effect == "accordion_reveal":
        for i in range(10):
            # Tiny overlaps hide PowerPoint's subpixel seams at projection scale.
            a, b = i/10, min(1., (i+1)/10+.00065)
            shift = 0 if step else (.14 if i % 2 else -.14)
            size = 1. if step else .69
            place(f"slat{i}", (x+w*(a+.05*(1-size)), y+h*((1-size)/2+shift),
                               w*(b-a)*size, h*size), strip=(a, b))
    elif effect == "shape_mask_expansion":
        side = min(w, h)*.6
        coords = (x, y, w, h) if step else (x+(w-side)/2, y+(h-side)/2, side, side)
        place("window", coords, focus=focus, geometry="roundRect", zoom=1 if step else 1.14)
    else:
        raise ValueError(effect)
    return objects
