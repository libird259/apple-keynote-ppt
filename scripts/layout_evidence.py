"""Bind a renderer choice to the specific slide content that went through it."""

from hashlib import sha256

from lxml import etree
from pptx.oxml.ns import qn

_URI = "{9F0B3B8E-29B3-410D-B630-5928C4798E01}"
_TAG = "{https://github.com/libird259/apple-keynote-ppt/ns/layout}renderedLayout"


def _digest(slide):
    # cSld includes the shape tree and background, not transition timers or notes.
    node = slide._element.find(qn("p:cSld"))
    return sha256(etree.tostring(node, method="c14n", exclusive=True)).hexdigest()


def stamp_layout(slide, layout):
    extensions = slide._element.find(qn("p:extLst"))
    if extensions is None:
        extensions = etree.SubElement(slide._element, qn("p:extLst"))
    for ext in extensions.findall(qn("p:ext")):
        if ext.get("uri") == _URI:
            extensions.remove(ext)
    ext = etree.SubElement(extensions, qn("p:ext"), uri=_URI)
    etree.SubElement(ext, _TAG, name=layout, contentHash=_digest(slide))


def layout_evidence(prs):
    layouts, missing, changed = [], [], []
    for i, slide in enumerate(prs.slides, 1):
        entries = slide._element.xpath(f'./p:extLst/p:ext[@uri="{_URI}"]')
        node = entries[0].find(_TAG) if len(entries) == 1 else None
        if node is None or not node.get("name"):
            missing.append(i)
            layouts.append(None)
        elif node.get("contentHash") != _digest(slide):
            changed.append(i)
            layouts.append(None)
        else:
            layouts.append(node.get("name"))
    complete = bool(layouts) and not missing and not changed
    return {
        "rendered_layouts": layouts,
        "rendered_layout_diversity_score": round(len(set(layouts)) / len(layouts), 3) if complete else None,
        "missing_slides": missing,
        "changed_slides": changed,
        "complete": complete,
    }
