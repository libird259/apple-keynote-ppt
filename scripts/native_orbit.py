"""Import a paired native PowerPoint 3D pose with its raster fallback."""
from pathlib import Path
from zipfile import ZipFile

from lxml import etree
from pptx.opc.package import Part
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn

ORBIT = Path(__file__).resolve().parents[1] / "assets" / "orbit"
MODEL_REL = "http://schemas.microsoft.com/office/2017/06/relationships/model3d"


def add_orbit_pose(slide, name: str, pose: int, *, center=None, scale=1.0):
    """Reuse one GLB per presentation and give every shape a distinct id."""
    package = slide.part.package
    model = next((part for part in package.iter_parts()
                  if getattr(part, "_akp_orbit", False)), None)
    if model is None:
        model = Part(package.next_partname("/ppt/media/model3d%d.glb"),
                     "model/gltf-binary", package, (ORBIT / "product.glb").read_bytes())
        model._akp_orbit = True
    node = parse_xml((ORBIT / f"pose{pose}.xml").read_bytes())
    shape_id = str(slide.shapes._next_shape_id)
    for prop in node.iter(qn("p:cNvPr")):
        prop.set("id", shape_id)
        prop.set("name", name)
    image_rid = slide.part.get_or_add_image_part(str(ORBIT / f"pose{pose}.png"))[1]
    model_rid = slide.part.relate_to(model, MODEL_REL)
    for el in node.iter():
        if qn("r:embed") in el.attrib:
            el.set(qn("r:embed"), model_rid if el.tag.endswith("}model3d") else image_rid)
    box = node.find(".//" + qn("p:xfrm"))
    if center:
        from pptx.util import Inches
        for xf in node.iter(qn("p:xfrm"), qn("a:xfrm")):
            off, ext = xf.find(qn("a:off")), xf.find(qn("a:ext"))
            for axis, origin in zip("xy", center):
                size = int(float(ext.get("c" + axis)) * scale)
                ext.set("c" + axis, str(size))
                if xf is box or xf.getparent().tag == qn("p:spPr"):
                    off.set(axis, str(int(Inches(origin) - size / 2)))
    slide.shapes._spTree.insert_element_before(node, "p:extLst")
    return tuple(int(el.get(key)) / 914400 for el, keys in zip(box, (("x", "y"), ("cx", "cy"))) for key in keys)


def extract_poses(source: Path, dest: Path = ORBIT):
    """Extract the two am3d shapes from a trusted, Office-authored reference deck."""
    from posixpath import normpath
    dest.mkdir(exist_ok=True, parents=True)
    with ZipFile(source) as archive:
        for index in (1, 2):
            page = etree.fromstring(archive.read(f"ppt/slides/slide{index}.xml"))
            rels = etree.fromstring(archive.read(f"ppt/slides/_rels/slide{index}.xml.rels"))
            paths = {r.get("Id"): normpath("ppt/slides/" + r.get("Target")) for r in rels}
            node = next(ac for ac in page.findall(".//{*}spTree/{*}AlternateContent")
                        if ac.find(".//{*}model3d") is not None)
            for el in node.iter():
                rid = el.get(qn("r:embed"))
                if rid:
                    data = archive.read(paths[rid])
                    if el.tag.endswith("}model3d"):
                        target = dest / "product.glb"
                        if index == 2 and target.read_bytes() != data:
                            raise ValueError("Poses must reference the same product")
                    else:
                        target = dest / f"pose{index}.png"
                    target.write_bytes(data)
            (dest / f"pose{index}.xml").write_bytes(etree.tostring(node, pretty_print=True))
