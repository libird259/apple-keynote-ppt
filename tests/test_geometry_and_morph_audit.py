"""Geometry, composite-object, and negative structural audit tests."""
from __future__ import annotations

import zipfile
from pathlib import Path

from lxml import etree
from PIL import Image
from pptx import Presentation

from scripts import DeckBuilder, are_composite_siblings
from scripts.audit_structure import audit_structure, rotated_obb
from scripts.morph_engine import P_NS


def test_composite_sibling_recognition_rules():
    # Numbered / lettered sibling cards MUST NOT be treated as composite parts!
    assert are_composite_siblings("!!mod_1", "!!mod_2") is False
    assert are_composite_siblings("!!card_1", "!!card_2") is False
    assert are_composite_siblings("!!bento_a", "!!bento_b") is False

    # Explicit :: composite siblings ARE grouped
    assert are_composite_siblings("!!phone::frame", "!!phone::screen") is True
    assert are_composite_siblings("!!phone1::frame", "!!phone2::screen") is False

    # Legacy _f / _p only grouped when spatially overlapping >=45% on both slides
    assert are_composite_siblings(
        "!!web_main_f",
        "!!web_main_p",
        box_a=(1.0, 1.0, 4.0, 6.0),
        box_b=(1.1, 1.1, 3.9, 5.9),
        next_box_a=(6.0, 1.0, 9.0, 6.0),
        next_box_b=(6.1, 1.1, 8.9, 5.9),
    ) is True
    # Disjoint shapes sharing _f/_p are NOT composite
    assert are_composite_siblings(
        "!!item_f",
        "!!item_p",
        box_a=(1.0, 1.0, 2.0, 2.0),
        box_b=(8.0, 1.0, 9.0, 2.0),
    ) is False


def test_crossing_head_on_parallel_and_rotated_obb(tmp_path: Path):
    # 1. Negative test: !!mod_1 & !!mod_2 crossing MUST trigger MORPH_TRAJECTORY_CROSSING
    d = DeckBuilder(theme="dark")
    s1 = d.new_slide()
    d.rect(s1, 1.0, 2.0, 2.0, 1.2, fill="1F1F24", name="!!mod_1")
    d.rect(s1, 9.0, 2.0, 2.0, 1.2, fill="1F1F24", name="!!mod_2")
    s2 = d.new_slide()
    d.rect(s2, 9.0, 5.0, 2.0, 1.2, fill="1F1F24", name="!!mod_1")
    d.rect(s2, 1.0, 5.0, 2.0, 1.2, fill="1F1F24", name="!!mod_2")
    d.add_morph(s2)
    p_cross = tmp_path / "cross.pptx"
    d.save(p_cross)
    res_cross = audit_structure(p_cross)
    assert any(f["code"] == "MORPH_TRAJECTORY_CROSSING" for f in res_cross["findings"])

    # 2. Negative test: head-on collinear opposite motion between !!card_1 & !!card_2 MUST trigger crossing
    d_head = DeckBuilder(theme="dark")
    a1 = d_head.new_slide()
    d_head.rect(a1, 1.0, 3.0, 2.0, 1.2, fill="1F1F24", name="!!card_1")
    d_head.rect(a1, 9.0, 3.0, 2.0, 1.2, fill="1F1F24", name="!!card_2")
    a2 = d_head.new_slide()
    d_head.rect(a2, 9.0, 3.0, 2.0, 1.2, fill="1F1F24", name="!!card_1")
    d_head.rect(a2, 1.0, 3.0, 2.0, 1.2, fill="1F1F24", name="!!card_2")
    d_head.add_morph(a2)
    p_head = tmp_path / "head_on.pptx"
    d_head.save(p_head)
    res_head = audit_structure(p_head)
    assert any(f["code"] == "MORPH_TRAJECTORY_CROSSING" for f in res_head["findings"])

    # 3. Positive test: parallel motion between !!bento_a & !!bento_b MUST pass cleanly
    d_par = DeckBuilder(theme="dark")
    p1 = d_par.new_slide()
    d_par.rect(p1, 1.0, 2.0, 2.5, 1.2, fill="1F1F24", name="!!bento_a")
    d_par.rect(p1, 1.0, 4.0, 2.5, 1.2, fill="1F1F24", name="!!bento_b")
    p2 = d_par.new_slide()
    d_par.rect(p2, 8.0, 2.0, 2.5, 1.2, fill="1F1F24", name="!!bento_a")
    d_par.rect(p2, 8.0, 4.0, 2.5, 1.2, fill="1F1F24", name="!!bento_b")
    d_par.add_morph(p2)
    p_par = tmp_path / "parallel.pptx"
    d_par.save(p_par)
    res_par = audit_structure(p_par)
    assert not any(f["code"] == "MORPH_TRAJECTORY_CROSSING" for f in res_par["findings"])

    # 4. Negative test: rotated OBB straddling right edge
    x0, y0, x1, y1 = rotated_obb(11.4, 2.0, 2.0, 1.0, 45.0)
    assert x1 > 13.333
    d_rot = DeckBuilder(theme="dark")
    rs = d_rot.new_slide()
    d_rot.rect(rs, 11.4, 2.0, 2.0, 1.0, fill="1F1F24", rot=45.0, name="!!tilted")
    p_rot = tmp_path / "rotated.pptx"
    d_rot.save(p_rot)
    res_rot = audit_structure(p_rot)
    assert any(f["code"] == "EDGE_STRADDLE" for f in res_rot["findings"])


def test_group_shapes_and_negative_structural_faults(tmp_path: Path):
    # Group shape transform test
    prs = Presentation()
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    grp = sl.shapes.add_group_shape()
    sh = grp.shapes.add_textbox(914400 * 1, 914400 * 1, 914400 * 2, 914400 * 1)
    sh.text_frame.text = "Grouped"
    sh.name = "!!grp_child"
    sh2 = grp.shapes.add_textbox(914400 * 4, 914400 * 1, 914400 * 2, 914400 * 1)
    sh2.text_frame.text = "Grouped Dup"
    sh2.name = "!!grp_child"
    p_grp = tmp_path / "group_dup.pptx"
    prs.save(p_grp)
    res_grp = audit_structure(p_grp)
    assert any(f["code"] == "DUPLICATE_MORPH_NAME" for f in res_grp["findings"])

    # Dangling animation target + missing morph transition negative test
    d = DeckBuilder(theme="dark")
    s1 = d.new_slide()
    d.rect(s1, 1.0, 2.0, 2.0, 1.2, fill="1F1F24", name="!!hero")
    s2 = d.new_slide()
    d.rect(s2, 5.0, 2.0, 2.0, 1.2, fill="1F1F24", name="!!hero")
    # Inject dangling spTgt spid=999999
    s2._element.append(
        etree.fromstring(
            f'<p:timing xmlns:p="{P_NS}"><p:tnLst><p:par><p:cTn id="1" nodeType="tmRoot"><p:childTnLst>'
            f'<p:seq><p:cTn id="2" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3">'
            f'<p:childTnLst><p:set><p:cBhvr><p:cTn id="4" dur="1"/><p:tgtEl><p:spTgt spid="999999"/></p:tgtEl>'
            f'<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr></p:set>'
            f'</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'
        )
    )
    p_neg = tmp_path / "neg.pptx"
    d.save(p_neg)
    res_neg = audit_structure(p_neg)
    codes = {f["code"] for f in res_neg["findings"]}
    assert "MISSING_MORPH_TRANSITION" in codes
    assert "DANGLING_ANIMATION_TARGET" in codes

    # Aspect ratio distortion + corrupt embedded image negative test
    img_fp = tmp_path / "wide.png"
    Image.new("RGB", (400, 100), (40, 140, 240)).save(img_fp)
    d_img = DeckBuilder(theme="dark")
    si = d_img.new_slide()
    si.shapes.add_picture(str(img_fp), 914400, 914400, 914400 * 2, 914400 * 4)  # 4:1 distorted into 1:2!
    p_dist = tmp_path / "distort.pptx"
    d_img.save(p_dist)
    res_dist = audit_structure(p_dist)
    assert any(f["code"] == "IMAGE_ASPECT_DISTORTION" for f in res_dist["findings"])

    # Corrupt image byte stream inside ppt/media/
    p_corrupt = tmp_path / "corrupt_img.pptx"
    with zipfile.ZipFile(p_dist, "r") as zin, zipfile.ZipFile(p_corrupt, "w") as zout:
        for item in zin.infolist():
            data = b"NOT_A_PNG_STREAM" if item.filename.startswith("ppt/media/") else zin.read(item.filename)
            zout.writestr(item, data)
    res_corrupt = audit_structure(p_corrupt)
    assert any(f["code"] == "IMAGE_CORRUPT" for f in res_corrupt["findings"])
