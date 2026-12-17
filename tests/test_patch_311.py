"""Cross-check authoring, saved OOXML, and evidence gating."""

import pytest
from PIL import Image
from pptx import Presentation

from scripts import DeckBuilder, PresentationBrief, SlideInput, audit_continuity
from scripts.audit_structure import audit_structure
from scripts.qa_runner import run_qa


def build(tmp_path, items, **kwargs):
    return DeckBuilder.from_brief(
        PresentationBrief("Test", slides_input=items, **kwargs),
        cache_dir=tmp_path,
        auto_advance=True,
    )


@pytest.mark.parametrize(
    "zoom,x,expected",
    [(1.1, 0.5, "infinite_pull_out"), (2.2, 0.5, "infinite_push_in"), (1.6, 0.75, "continuous_horizontal_pan")],
)
def test_crop_camera_round_trip(tmp_path, zoom, x, expected):
    image = tmp_path / "hero.png"
    Image.new("RGB", (640, 360), "orange").save(image)

    def detail(scale, focus):
        return SlideInput("Detail", content_kind="detail", assets=[image], focus=(focus, 0.5), detail_zoom=scale)

    deck = build(tmp_path, [detail(1.6, 0.5), detail(zoom, x)])
    path = tmp_path / "test.pptx"
    deck.save(path)
    assert deck.direction_plan.storyboard[0].recommended_transition == expected
    edge = audit_continuity(path)["transitions"][0]
    assert edge["transition"] == "morph" and edge["motion_pattern"] == expected


def test_origin_survives_reopen(tmp_path):
    path = tmp_path / "a.pptx"
    build(tmp_path, [SlideInput("First")]).save(path)
    before = path.read_bytes()
    other = tmp_path / "b.pptx"
    DeckBuilder.from_existing(path, cache_dir=tmp_path).save(other)
    assert path.read_bytes() == before
    assert audit_structure(other)["composition_mode"] == "from_brief"
    p = Presentation()
    p.slides.add_slide(p.slide_layouts[6])
    p.save(path)
    assert audit_structure(path)["composition_mode"] == "unknown"
    DeckBuilder.from_existing(path, cache_dir=tmp_path).save(other)
    assert audit_structure(other)["composition_mode"] == "unknown"


@pytest.mark.parametrize("names", [("s01",), ("s01", "s1"), ("s01", "s03"), ("s01", "s02", "s03"), ("s01", "broken02")])
def test_incomplete_evidence_cannot_pass(tmp_path, monkeypatch, names):
    path = tmp_path / "test.pptx"
    build(tmp_path, [SlideInput("A"), SlideInput("B")]).save(path)
    for name in names:
        dest = tmp_path / (name + ".png")
        if name.startswith("broken"):
            dest.write_bytes(b"not an image")
        else:
            Image.new("RGB", (160, 90), "green").save(dest)
    monkeypatch.setattr(
        "scripts.qa_runner.audit_motion",
        lambda *a, **kw: dict(
            passed=True,
            skipped=False,
            errors=0,
            warnings=0,
            findings=[],
            verification_level="rendered_mp4_video",
            frames=50,
        ),
    )
    rep = run_qa(path, png_dir=tmp_path, out_dir=tmp_path / "qa", visual_reviewed=True)
    assert rep["status"] == "FAIL" and not rep["full_verification_passed"]
    assert not rep["qa_coverage"]["rendered_png_frames"]
    assert rep["tier2"]["errors"] > 0


def test_role_changes_geometry_and_titles_resolve(tmp_path):
    items = [
        SlideInput("Title", points=["A", "B"], content_kind=k) for k in ("mechanism", "feature", "summary", "closing")
    ]
    items.extend(
        [SlideInput("Static", text_motion="spring", must_be_static=True), SlideInput("Kinetic", text_motion="cascade")]
    )
    deck = build(tmp_path, items)
    assert deck.direction_plan.rendered_layouts == [
        "numbered_steps",
        "split_feature",
        "summary_grid",
        "centered_close",
        "centered_title",
        "kinetic_cascade",
    ]
    poses = set()
    for s in list(deck.prs.slides)[:4]:
        boxes = {sh.text: (sh.left, sh.top, sh.width, sh.height) for sh in s.shapes if sh.has_text_frame}
        poses.add((boxes["A"], boxes["B"]))
    assert len(poses) == 4
