"""Tests for semantic quantity/unit/role matching, entity isolation, and 8-mask metric ablation."""

from __future__ import annotations

from pptx import Presentation

from scripts import DeckBuilder, PresentationBrief, SlideInput
from scripts.audit_structure import audit_structure
from scripts.semantic_relay import extract_entities, extract_quantities, match_adjacent_slides


def test_quantity_unit_and_role_isolation():
    # Different values sharing the same unit must NEVER pair
    s_target = SlideInput("Order target", points=["目标交付 210 Fe"])
    s_input = SlideInput("Charge input", points=["入炉 280 Fe"])
    s_sep = SlideInput("Separated iron", points=["分离 265.4 Fe"])
    s_del = SlideInput("Delivered iron", points=["最终交付 265 Fe"])
    for a, b in ((s_target, s_input), (s_input, s_sep), (s_sep, s_del), (s_target, s_del)):
        m = match_adjacent_slides(a, b)
        assert m.kind != "quantity", f"Should not match {a.points} vs {b.points}: {m}"

    # Exact same quantity + unit + compatible role MUST match across points <-> metrics
    s_pts = SlideInput("Timing comparison", points=["Option A 0.88 s", "Option B 1.07 s", "Score 97%"])
    s_met = SlideInput("Decision window", metrics=["1.07 s"], points=["Act within the cyan window"])
    m_ok = match_adjacent_slides(s_pts, s_met)
    assert m_ok.kind == "quantity"
    assert abs(m_ok.left_quantity.value - 1.07) < 1e-6
    assert m_ok.left_quantity.unit == "s"

    # Incompatible units (97% vs 1.07 s; 8 s vs 1.20) must NEVER pair
    s_pct = SlideInput("Airflow score", metrics=["97%"])
    s_sec = SlideInput("Reaction window", metrics=["1.07 s"])
    assert match_adjacent_slides(s_pct, s_sec).kind != "quantity"

    s_time = SlideInput("Blowing hold", metrics=["8 秒"])
    s_ratio = SlideInput("Basicity ratio", points=["Ratio 1.20."])
    assert match_adjacent_slides(s_time, s_ratio).kind != "quantity"


def test_chinese_units_and_formula_token_boundaries():
    s_co = SlideInput("Which lane has CO?", points=["Center lane CO", "Right lane CO₂"])
    s_co2_only = SlideInput("Carbon dioxide product", points=["Generated CO₂ gas"])
    s_co_title = SlideInput("CO carries oxygen away", points=["Fe₂O₃ + 3CO → 2Fe + 3CO₂"])
    assert "CO" in {e.token for e in extract_entities(s_co)}
    assert "CO₂" in {e.token for e in extract_entities(s_co2_only)}
    assert "CO" not in {e.token for e in extract_entities(s_co2_only)}

    m_same = match_adjacent_slides(s_co, s_co_title)
    assert m_same.kind == "entity" and m_same.token == "CO"

    # Fe must NOT match Fe₂O₃
    s_fe = SlideInput("Raw iron mass", points=["Delivered 265 Fe"])
    s_ox = SlideInput("Oxide formula", points=["Formula Fe₂O₃"])
    assert match_adjacent_slides(s_fe, s_ox).kind == "none"

    # Chinese unit preserved without splitting
    qs = extract_quantities(SlideInput("Test", metrics=["1.07 秒", "2 斗"]))
    assert [(q.value, q.unit_raw) for q in qs] == [(1.07, "秒"), (2.0, "斗")]


def test_conflicting_roles_for_same_number_blocked():
    # Identical value+unit but conflicting roles (target vs delivered) must NOT match
    s1 = SlideInput("Plan", points=["目标 100 kW"])
    s2 = SlideInput("Actual", points=["实测 100 kW"])
    m = match_adjacent_slides(s1, s2)
    assert m.kind != "quantity"
    assert any("role_conflict" in r["reason"] for r in m.rejected_pairs)


def test_eight_mask_ablation_preserves_text_and_eliminates_fades(tmp_path):
    data = [
        ("Batch composition", ["5 units ore", "3 units fuel", "2 units flux"], []),
        ("Spacing effect", ["Clustered score 61%", "Layered score 97%"], ["0.88 s", "1.07 s"]),
        ("Active gas lane", ["Lane A N₂", "Lane S CO", "Lane D CO₂"], ["1.07 s"]),
        ("Oxygen transfer", ["Gas picks up oxygen.", "Fe₂O₃ + 3CO → 2Fe + 3CO₂"], []),
        ("Sustained airflow", ["Hold inside target band for 8 s.", "Release smoothly."], ["8 s"]),
        ("Ratio check", ["R₂ = m(CaO) / m(SiO₂)", "Baseline ratio is 1.20."], []),
    ]
    for mask in range(8):
        on = {j for b, j in enumerate([2, 3, 5]) if (1 << b) & mask}
        pages = [
            SlideInput(t, points=pts + (ms if k not in on else []), metrics=ms if k in on else [])
            for k, (t, pts, ms) in enumerate(data, 1)
        ]
        brief = PresentationBrief(
            "Thermal process study",
            product_type="research",
            occasion="technical_talk",
            target_slides=6,
            slides_input=pages,
            duration_min=2,
            allow_bridge_slides=False,
        )
        deck = DeckBuilder.from_brief(brief, cache_dir=tmp_path / "cache")
        out = tmp_path / f"mask{mask}.pptx"
        deck.save(out)

        audit = audit_structure(out)
        assert audit["errors"] == 0, f"mask{mask}: {audit['findings']}"
        assert audit["transition_mix"]["fade_targets"] == [], f"mask{mask} had fades: {audit['transition_mix']}"
        # Ensure all original content strings remain visible inside slide bounds
        prs = Presentation(str(out))
        visible = " ".join(
            sh.text
            for sl in prs.slides
            for sh in sl.shapes
            if sh.has_text_frame
            and sh.left + sh.width > 0
            and sh.left < prs.slide_width
            and sh.top + sh.height > 0
            and sh.top < prs.slide_height
        ).replace(" ", "").replace("\n", "")
        for title, pts, ms in data:
            for s in [title, *pts, *ms]:
                assert s.replace(" ", "") in visible, f"mask{mask} missing {s!r}"
        if mask == 7:
            # Verify mask7 does not collapse into 5 consecutive stacked_copy slides
            layouts = deck.direction_plan.rendered_layouts
            assert layouts.count("stacked_copy") < 4, f"mask7 repeated stacked_copy: {layouts}"
            assert all(b.semantic_link for b in deck.direction_plan.storyboard)
