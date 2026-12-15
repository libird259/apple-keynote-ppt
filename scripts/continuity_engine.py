"""Continuity Engine, Bridge Slide Manager & Logical Page Map for apple-keynote-ppt v2.1.0."""
from __future__ import annotations

import json
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

from lxml import etree
from pptx.oxml.ns import qn

from .actor_registry import ActorRecord, ActorRelation, HandoffLink
from .choreography_engine import ChoreographyEngine, get_transition_spec
from .exceptions import InvalidParameterError
from .morph_engine import set_morph

AKP_BRIDGE_EXT_URI = "{C2D7E8A1-3F54-4B90-9A12-8D4E5F6A7B01}"
AKP_BRIDGE_NS = "https://github.com/libird259/apple-keynote-ppt/ns/bridge"


@dataclass(frozen=True)
class BridgeSlideRecord:
    """Metadata tracking an auto-advancing intermediate Bridge Slide."""

    physical_slide: int
    logical_after_slide: int
    transition_id: str
    adv_tm_ms: int
    morph_dur_ms: int

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def mark_slide_as_bridge(slide, *, after_logical: int, transition_id: str, adv_tm_ms: int = 50) -> None:
    """Persist non-intrusive bridge marker inside slide `<p:extLst>` (zero notes/number pollution)."""
    sld = slide._element
    ext_lst = sld.find(qn("p:extLst"))
    if ext_lst is None:
        ext_lst = etree.SubElement(sld, qn("p:extLst"))
    for ext in list(ext_lst.findall(qn("p:ext"))):
        if ext.get("uri") == AKP_BRIDGE_EXT_URI:
            ext_lst.remove(ext)
    ext = etree.SubElement(ext_lst, qn("p:ext"))
    ext.set("uri", AKP_BRIDGE_EXT_URI)
    el = etree.SubElement(ext, f"{{{AKP_BRIDGE_NS}}}bridgeSlide")
    el.set("afterLogical", str(after_logical))
    el.set("transitionId", str(transition_id))
    el.set("advTmMs", str(adv_tm_ms))


def is_bridge_slide(slide) -> dict[str, Any] | None:
    """Return bridge metadata dict if `slide` is an internal Bridge Slide, else None."""
    sld = slide._element
    ext_lst = sld.find(qn("p:extLst"))
    if ext_lst is None:
        return None
    for ext in ext_lst.findall(qn("p:ext")):
        if ext.get("uri") == AKP_BRIDGE_EXT_URI:
            el = ext.find(f"{{{AKP_BRIDGE_NS}}}bridgeSlide")
            if el is not None:
                return {
                    "after_logical": int(el.get("afterLogical", "0")),
                    "transition_id": el.get("transitionId", ""),
                    "adv_tm_ms": int(el.get("advTmMs", "50")),
                }
    return None


@dataclass
class LogicalPageMap:
    """Maps logical content slide indices (1..M) to physical PPTX slide indices (1..N)."""

    logical_to_physical: dict[int, list[int]] = field(default_factory=dict)
    physical_to_logical: dict[int, int] = field(default_factory=dict)
    bridge_slides: list[BridgeSlideRecord] = field(default_factory=list)

    def register_content(self, physical_idx: int) -> int:
        logical_idx = len(self.logical_to_physical) + 1
        self.logical_to_physical[logical_idx] = [physical_idx]
        self.physical_to_logical[physical_idx] = logical_idx
        return logical_idx

    def register_bridge(self, physical_idx: int, after_logical: int, transition_id: str, adv_tm_ms: int, morph_dur_ms: int) -> None:
        self.physical_to_logical[physical_idx] = after_logical
        if after_logical in self.logical_to_physical:
            self.logical_to_physical[after_logical].append(physical_idx)
        self.bridge_slides.append(
            BridgeSlideRecord(
                physical_slide=physical_idx,
                logical_after_slide=after_logical,
                transition_id=transition_id,
                adv_tm_ms=adv_tm_ms,
                morph_dur_ms=morph_dur_ms,
            )
        )

    def to_manifest(self) -> dict[str, Any]:
        return {
            "logical_slide_count": len(self.logical_to_physical),
            "physical_slide_count": len(self.physical_to_logical),
            "bridge_count": len(self.bridge_slides),
            "logical_to_physical": self.logical_to_physical,
            "physical_to_logical": self.physical_to_logical,
            "bridges": [b.to_dict() for b in self.bridge_slides],
        }


class BridgeSlideManager:
    """Creates invisible auto-advancing intermediate state slides without extra presenter clicks."""

    def __init__(self, allow_bridge_slides: bool = True, strict_slide_count: bool = False) -> None:
        self.allow_bridge_slides = bool(allow_bridge_slides)
        self.strict_slide_count = bool(strict_slide_count)
        self.page_map = LogicalPageMap()

    def can_insert(self) -> bool:
        """Strictly refuse extra physical slides when disabled or strict_slide_count is enabled."""
        return self.allow_bridge_slides and not self.strict_slide_count

    def create_bridge_slide(
        self,
        deck,
        *,
        after_logical_slide: int,
        transition_id: str,
        morph_dur_ms: int = 380,
        adv_tm_ms: int = 50,
        bg: str | None = None,
    ):
        """Create an auto-advancing Bridge Slide (`advClick=0`, `advTm=50`) with zero text builds."""
        if not self.can_insert():
            raise InvalidParameterError(
                "Bridge slides are disabled (allow_bridge_slides=False or strict_slide_count=True)."
            )
        s = deck.prs.slides.add_slide(deck.blank)
        phys_idx = len(deck.prs.slides)
        deck._slide_index_map[s.slide_id] = phys_idx
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = deck.rgb(bg or deck.default_bg)

        # Configure immediate auto-advance after Morph completes, with zero click required
        if deck.reduced_motion:
            deck.add_fade_black(s, dur=min(350, morph_dur_ms))
            tr = s._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}transition")
            if tr is not None:
                tr.set("advClick", "0")
                tr.set("advTm", str(adv_tm_ms))
        else:
            set_morph(s, dur=morph_dur_ms, option="byObject", adv_click=False, adv_tm_ms=adv_tm_ms, mode="replace")

        mark_slide_as_bridge(s, after_logical=after_logical_slide, transition_id=transition_id, adv_tm_ms=adv_tm_ms)
        self.page_map.register_bridge(phys_idx, after_logical_slide, transition_id, adv_tm_ms, morph_dur_ms)
        return s

    def write_manifest(self, out_path: str | Path) -> Path:
        p = Path(out_path)
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps(self.page_map.to_manifest(), indent=2), encoding="utf-8")
        return p


class ContinuityEngine:
    """High-level orchestrator exposing `transition()`, `handoff()`, and `sequence()` on DeckBuilder."""

    def __init__(self, deck) -> None:
        self.deck = deck
        self.choreography = ChoreographyEngine(deck)

    def transition(
        self,
        *,
        source=None,
        target=None,
        effect: str = "hero_to_feature",
        actor: str = "hero",
        duration_ms: int | None = None,
        stagger_ms: int = 75,
        title_a: str | None = None,
        title_b: str | None = None,
    ) -> tuple[Any, Any, list[Any]]:
        """Apply one of the 36 spatial relay transitions between `source` and `target` slides."""
        return self.choreography.apply(
            effect,
            source_slide=source,
            target_slide=target,
            actor=actor,
            duration_ms=duration_ms,
            stagger_ms=stagger_ms,
            title_a=title_a,
            title_b=title_b,
            bridge_manager=self.deck.bridge_manager,
        )

    def handoff(
        self,
        *,
        source_actor: str,
        target_actors: list[str],
        effect: str = "radial_explode",
        source_slide=None,
        target_slide=None,
        stagger_ms: int = 65,
        duration_ms: int | None = None,
        title_a: str | None = None,
        title_b: str | None = None,
    ) -> tuple[Any, Any, list[Any]]:
        """Execute a 1-to-N or N-to-1 subject handoff between `source_actor` and `target_actors`."""
        if not target_actors:
            raise InvalidParameterError("target_actors cannot be empty for handoff()")
        return self.choreography.apply(
            effect,
            source_slide=source_slide,
            target_slide=target_slide,
            actor=source_actor,
            target_actors=target_actors,
            duration_ms=duration_ms,
            stagger_ms=stagger_ms,
            title_a=title_a,
            title_b=title_b,
            bridge_manager=self.deck.bridge_manager,
        )

    def sequence(
        self,
        *,
        scenes: list[dict[str, Any]],
        mode: str = "continuous",
        advance: str = "single_click",
    ) -> list[Any]:
        """Link 2+ scenes into a continuous multi-step chain with optional auto-playing bridge beats.

        Args:
            scenes: List of dicts with optional keys `slide`, `title`, `effect`, `actor`, `target_actors`, `duration_ms`, `is_bridge`.
            mode: `"continuous"` (propagates Morph continuity) or `"editorial"` (gentle transitions).
            advance: `"single_click"` (intermediate bridge beats auto-advance via `advTm=50`) or `"per_slide"`.
        """
        if len(scenes) < 2:
            raise InvalidParameterError("sequence() requires at least 2 scenes")

        created_slides: list[Any] = []
        for idx, cfg in enumerate(scenes):
            sl = cfg.get("slide")
            if sl is None:
                if idx > 0 and cfg.get("is_bridge") and advance == "single_click" and self.deck.bridge_manager.can_insert():
                    prev_logical = self.deck.bridge_manager.page_map.physical_to_logical.get(
                        self.deck._slide_num(created_slides[-1]), idx
                    )
                    sl = self.deck.bridge_manager.create_bridge_slide(
                        self.deck,
                        after_logical_slide=prev_logical,
                        transition_id=cfg.get("effect", "sequence_bridge"),
                        morph_dur_ms=int(cfg.get("duration_ms", 420)),
                    )
                else:
                    sl = self.deck.new_slide(notes=cfg.get("notes", ""))
            created_slides.append(sl)

        for idx in range(len(scenes) - 1):
            a_cfg, b_cfg = scenes[idx], scenes[idx + 1]
            sa, sb = created_slides[idx], created_slides[idx + 1]
            eff = b_cfg.get("effect") or ("hero_to_feature" if idx == 0 else "object_to_object")
            spec = get_transition_spec(eff)
            dur = int(b_cfg.get("duration_ms", spec.duration_ms))
            act = b_cfg.get("actor") or a_cfg.get("actor") or "seq_actor"

            # Ensure at least the shared hero carrier exists across sa -> sb when slides don't already define !!actors
            if not any(sh.name.startswith("!!") and not sh.name.startswith(("!!glow", "!!foot")) for sh in sa.shapes):
                self.deck.rect(sa, 1.2 + idx * 1.4, 2.4, 3.8, 2.8, fill=self.deck.theme.gradient("card_hi_grad"), line=self.deck.theme.color("border_highlight"), name=f"!!{act.lstrip('!')}")
            if not any(sh.name.startswith("!!") and not sh.name.startswith(("!!glow", "!!foot")) for sh in sb.shapes):
                self.deck.rect(sb, 1.2 + (idx + 1) * 1.8, 2.2, 4.2, 3.0, fill=self.deck.theme.gradient("card_hi_grad"), line=self.deck.theme.color("border_highlight"), name=f"!!{act.lstrip('!')}")
            if b_cfg.get("title") and not any(sh.name.startswith(("title", "!!title")) for sh in sb.shapes):
                self.deck.title(sb, b_cfg["title"], y=0.96, size=36, h=0.72)

            if self.deck.reduced_motion:
                self.deck.add_fade_black(sb, dur=min(700, dur))
            elif not b_cfg.get("is_bridge"):
                set_morph(sb, dur=dur, option="byObject", mode="replace")

            ia, ib = self.deck._slide_num(sa), self.deck._slide_num(sb)
            self.deck.actors.register_actor(ActorRecord(actor_id=act, source_slide=ia, position=(1.2 + idx * 1.4, 2.4), size=(3.8, 2.8), transition_role="handoff"))
            self.deck.actors.register_actor(ActorRecord(actor_id=act, source_slide=ib, position=(1.2 + (idx + 1) * 1.8, 2.2), size=(4.2, 3.0), transition_role="persist"))
            self.deck.actors.register_handoff(
                HandoffLink(
                    source_slide=ia,
                    target_slide=ib,
                    source_actors=[act],
                    target_actors=[act],
                    relation=ActorRelation.MULTI_SLIDE_CHAIN,
                    technique=eff,
                    narrative_meaning=f"Sequence step {idx + 1} ({mode})",
                )
            )
        return created_slides
