"""Continuity Engine, Bridge Slide Manager & Logical Page Map for apple-keynote-ppt v2.3.0."""
from __future__ import annotations

import json
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

from lxml import etree
from pptx.oxml.ns import qn

from .choreography_engine import ChoreographyEngine, get_transition_spec
from .exceptions import InvalidParameterError
from .morph_engine import inspect_transition, set_morph
from .picture_moves import PICTURE_MOVES, validate_artwork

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


def save_live_copy(source: Path, output: Path) -> Path:
    """Save a separate speaker-controlled copy without AKP bridge slides."""
    from pptx import Presentation

    if Path(source).resolve() == Path(output).resolve():
        raise InvalidParameterError("Choose a different file for the live copy")
    prs = Presentation(str(source))
    order = prs.slides._sldIdLst
    for slide, item in zip(list(prs.slides), list(order)):
        if is_bridge_slide(slide) is not None:
            prs.part.drop_rel(item.rId)
            order.remove(item)
    prs.save(str(output))
    return output


class BridgeSlideManager:
    """Creates invisible auto-advancing intermediate state slides without extra presenter clicks."""

    def __init__(self, allow_bridge_slides: bool = True, strict_slide_count: bool = False) -> None:
        self.allow_bridge_slides = bool(allow_bridge_slides)
        self.strict_slide_count = bool(strict_slide_count)
        self.page_map = LogicalPageMap()

    def can_insert(self) -> bool:
        """Strictly refuse extra physical slides when disabled or strict_slide_count is enabled."""
        return self.allow_bridge_slides and not self.strict_slide_count

    def rebuild(self, deck) -> None:
        """Use the presentation order, including existing bridge markers after reload."""
        self.page_map = LogicalPageMap()
        old = deck._slide_index_map
        deck._slide_index_map = {s.slide_id: i for i, s in enumerate(deck.prs.slides, 1)}
        new = {i: deck._slide_index_map[key] for key, i in old.items()}
        for i, slide in enumerate(deck.prs.slides, 1):
            meta = is_bridge_slide(slide)
            if meta is None:
                self.page_map.register_content(i)
            else:
                logical = len(self.page_map.logical_to_physical)
                self.page_map.register_bridge(i, logical, meta["transition_id"], meta["adv_tm_ms"],
                                              inspect_transition(slide).duration_ms or 0)
        if all(i == j for i, j in new.items()):
            return
        scenes = {}
        for i, scene in deck.actors.scenes.items():
            scene.slide_index = new[i]
            scene.logical_index = self.page_map.physical_to_logical[new[i]]
            for rec in scene.actors.values():
                rec.source_slide = new[rec.source_slide]
                if rec.target_slide in new:
                    rec.target_slide = new[rec.target_slide]
            scenes[new[i]] = scene
        deck.actors.scenes = scenes
        for link in deck.actors.handoffs:
            link.source_slide, link.target_slide = new[link.source_slide], new[link.target_slide]
        for obj in deck.scene.objects.values():
            obj.states = {new.get(i, i): state for i, state in obj.states.items()}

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
        if after_logical_slide not in self.page_map.logical_to_physical:
            raise InvalidParameterError("Bridge needs an existing logical source slide")
        position = self.page_map.logical_to_physical[after_logical_slide][-1]
        s = deck.prs.slides.add_slide(deck.blank)
        order = deck.prs.slides._sldIdLst
        if position < len(order) - 1:
            order.insert(position, order[-1])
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
        self.rebuild(deck)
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
        artwork: str | Path | None = None,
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
            artwork=artwork,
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
            scenes: List of dicts with optional keys `slide`, `title`, `effect`, `artwork`, `actor`, `target_actors`, `duration_ms`, `is_bridge`.
            mode: `"continuous"` (propagates Morph continuity) or `"editorial"` (gentle transitions).
            advance: `"single_click"` (intermediate bridge beats auto-advance via `advTm=50`) or `"per_slide"`.
        """
        if len(scenes) < 2:
            raise InvalidParameterError("sequence() requires at least 2 scenes")

        if mode not in {"continuous", "editorial"} or advance not in {"single_click", "per_slide"}:
            raise InvalidParameterError("Unsupported sequence mode or advance setting")
        manager = self.deck.bridge_manager
        automatic = manager.can_insert() and advance == "single_click" and mode == "continuous"
        # An explicit intermediate beat is optional, never an extra manual click
        # when the user has locked the number of content slides.
        if scenes[0].get("is_bridge") or scenes[-1].get("is_bridge"):
            raise InvalidParameterError("A bridge must be between two content slides")
        # Validate image inputs before any slides are inserted.
        for cfg in scenes[1:]:
            if cfg.get("effect"):
                get_transition_spec(cfg["effect"])
            validate_artwork(cfg.get("effect"), cfg.get("artwork"))
        if not automatic:
            scenes = [s for s in scenes if not s.get("is_bridge")]
        first = scenes[0]
        current = first.get("slide") or self.deck.new_slide(notes=first.get("notes", ""))
        result = [current]
        artwork = first.get("artwork")
        for idx, nxt in enumerate(scenes[1:]):
            prev = scenes[idx]
            effect = nxt.get("effect") or ("hero_to_feature" if idx == 0 else "object_to_object")
            duration = int(nxt.get("duration_ms", get_transition_spec(effect).duration_ms))
            artwork = nxt.get("artwork", artwork) if effect in PICTURE_MOVES else None
            target = nxt.get("slide")
            if nxt.get("is_bridge") and target is None:
                target = manager.create_bridge_slide(
                    self.deck, after_logical_slide=manager.page_map.physical_to_logical[self.deck._slide_num(current)],
                    transition_id=effect, morph_dur_ms=duration, adv_tm_ms=int(nxt.get("adv_tm_ms", 50)),
                )
            _, dest, _ = self.choreography.apply(
                effect, source_slide=current, target_slide=target,
                actor=nxt.get("actor") or prev.get("actor") or "seq_actor",
                target_actors=nxt.get("target_actors"), duration_ms=duration,
                stagger_ms=int(nxt.get("stagger_ms", 75)),
                title_a=prev.get("title"), title_b=nxt.get("title"), artwork=artwork,
                bridge_manager=manager if automatic and not (prev.get("is_bridge") or nxt.get("is_bridge")) else None,
            )
            if nxt.get("notes"):
                dest.notes_slide.notes_text_frame.text = nxt["notes"]
            if mode == "editorial" and not self.deck.reduced_motion:
                self.deck.set_transition(dest, kind="fade", dur=min(duration, 500))
            result.append(dest)
            current = dest
        return result
