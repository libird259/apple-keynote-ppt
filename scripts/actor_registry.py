"""Cross-slide Actor, Scene, ContinuityChain, and Handoff registry for apple-keynote-ppt v3.3.0."""
from __future__ import annotations

import math
from dataclasses import asdict, dataclass, field
from enum import Enum
from typing import Any

from .exceptions import InvalidParameterError


class ActorRelation(str, Enum):
    """Supported semantic and spatial relationships between cross-slide actors."""

    PERSIST = "persist"
    SPLIT = "split"  # 1 -> N (handled via pre-staged occluded clones for 1-to-1 Morph)
    MERGE = "merge"  # N -> 1 (handled via converging occluded targets)
    EMERGE_BEHIND = "emerge_behind"
    RECEDE_BEHIND = "recede_behind"
    SUBJECT_TO_BG = "subject_to_bg"
    BG_TO_SUBJECT = "bg_to_subject"
    MULTI_SLIDE_CHAIN = "multi_slide_chain"
    FOCUS_HANDOFF = "focus_handoff"


@dataclass
class ActorRecord:
    """Complete spatial, visual, and semantic state of an actor on a slide transition."""

    actor_id: str
    semantic_role: str = "hero"  # hero | feature_card | chip | ui_widget | metric | device | backdrop | mask | bridge_clone
    source_slide: int = 1
    target_slide: int | None = None
    position: tuple[float, float] = (0.0, 0.0)
    size: tuple[float, float] = (1.0, 1.0)
    rotation: float = 0.0
    opacity: float = 1.0
    z_order: int = 0
    parent_actor: str | None = None
    child_actors: list[str] = field(default_factory=list)
    visible_region: tuple[float, float, float, float] | None = None
    motion_path: str = "linear"  # linear | arc | ease_out_glide | overshoot | parallax | orbit_3d | bridge_step
    transition_role: str = "persist"  # enter | persist | handoff | split_child | merge_source | exit | occluder | bridge
    continuity_group: str = "default"
    text_digest: str = ""
    is_decorative: bool = False

    def center(self) -> tuple[float, float]:
        return (self.position[0] + self.size[0] * 0.5, self.position[1] + self.size[1] * 0.5)

    def bbox(self) -> tuple[float, float, float, float]:
        return (
            self.position[0],
            self.position[1],
            self.position[0] + self.size[0],
            self.position[1] + self.size[1],
        )

    def moved_meaningfully(self, other: ActorRecord, pos_eps: float = 0.10, size_eps: float = 0.10, rot_eps: float = 1.0) -> bool:
        dx = abs(self.position[0] - other.position[0])
        dy = abs(self.position[1] - other.position[1])
        dw = abs(self.size[0] - other.size[0])
        dh = abs(self.size[1] - other.size[1])
        drot = abs(self.rotation - other.rotation)
        dop = abs(self.opacity - other.opacity)
        return max(dx, dy) >= pos_eps or max(dw, dh) >= size_eps or drot >= rot_eps or dop >= 0.15

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class HandoffLink:
    """Explicit attention transfer from source actor(s) to target actor(s)."""

    source_slide: int
    target_slide: int
    source_actors: list[str]
    target_actors: list[str]
    relation: ActorRelation
    technique: str
    eye_path: str = ""
    narrative_meaning: str = ""


@dataclass
class SceneNode:
    """Spatial scene metadata for one physical slide (content or bridge)."""

    slide_index: int
    logical_index: int
    is_bridge: bool = False
    hero_actor: str | None = None
    actors: dict[str, ActorRecord] = field(default_factory=dict)
    notes: str = ""


@dataclass
class ContinuityChain:
    """Multi-slide continuous identity chain for a visual subject."""

    chain_id: str
    semantic_role: str
    actor_ids: list[str] = field(default_factory=list)
    slides: list[int] = field(default_factory=list)
    total_distance_in: float = 0.0

    @property
    def length(self) -> int:
        return len(self.slides)


class ActorRegistry:
    """Manages cross-slide Actors, Scenes, HandoffLinks, and 1-to-1 Morph decomposition."""

    def __init__(self, slide_width: float = 13.333, slide_height: float = 7.5) -> None:
        self.sw = slide_width
        self.sh = slide_height
        self.scenes: dict[int, SceneNode] = {}
        self.handoffs: list[HandoffLink] = []

    @staticmethod
    def canonical_id(actor_id: str) -> str:
        clean = actor_id.strip()
        if not clean:
            raise InvalidParameterError("actor_id cannot be empty")
        return clean if clean.startswith("!!") else f"!!{clean}"

    def ensure_scene(self, slide_index: int, logical_index: int | None = None, is_bridge: bool = False) -> SceneNode:
        if slide_index not in self.scenes:
            self.scenes[slide_index] = SceneNode(
                slide_index=slide_index,
                logical_index=logical_index if logical_index is not None else slide_index,
                is_bridge=is_bridge,
            )
        return self.scenes[slide_index]

    def register_actor(self, record: ActorRecord) -> ActorRecord:
        record.actor_id = self.canonical_id(record.actor_id)
        scene = self.ensure_scene(record.source_slide)
        if record.visible_region is None:
            x, y = record.position
            w, h = record.size
            vx0, vy0 = max(0.0, x), max(0.0, y)
            vx1, vy1 = min(self.sw, x + w), min(self.sh, y + h)
            record.visible_region = (vx0, vy0, max(vx0, vx1), max(vy0, vy1))
        scene.actors[record.actor_id] = record
        if record.semantic_role == "hero" and not record.is_decorative and scene.hero_actor is None:
            scene.hero_actor = record.actor_id
        if record.parent_actor:
            parent_id = self.canonical_id(record.parent_actor)
            record.parent_actor = parent_id
            parent_rec = scene.actors.get(parent_id)
            if parent_rec is not None and record.actor_id not in parent_rec.child_actors:
                parent_rec.child_actors.append(record.actor_id)
        return record

    def register_handoff(self, link: HandoffLink) -> HandoffLink:
        link.source_actors = [self.canonical_id(a) for a in link.source_actors]
        link.target_actors = [self.canonical_id(a) for a in link.target_actors]
        self.handoffs.append(link)
        return link

    @staticmethod
    def build_occluded_split_seeds(
        parent_box: tuple[float, float, float, float],
        child_ids: list[str],
        margin: float = 0.14,
    ) -> list[tuple[str, tuple[float, float, float, float]]]:
        """Decompose a 1-to-many split into 1-to-1 Morph-compatible occluded seed boxes inside `parent_box`."""
        px, py, pw, ph = parent_box
        n = max(1, len(child_ids))
        sw = max(0.24, min(pw * 0.45, pw - margin * 2))
        sh = max(0.24, min(ph * 0.45, ph - margin * 2))
        cx, cy = px + pw * 0.5, py + ph * 0.5
        out: list[tuple[str, tuple[float, float, float, float]]] = []
        for idx, cid in enumerate(child_ids):
            ang = 2.0 * math.pi * idx / n
            jx = math.cos(ang) * max(0.0, (pw - sw) * 0.18)
            jy = math.sin(ang) * max(0.0, (ph - sh) * 0.18)
            out.append((ActorRegistry.canonical_id(cid), (cx - sw * 0.5 + jx, cy - sh * 0.5 + jy, sw, sh)))
        return out

    def compute_chains(self) -> list[ContinuityChain]:
        """Trace multi-slide continuous chains across non-decorative actors."""
        chains: dict[str, ContinuityChain] = {}
        runs = []
        ordered_slides = sorted(self.scenes.keys())
        for idx in range(len(ordered_slides) - 1):
            sa = self.scenes[ordered_slides[idx]]
            sb = self.scenes[ordered_slides[idx + 1]]
            if sb.slide_index != sa.slide_index + 1:
                continue
            shared = set(sa.actors.keys()) & set(sb.actors.keys())
            for aid in sorted(shared):
                ra, rb = sa.actors[aid], sb.actors[aid]
                if ra.is_decorative or rb.is_decorative:
                    continue
                if aid not in chains or chains[aid].slides[-1] != sa.slide_index:
                    chains[aid] = ContinuityChain(
                        chain_id=aid,
                        semantic_role=ra.semantic_role,
                        actor_ids=[aid],
                        slides=[sa.slide_index],
                    )
                    runs.append(chains[aid])
                ch = chains[aid]
                if sb.slide_index not in ch.slides:
                    ch.slides.append(sb.slide_index)
                ca, cb = ra.center(), rb.center()
                ch.total_distance_in += math.hypot(cb[0] - ca[0], cb[1] - ca[1])
        return sorted(runs, key=lambda c: (-c.length, -c.total_distance_in))
