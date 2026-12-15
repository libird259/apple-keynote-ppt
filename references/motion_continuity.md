# Motion Continuity Engine Reference (`apple-keynote-ppt` v2.3.0)

Build presentations where **primary visual subjects continuously move, split, merge, zoom, and hand off focus** across consecutive slides—rather than rebuilding disconnected elements per page.

---

## Content-only sequences

```python
from scripts import DeckBuilder

deck = DeckBuilder()
deck.sequence(allow_demo_assets=False, scenes=[
    {"title": "智能宠物饮水机", "artwork": "product.png"},
    {"title": "滤芯结构", "effect": "infinite_push_in"},
    {"title": "噪声测试", "artwork": None},
    {"title": "结论", "notes": "总结测试结果"},
])
deck.save("product.pptx")
```

Supply your own image or omit the image and the named effect. An unnamed step uses a 400 ms fade, retains existing slide content and transitions, and fits the full supplied picture. Images carry forward until explicitly cleared. Set a transition on the destination scene.

For sequences containing artwork or existing slides, the default rejects effects that require gallery assets before inserting any slides. Set `allow_demo_assets=False` for the same protection on text-only projects. Named presets without pictures or existing slides still work for gallery demonstrations. This option applies to `sequence()` only.

## Core Abstractions (`actor_registry.py`, `continuity_engine.py`)

| Concept | Module | Role |
|---|---|---|
| `ActorRecord` | `actor_registry.py` | Persistent cross-slide visual object (`actor_id`, semantic role, source/target slides, bounds, rotation, z-order, parent/children, motion path, continuity group) |
| `SceneNode` | `actor_registry.py` | Spatial state of one slide, hero actor assignment, and constituent actors |
| `ContinuityChain` | `actor_registry.py` | Multi-slide movement path of one persistent subject across logical slides |
| `HandoffLink` | `actor_registry.py` | Explicit visual handoff between `source_actors` and `target_actors` (`1->1`, `1->N`, `N->1`) |
| `BridgeSlideManager` | `continuity_engine.py` | Inserts optional auto-advancing intermediate slides (`advClick="0" advTm="50"`) without adding presenter clicks |
| `TransitionPlanner` | `transition_planner.py` | Pairs `ArtDirectionPlan` layouts with storyboard handoffs & `MotionIntensity` budgets |

### Honest Handling of PowerPoint Native Morph Limitations
- PowerPoint native `<p159:morph>` is **1-to-1 by `!!name` anchor** (with `p159:morph/@option` supporting `byObject`, `byWord`, `byChar`).
- **1-to-N Splits** (`radial_explode`, `hero_to_feature`) require pre-staging child anchors on Slide A **occluded underneath** (`z_seed < z_core`) the opaque foreground occluder, then radiating along non-intersecting vectors on Slide B.
- **N-to-1 Assemblies** (`magnetic_assembly`, `architecture_to_product`) converge child modules into a shared core target behind the emerging hero on Slide B.
- **Multi-Stage Handoffs & Wipes** (`foreground_wipe`, `split_gate`, continuous multi-beat zooms) use **Bridge Slides** or optional pre-rendered Blender/video clips—never misrepresented as single-slide native capabilities.

---

## Motion Intensity Presets (`MotionIntensity`)

| Preset | Intended Use | Spatial Morph | Bridge Slides | Reading Pacing |
|---|---|---|---|---|
| `minimal` | Strict academic / executive briefs, accessibility (`reduced_motion=True`) | Subtle / Fade (`fade_black` preserved) | Forbidden | Maximum static dwell |
| `balanced` | Standard business talks, engineering reviews, academic defenses | Restrained key subject continuity | Minimal / optional | Generous reading hold |
| `cinematic` | Software launches, pitch decks, product storytelling | Strong continuous subject chains | Allowed (unless locked) | Rhythmic contrast |
| `showcase` | Flagship demos & capability showcases | Full 5-stage timelines + multi-actor choreography | Allowed (unless locked) | >=70% continuity target |

When `strict_slide_count=True` or `allow_bridge_slides=False`, `BridgeSlideManager.can_insert()` returns `False` and `add_bridge_slide()` raises `InvalidParameterError`—never adding unrequested physical slides.

---

## 5-Stage Motion Timeline & OOXML Easings (`motion_timeline.py`)

```python
from scripts import MotionTimeline, TimelineAction, TimelineStage, TimingRelation, EasingCurve

tl = MotionTimeline(slide_index=2)
tl.add_action(TimelineAction(
    shape_id=hero_sp.shape_id,
    stage=TimelineStage.SUBJECT_MOTION,
    relation=TimingRelation.WITH_PREVIOUS,
    duration=650,
    easing=EasingCurve.DECELERATED_GLIDE,
))
tl.add_action(TimelineAction(
    shape_id=card_sp.shape_id,
    stage=TimelineStage.CONTENT_ENTRANCE,
    relation=TimingRelation.STAGGER,
    duration=480,
    stagger_interval=90,
    easing=EasingCurve.SUBTLE_OVERSHOOT,
))
tl.apply_to_slide(slide)
```

Supported **OOXML Easings** compile into real `<p:cTn accel="..." decel="..."/>` and 3-keyframe overshoot `<p:animScale><p:tavLst>` nodes:
- `ease_in`, `ease_out`, `ease_in_out`, `decelerated_glide`, `subtle_overshoot`, `staggered_cascade`, `momentum_continuity`, `linear`.
- Custom cubic-Bezier control points unsupported by PowerPoint Morph fall back honestly to multi-keyframe animation timelines or Bridge Slides rather than claiming native spline Morph curves.

---

## High-Level Python Continuity API (`DeckBuilder`)

```python
# 1. Single named spatial relay (any of the 36 transitions)
sa, sb, bridges = deck.transition(
    source=s1,
    target=s2,
    effect="device_to_fullscreen",
    actor="phone_screen",
    duration_ms=1100,
)

# 2. 1-to-N / N-to-1 handoff with occluded seeds or convergence
sa, sb, bridges = deck.handoff(
    source_actor="chip",
    target_actors=["wifi", "oled", "motor", "sensor"],
    effect="radial_explode",
    stagger_ms=65,
)

# 3. Continuous multi-beat sequence with single-click Bridge advancement
slides = deck.sequence(
    scenes=[
        {"title": "Hero", "actor": "hub", "effect": "hero_to_feature"},
        {"title": "Zoom", "actor": "hub", "effect": "infinite_push_in"},
        {"actor": "hub", "effect": "device_to_fullscreen", "is_bridge": True},
        {"title": "Canvas", "actor": "hub", "effect": "device_to_fullscreen"},
    ],
    mode="continuous",
    advance="single_click",
)
```

---

## 13-Metric Anti-Gaming Continuity Audit (`transition_audit.py`)

`audit_continuity(pptx_path, profile="standard" | "showcase")` computes 13 quantitative metrics while **strictly excluding**:
- Chrome/glow/decoration (`!!glow*`, `!!foot`, `!!num`, `!!eyebrow`, `!!title`, `!!bg_*`)
- Full-canvas static backdrops (`w >= 92%` & `h >= 85%` non-text/picture)
- Stationary shapes (`dx, dy, dw, dh < 0.10"`, `drot < 1°`)
- Off-canvas invisible placeholders on both adjacent slides

For `profile="showcase"`, decks are checked against: `continuity_rate >= 0.70`, `max_chain_length >= 5`, `distinct_choreography_variants >= 8`, multi-actor (`>=4`) choreography present, and `zero_collisions`.
