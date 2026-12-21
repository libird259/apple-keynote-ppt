# Art Direction System (`scripts/art_director.py`)

The director proposes a storyboard from the brief, then checks which subjects actually move when the slides are drawn. The resolved plan is available as `deck.direction_plan`.

## Build a new presentation

```python
from scripts import DeckBuilder, PresentationBrief, SlideInput

brief = PresentationBrief(
    goal="Explain the distribution", product_type="research",
    occasion="academic_defense", duration_min=0.5,
    slides_input=[
        SlideInput("Illustrative sample", content_kind="data",
                   series=[("Group A", 8), ("Group B", 12)], unit="items"),
        SlideInput("Group B", content_kind="metric",
                   metric_label="Group B", metrics=["12 items"]),
        SlideInput("What was counted?", points=["Items in each group."],
                   speaker_notes="Explain the sampling method.", must_be_static=True),
    ],
)
deck = DeckBuilder.from_brief(brief)
deck.save("live.pptx")
timed = DeckBuilder.from_brief(brief, auto_advance=True)
timed.save("timed.pptx")
print(timed.direction_plan.to_dict())
```

The example uses invented counts for illustration. Replace them with supplied values. Charts use editable PowerPoint shapes and text. Each series requires finite, nonnegative values in one unit and its own slide without pictures. A repeated number only transfers when the row label, display value and unit match. Keep labels distinct.

### Picture poses

Pass PNG or JPEG paths in `SlideInput.assets`. Reuse exactly the same path for the same subject across pages.

| content_kind | Composition |
|---|---|
| `product`, `feature` | Place the image opposite the copy. A single transparent picture can shed empty margins. |
| `assembly`, `architecture` | Supply registered transparent layers back to front. They share a camera gate in the assembly and spread apart for inspection. |
| `device`, `screen` | Show the screenshot with a bezel or give it the full canvas. Leave the screen title empty for an edge-to-edge 16∶9 screenshot. |
| `handoff` | Supply exactly two distinct pictures in outgoing, incoming order. The second appears in a near-square crop around `focus`. |
| `detail` | Crop around normalized `focus=(x,y)` with `detail_zoom` of at least 1. |

### Carrying attention across slides

Use an existing content slide to introduce the next image. For example, the first
and second slides share a product shot. The second and third share a close-up.

```python
from scripts import SlideInput

shots = [
    SlideInput("Airflow", content_kind="product", assets=["fan.png"]),
    SlideInput("Controls", content_kind="handoff", assets=["fan.png", "dial.png"]),
    SlideInput("Dial", content_kind="detail", assets=["dial.png"], detail_zoom=1.1),
]
```

The middle slide counts toward the requested length. Its close-up is cropped,
so inspect the focal point before delivery. For two views of one file, use
`detail` and vary the crop. A repeated single product, device or feature pose
can push closer over two or more slides in cinematic and showcase modes.

In those modes, a short point can move into the next headline, or a headline
can return to a list. Use one exact, unique match across the pair. Shared
images and metrics have priority. Duplicate, numeric and ambiguous matches
are skipped. If the phrase cannot fit on one line at 22 pt, the renderer
uses a dissolve and records `phrase_reflow`. Check the saved plan and
midpoint frames. A short relay title over two process steps can take center stage as `phrase_steps`. Research and reduced-motion decks skip phrase matching.

Run `python examples/directed/build_relay_demo.py` to generate both playback
editions and their plan under `build/relay_demo`. Slides 2–4 show the picture
handoff. Slides 13–16 show both text directions.

### Report motion

Use `occasion="academic_defense"` or `product_type="research"` for a live report. Include a distinct title and supporting text, specification rows or chart data on each page. The renderer measures the actual layouts before choosing a move.

- With room below the copy, the next topic can appear in the margin and grow into the next heading. The supporting material follows it into view.
- Dense rows scroll together. A chapter change or the end of a chart can move the canvas horizontally. These moves bring content in from outside the slide. Count them separately from headings visible at both endpoints.
- Review `deck.direction_plan` after rendering. The outline alone cannot predict available space. Use `must_be_static=True` on a fixed page or `reduced_motion=True` for a quiet deck.

Text and bars are native PowerPoint shapes. Some Morph transitions use copies outside the neighboring slides. Edit the visible source once, save, then drag the file onto `scripts/sync_deck.cmd` on Windows or run `python -m scripts.qa_runner deck.pptx --auto-fix --out-dir synced_out`. Open the reported copy. If no changes were applied, check the report for conflicts before using the input. Resolve ambiguous numbers, unit changes and manual edits to replicas explicitly. Check any figures repeated in ordinary prose separately. Export fresh previews and inspect the transition and the resting page.

### Timing and verification

For long reports, use `specs` for label–value pairs and `points` for paragraphs. The renderer uses two editable columns when the pairs fit. It falls back to a full-width stack for dense rows. Split a crowded page when the body remains too small for the venue.

If the time budget would remove a planned transition, `DeckBuilder.from_brief` identifies the affected slide and stops. Increase `duration_min` or lower the minimum holds. Explicit static pages remain valid.

The director respects explicit content roles and estimates reading time from text length, specifications and series length. Shared artwork can carry multiple successive moves. Use the same source and change focus or zoom to pan, push in or pull out. A hidden split-gate plate is excluded from continuity counts. A stationary subject gets a dissolve. Static pages have no entrance effect. The reduced-motion setting suppresses Morph. A timed deck writes automatic advance on every page including the first, the last and the fallback path on Morph pages.

The sum of holds and transitions matches the requested time rounded to milliseconds. Transitions use at most 35% of the plan. PowerPoint video export may round timings to frames. Check the actual recording for cues that must land on a precise frame. A live deck uses manual advance and reports the same holds as speaking guidance.

Build all three examples with `python examples/directed/build_directed.py`. On Windows with PowerPoint, add `--export` for video and slides. The optional `--redraw-screen` regenerates the original software example from editable shapes. Outputs go to `build/directed`.

## Inputs (`PresentationBrief`)
- `goal`: Primary outcome the presenter wants the audience to remember.
- `occasion`: `product_launch`, `academic_defense`, `technical_talk`, `pitch`, `competition`.
- `duration_min` & `target_slides`: Respected directly (no forced 18-slide or fixed Bento rules).
- `audience` & `complexity`: Determines cognitive pacing and information density.
- `product_type`: `hardware`, `software`, `hybrid`, `research`.
- `available_assets` & `preferred_style`: Optional theme/asset overrides.
- `reduced_motion`: Clamps all animations to calm cross-fades / static reading when `True`.

## Anti-Card-Fatigue & Rhythm Principles
1. **Visual Dominance**: Every slide designates one visual hero (product render, macro detail, giant numeral, chart, or mockup).
2. **Open-Canvas Breathing Room**: Mix open layouts (`hero_product`, `giant_typography`, `giant_metric`, `ambient_minimal`, `cinematic_split`, `technical_specification`) with structured layouts (`bento_grid`, `process_flow`) instead of boxing every bullet inside rounded rectangles.
3. **One Accent Per Slide**: Reserve primary accent gradients for the single focal takeaway on each slide.
4. **Adaptive pacing** uses longer poses for physical reveals, faster screen interactions and calm reading intervals for dense material.

## Usage
```python
from scripts import ArtDirector, PresentationBrief

plan = ArtDirector().design(
    PresentationBrief(
        goal="Launch desktop acoustic hub",
        occasion="product_launch",
        duration_min=5.0,
        target_slides=10,
        product_type="hardware",
    )
)
```

## Multi-Candidate Layout Selection & Semantic Relay

- Flexible slides (`content_kind="auto"`, not static/kinetic/PRISM/RELAY) propose 2–3 renderable candidates via `scripts/layout_candidates.py` (including `metric_callout`, `metric_compare`, `metric_strip`, native editable `table_focus`/`table_split`, single-photo options, and structured text grids).
- Hard typography/table/bounds/token-integrity constraints run purely in memory (zero shapes added to the formal canvas, zero cache mutations) before deterministic 3-slide window selection (`<= 27` combinations per window).
- Every slide records `layout_candidates`, `rendered_layout`, and `layout_selection_note` on `plan.slides[*]`.
- Cross-slide semantic matching (`scripts/semantic_relay.py`) prioritizes: (1) exact same quantity + unit + compatible role, (2) shared source image SHA-1, (3) whole-token chemical formula or technical symbol (never confusing `CO` with `CO₂` or `Fe` with `Fe₂O₃`), (4) separate outgoing/incoming picture actors for distinct dominant photos, and (5) unambiguous phrase continuity.
- `SlideInput.table` renders as a real editable native PowerPoint table (`>= 12pt`), never rasterized or cloned via text-box staging.

