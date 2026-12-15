# Art Direction System (`scripts/art_director.py`)

Design decisions are compiled into an `ArtDirectionPlan` **before** any slide shapes are created.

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
4. **Adaptive Pacing**: High-impact Morph transitions (`1050–1200 ms`) alternate with calm legibility beats (`STATIC_READ` / `SUBTLE_ENTRANCE`) on specification and data slides.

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
