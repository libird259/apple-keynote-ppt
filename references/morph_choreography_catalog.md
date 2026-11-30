# Apple Keynote Spatial Morph Choreography Catalog & Design System

Battle-tested design tokens, exact `13.333" × 7.5"` (`16:9`) coordinate math, and 7 signature Magic-Move transitions proven in competition-winning hardware/software defense decks.

---

## 1. Apple Dark & Daylight Design Tokens

### Dark Keynote Palette (Default — Best for Hardware, OLED, Silicon & Glass UI)
| Role | Hex / Gradient Tuple | Usage |
|---|---|---|
| Canvas Background | `#000000` | Pure pitch black merges seamlessly with auditorium projector borders |
| Primary Headline | `#F5F5F7` | Crisp Apple off-white (never harsh `#FFFFFF` for body copy) |
| Secondary Copy | `#8E8E93` / `#AEAEB2` | Supporting descriptions, captions, table headers |
| Hairline Divider | `#32323A` (`0.75–1.0 pt`) | Card borders, subtle grid rules |
| Standard Bento Card | `("#1F1F24", "#111114")` `90°` | Top-to-bottom subtle dark elevation gradient |
| Highlight Hero Card | `("#242233", "#111117")` + `#7465FF` border | Central MCU, primary architecture hub, featured Bento tile |
| Success / Verified Card | `("#112418", "#0A150E")` + `#245A34` border | Physical verification & test pass callouts |
| Accent Gradients | Blue `("2997FF","5AC8FA")` · Brand `("8168FF","2AC9FF")` · Pink `("FF6EC7","7B61FF")` · Warm `("FF9F0A","FF375F")` · Green `("30D158","64D2FF")` | Reserve 1 primary accent family per slide for semantic clarity! |

### Typography Scale (`13.333" × 7.5"`)
- **Eyebrow (`!!eyebrow`)**: `12–13 pt` Bold ALL-CAPS Latin, `char_sp = 240` (`+2.4 pt`), gradient fill, `y = 0.72"`.
- **Slide Title (`!!title`)**: `40–46 pt` Bold (`38 pt` on dense Bento slide, `52–62 pt` on split/manifesto slides), `y = 1.08"`, short declarative sentence ending with `。` (`整机架构，一目了然。`).
- **Hero Metric Numerals**: `84–210 pt` Bold gradient numerals paired with `24–62 pt` unit suffix (`15%`, `2 s`, `35 ms`).
- **Card Title / Body**: `18–21 pt` Bold title + `12.5–14 pt` `#8E8E93` body (`line_spacing = 1.25`).
- **Footer (`!!foot` / `!!num`)**: `10 pt` `#8E8E93` at `y = 7.02"`, left margin `0.90"`, right margin `0.90"`.

---

## 2. The 7 Signature Spatial Morph Archetypes

### Archetype 1: Occluded Silicon Seed → Radial Architecture Explode
- **Slide `N` (Manifesto)**: Place 3 bold centered statements (`y = 1.38..3.46"`). At the bottom edge (`y = 6.05"`), let a high-res chip/product photo (`!!hero_hw`) peek halfway into frame. **Before** adding `!!hero_hw` (so they sit *underneath* it in Z-order!), place 6 small cards (`!!mod_1..6`, `1.4" × 0.52"`) strictly inside the opaque center of `!!hero_hw` (`x = 5.96"`, `y = 6.72"`).
- **Slide `N+1` (System Overview, `dur = 1150 ms`)**: Move `!!hero_hw` to center (`x = 5.32", y = 3.22"`), expand `!!core_box` around it, and fan `!!mod_1..3` to the left Input column (`x = 0.90"`) and `!!mod_4..6` to the right Output column (`x = 9.33"`).

### Archetype 2: Architecture Columns → `3×2` Pinout Grid + Off-Canvas 6th Card
- **Slide `N` Setup**: Stage any extra card needed for the next grid off-canvas right (`x = 13.8", y = 4.5"`, `name = "!!mod_6"`).
- **Slide `N+1` (`dur = 1050 ms`)**: Arrange all 6 `!!mod_1..6` cards into a clean `3×2` grid (`x0 = 0.90", y0 = 2.35", w = 3.70", h = 1.95", gap_x = 0.17", gap_y = 0.20"`). Assign grid slots nearest to each card's previous column position to minimize path crossing.

### Archetype 3: Linear State Row → Non-Crossing Orbital Loop + Core Bloom
- **Slide `N` (State Machine)**: Place 5 horizontal state pills (`!!pill1..5`) in a row (`y = 3.0"`). Behind the opaque middle card `!!pill3`, pre-seed a small `0.5" × 0.5"` oval (`!!loop_core`).
- **Slide `N+1` (Non-Blocking Scheduler, `dur = 1150 ms`)**: Expand `!!loop_core` at `(cx = 6.666", cy = 4.55", d = 2.3")` and map pills clockwise without crossing paths:
  - `!!pill1` (far left) → Top-Left `(2.0", 3.2")`
  - `!!pill2` (mid-left) → Bottom-Left `(2.0", 5.3")`
  - `!!pill3` (center) → Bottom-Center `(5.36", 6.08")`
  - `!!pill4` (mid-right) → Bottom-Right `(8.73", 5.3")`
  - `!!pill5` (far right) → Top-Right `(8.73", 3.2")`

### Archetype 4: Concentric Wake Ripple + Deck-Peel Dual Phones
- **Slide `N` (Wake / Onboarding)**: On the right half (`x = 8.35", y = 0.62", h = 5.85"`), place foreground phone `phone(..., tag="p_wake")`. **Underneath** it (strictly inside its opaque screen rectangle: `x = 8.50", y = 0.96", h = 5.12"`), hide the main dashboard phone `phone(..., tag="p_main")`. Place a crisp oval outline `!!wake_ring` (`d = 1.04"`) centered over the interactive button.
- **Slide `N+1` (Active Console, `dur = 1150 ms`)**: Expand `!!wake_ring` `7×` (`d = 7.2"`, faint `#2E1E42` line) into an ambient halo; recede `p_wake` leftward (`x = 6.85", y = 1.28", h = 5.05"`) while `p_main` peels out to foreground right (`x = 9.70", y = 0.58", h = 5.88"`).

### Archetype 5: Counter-Gliding Off-Canvas Hero + Tilted Leveling
- **Slide `N` Setup**: Place `!!display_hero` off-canvas left (`x = -6.4", y = 3.2", rotation = -5.0°`) and 3 detail cards `!!detail_0..2` staggered off-canvas right (`x = 13.9 + k*0.4"`).
- **Slide `N+1` (`dur = 1050 ms`)**: Glide `!!display_hero` to `x = 0.85", y = 2.72", rotation = 0.0°` while `!!detail_0..2` land cleanly at `x = 6.92"`. The subtle `-5° → 0°` rotation leveling gives unmistakable physical inertia!

### Archetype 6: `2×2` Module Cards → Signature Apple Bento Grid (`AT A GLANCE`)
- **Slide `N` (Code / Module Structure)**: Present 4 module cards (`!!bento_a, !!bento_b, !!bento_d, !!bento_e`) in a balanced `2×2` grid (`w = 5.68", h = 1.70"`), while pre-staging the tall right phone column (`!!bento_c`, `!!bento_phone_f/p` at `x = 13.9"`), chip image (`!!bento_chip` at `x = -3.2"`), OLED badge (`!!bento_oled` at `y = 8.1"`), and bottom summary pill (`!!bento_strip` at `y = 8.1"`).
- **Slide `N+1` (Apple Bento Panorama, `dur = 1150 ms`)**: Snap all pieces simultaneously into an asymmetric zero-gap (`gap = 0.16"`) 6-piece Bento mosaic spanning `x = 0.90..12.43", y = 1.75..6.86"`:
  - Row 1 Left (`!!bento_a`): `w = 4.85", h = 2.185"` (Core Architecture + `!!bento_chip`)
  - Row 1 Mid (`!!bento_b`): `w = 3.46", h = 2.185"` (Key Metrics + 3 mini progress bars)
  - Row 2 Left (`!!bento_d`): `w = 3.15", h = 2.185"` (Giant `62 pt` Accent Metric)
  - Row 2 Mid (`!!bento_e`): `w = 5.16", h = 2.185"` (Display / Output + `!!bento_oled`)
  - Full-Height Right Column (`!!bento_c`): `x = 9.53", w = 2.90", h = 4.53"` (Vertical Mobile UI showcase)
  - Bottom Full-Width Strip (`!!bento_strip`): `x = 0.90", y = 6.42", w = 11.53", h = 0.44"` (5-point verification summary)

### Archetype 7: Showstopper Hyper-Stunts (Use Sparingly — Max 1 Opener!)
- **Hollow Cutout Portal Fly-Through**: Full-bleed `13.333" × 7.5"` PNG mask with transparent center logo (`!!hollow_portal`) scales `1.0× → 14.0×` (`left = (SW - 14*SW)/2`, `top = (SH - 14*SH)/2`) so the camera flies straight through the logo cutout into Slide 2!
- **10-Slice Accordion Shatter**: Slice a hero render into 10 vertical strips (`!!slice_0..9`), each given `+0.012"` width overlap (`w = SW/10 + 0.012"`) so PowerPoint subpixel anti-aliasing shows zero vertical seams before shattering apart on the next slide.

---

## 3. Presenter Synchronization Rules
- Every high-impact Morph slide (`1050–1200 ms`) MUST include a speaker-note cue on the **preceding** slide: `【⏸ 翻下页停1秒 · 动作简述】`.
- Never require extra clicks inside a slide during fast 3–5 minute defenses: `add_builds()` uses `nodeType="afterEffect"` on the first element and `withEffect` + millisecond delays on subsequent groups so each slide plays its entire Morph + text micro-glide automatically in `1.5–1.9s` total.
