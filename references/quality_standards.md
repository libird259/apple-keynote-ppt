# Three-Tier Quality Standards (`scripts/qa_runner.py`)

Run the structural tier first. Supply matching exports for the remaining tiers.
```bash
python -m scripts.qa_runner deck.pptx --out-dir structure
python -m scripts.qa_runner deck.pptx --png-dir slides --mp4 film.mp4 --out-dir qa_out --continuity-profile standard
```

## Interpreting the saved report

- `qa_coverage.composition_mode` records origin. Updating motion preferences
  preserves the tag. Unrecognized or conflicting tags yield `unknown`.
- `layout_evidence` compares the current slide content XML with a hash stored
  at render time. The score counts distinct render paths divided by page count.
  A changed or missing page suppresses the aggregate score. This check excludes
  timing, notes, slide order, theme files and linked media bytes. It cannot
  authenticate authorship or detect every visual change.
- `rendered_mp4_video` means decoding succeeded. For a fully timed deck,
  `duration_consistent` compares the schedule and actual runtime with a
  tolerance of 3.5%, two frames or 350 ms, whichever is largest.
- With PNGs, `video_alignment` compares up to three decoded frames from each
  predicted static hold against that page's PNG. It reports the best candidate
  and relative error. Movies and bridges need separate transition evidence.
  Audio cues, variable presenter pacing and long builds can move the hold.
  A timing or picture mismatch blocks full verification even with the review
  flag. Re-export the right pair or check the timing model. A matching pair
  alone cannot establish that both exports came from the current PPTX.
- `midpoint_foreground_fraction` estimates how much of a sampled frame differs
  from its corner colors. Use it to locate sparse transitions on plain stages.
  Photography and gradients can confound the estimate.

## Tier 1 — Structure & OOXML (`audit_structure.py`)
- **Deterministic**: ZIP/XML well-formedness, embedded image decode (`PIL.Image.verify()`), duplicate `!!` names, duplicate `<p:transition>` / `<p:timing>` nodes, dangling `<p:spTgt spid>` targets, namespace-accurate `<p159:morph>` presence, image aspect-ratio distortion, composite-aware trajectory crossings (`::` & spatially nested legacy pairs), differing `!!title` ghosting risk.
- **Heuristic**: Rotated OBB & `<p:grpSp>` edge-straddling (with explicit `ExemptionPolicy` for glows/full-bleeds/occluded seeds), textbox overflow, unintended foreground overlap.

## Tier 2 — Static Visual (`audit_visual.py`)
- Supply one decodable PNG per slide with sequential numeric suffixes beginning at 1. Omission skips the tier. Missing, duplicate or unreadable exports fail the audit. Counts and names alone cannot prove that a render belongs to the current revision. Re-export after edits.
- **Deterministic**: WCAG 2.1 contrast ratio against sampled rendered perimeter pixels (`>= 4.5:1` normal, `>= 3.0:1` >= 18pt), minimum font size (`>= 9.5pt` body).
- **Heuristic**: CJK orphan trailing character, edge clipping, visual density / near-blank slides, column alignment jitter.
- Generates labeled `contact_sheet_*.png` and cropped inspection images.

## Tier 3 — Dynamic Video (`audit_motion.py`)
- Analyzes rendered MP4 (via PyAV / FFmpeg) and extracts `t00`, `t25`, `t50`, `t75`, `t100`, `t_text` strips per transition.
- **Deterministic / Hybrid**: Unexpected black frames outside declared `fade_black`, title ghosting (`!!title` mismatch + mid-transition ROI delta), transition duration bounds.
- **Heuristic / Visual Review**: Morph mid-transition motion continuity vs hard cut, post-transition jump spikes, transition review strips (`certainty="needs_visual_review"`).

## Bounded Auto-Fix
`--auto-fix` writes repaired decks to `<stem>_fixed_r<N>.pptx` (never modifying the input `.pptx`) for up to `max_fix_rounds=3`, outputting `qa_report.json` and `qa_report.md`.
