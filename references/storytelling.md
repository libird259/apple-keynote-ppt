# Narrative Planning & Evidence Linkage (`scripts/narrative_engine.py`)

## Fact Grounding Contract (`FactLedger`)
1. Record user-provided numbers, specifications, and citations in `FactLedger.from_sources(...)` before drafting slides.
2. Run `audit_grounding(draft_texts, ledger)` to catch ungrounded metrics introduced during compression.
3. Never invent benchmark deltas, latency figures, hardware capabilities, or academic citations. Label illustrative examples explicitly as **Demo Data / 演示模拟数据**.

## Problem -> Solution -> Verification Arc (`ClaimEvidenceLink`)
`build_story_arc()` organizes middle slides around explicit causal links:
1. **Hook**: Thesis or product centerpiece.
2. **Tension (Problem)**: Concrete pain point or bottleneck.
3. **Mechanism (Solution)**: Architecture or algorithmic change that resolves the bottleneck.
4. **Proof (Verification)**: Empirical chart, measurement, or comparison with units and methodology.
5. **Close**: Memorable closing statement or next step.

## Speaker Notes
`generate_speaker_notes()` creates conversational presenter cues (including `[⏸ 翻下页停1秒 · ...]` before signature Morph beats) paired with estimated hold seconds derived from the user's presentation duration.
