"""Apple-style narrative planning, copy distillation, and fact-grounding engine."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from enum import Enum
from typing import Any

from .exceptions import FactGroundingError, InvalidParameterError


class CopyMode(str, Enum):
    """Three domain-tuned copywriting registers."""

    PRODUCT_LAUNCH = "product_launch"
    ACADEMIC_DEFENSE = "academic_defense"
    TECHNICAL_PRESENTATION = "technical_presentation"


@dataclass(frozen=True)
class MetricFact:
    """Verified numeric claim extracted from or supplied by user material."""

    value: str
    unit: str
    label: str
    source_text: str
    is_demo_data: bool = False


@dataclass
class FactLedger:
    """Grounded inventory of user-supplied capabilities, metrics, and citations."""

    facts: list[str] = field(default_factory=list)
    metrics: list[MetricFact] = field(default_factory=list)
    citations: list[str] = field(default_factory=list)
    demo_mode: bool = False

    @classmethod
    def from_sources(cls, texts: list[str], citations: list[str] | None = None, demo_mode: bool = False) -> FactLedger:
        ledger = cls(facts=[t.strip() for t in texts if t.strip()], citations=list(citations or []), demo_mode=demo_mode)
        for t in ledger.facts:
            ledger.metrics.extend(extract_key_metrics(t, is_demo_data=demo_mode))
        return ledger

    def known_numeric_tokens(self) -> set[str]:
        tokens: set[str] = set()
        for src in self.facts + [m.value for m in self.metrics]:
            for num in re.findall(r"\d+(?:\.\d+)?", src):
                tokens.add(num)
        return tokens


@dataclass(frozen=True)
class ClaimEvidenceLink:
    """Explicit logical triad connecting Problem -> Mechanism/Solution -> Verification."""

    problem: str
    solution: str
    evidence: str
    citation: str = ""


_METRIC_RE = re.compile(
    r"(?P<val>\d+(?:\.\d+)?)\s*(?P<unit>%|ms|s|Hz|kHz|MHz|GHz|dB|dBA|W|mW|V|mA|mm|cm|m|fps|px|K|°C|℃|RPM|x|倍|秒|毫秒|分钟|小时|页|个|项)?",
    re.IGNORECASE,
)

_FILLER_PREFIXES_ZH = (
    "本系统支持通过",
    "本系统支持",
    "该系统能够",
    "该产品支持",
    "我们可以看到",
    "众所周知",
    "为了解决上述问题，",
    "通过本方案可以实现",
    "系统采用",
)

_FILLER_PREFIXES_EN = (
    "this system supports ",
    "our solution enables ",
    "the platform allows users to ",
    "we propose a method to ",
    "it is designed to ",
)

_EMPTY_HYPE_WORDS = (
    "颠覆性",
    "全球首创",
    "遥遥领先",
    "划时代",
    "史无前例",
    "revolutionary",
    "game-changing",
    "world-first",
    "unprecedented",
    "disruptive",
)


def _is_cjk(text: str) -> bool:
    return any("\u4e00" <= ch <= "\u9fff" for ch in text)


def extract_key_metrics(text: str, is_demo_data: bool = False) -> list[MetricFact]:
    """Extract numeric quantities and their surrounding context from source text."""
    results: list[MetricFact] = []
    for m in _METRIC_RE.finditer(text or ""):
        val = m.group("val")
        unit = (m.group("unit") or "").strip()
        if not unit and "." not in val and len(val) == 4 and val.startswith(("19", "20")):
            # Likely a calendar year, skip unless paired with unit
            continue
        start = max(0, m.start() - 16)
        end = min(len(text), m.end() + 16)
        ctx = text[start:end].strip()
        results.append(MetricFact(value=val, unit=unit, label=ctx, source_text=text, is_demo_data=is_demo_data))
    return results


def strip_empty_hype(text: str) -> str:
    """Remove hollow marketing superlatives not backed by facts."""
    out = text
    for w in _EMPTY_HYPE_WORDS:
        out = re.sub(re.escape(w), "", out, flags=re.IGNORECASE)
    return re.sub(r"\s{2,}", " ", out).strip(" ，,、。")


def distill_headline(source_text: str, mode: CopyMode | str = CopyMode.PRODUCT_LAUNCH, max_chars: int = 28) -> str:
    """Distill raw user prose into a crisp, mode-appropriate slide headline without fabricating claims."""
    m = mode if isinstance(mode, CopyMode) else CopyMode(str(mode).lower().strip())
    clean = strip_empty_hype((source_text or "").strip().splitlines()[0] if source_text else "")
    if not clean:
        raise InvalidParameterError("source_text cannot be empty when distilling headline")

    cjk = _is_cjk(clean)
    if cjk:
        for pref in _FILLER_PREFIXES_ZH:
            if clean.startswith(pref):
                clean = clean[len(pref) :].strip()
                break
        clean = clean.rstrip("。；;！!")
        if m == CopyMode.PRODUCT_LAUNCH:
            # Crisp subject-action phrasing, concise cadence
            clean = re.sub(r"^(实现|进行|完成)\s*", "", clean)
            if len(clean) > max_chars:
                clean = clean[: max_chars - 1].rstrip("，,、 ") + "。"
            elif not clean.endswith(("。", "？", "！")):
                clean = clean + "。"
            return clean
        if m == CopyMode.ACADEMIC_DEFENSE:
            if not clean.startswith(("基于", "面向", "针对", "通过", "实验", "系统")) and "实现" not in clean and len(clean) < 16:
                clean = f"实现{clean}"
            return clean[:max_chars]
        # TECHNICAL_PRESENTATION
        return clean[:max_chars]

    # English distillation
    low = clean.lower()
    for pref in _FILLER_PREFIXES_EN:
        if low.startswith(pref):
            clean = clean[len(pref) :].strip()
            break
    clean = clean[:1].upper() + clean[1:] if clean else clean
    words = clean.rstrip(".").split()
    max_words = 7 if m == CopyMode.PRODUCT_LAUNCH else 10
    if len(words) > max_words:
        words = words[:max_words]
    res = " ".join(words)
    if m == CopyMode.PRODUCT_LAUNCH and not res.endswith((".", "!", "?")):
        res += "."
    return res


def compress_bullets(items: list[str], max_items: int = 4, max_chars_per_item: int = 52) -> list[str]:
    """Compress verbose bullet points to scannable single-line statements."""
    compressed: list[str] = []
    for raw in items[:max_items]:
        txt = strip_empty_hype(re.sub(r"\s+", " ", raw).strip("•-* \t"))
        if len(txt) > max_chars_per_item:
            txt = txt[: max_chars_per_item - 1].rstrip(" ,，;；") + "…"
        if txt:
            compressed.append(txt)
    return compressed


def build_story_arc(
    topic: str,
    claims: list[ClaimEvidenceLink],
    mode: CopyMode | str = CopyMode.TECHNICAL_PRESENTATION,
    target_slides: int = 8,
) -> list[dict[str, Any]]:
    """Build a logical slide-by-slide narrative arc tailored to user slide count and copy mode."""
    if target_slides < 3:
        raise InvalidParameterError("target_slides must be >= 3")
    m = mode if isinstance(mode, CopyMode) else CopyMode(str(mode).lower().strip())
    arc: list[dict[str, Any]] = [
        {"act": "hook", "role": "hero_product" if m == CopyMode.PRODUCT_LAUNCH else "giant_typography", "headline": topic, "focus": "Core Thesis"}
    ]
    middle_budget = target_slides - 2
    stages = ["problem", "solution", "evidence"]
    for idx in range(middle_budget):
        if claims:
            c = claims[idx % len(claims)]
            stage = stages[idx % 3]
            if stage == "problem":
                arc.append({"act": "tension", "role": "cinematic_split", "headline": distill_headline(c.problem, m), "body": c.problem})
            elif stage == "solution":
                arc.append({"act": "architecture", "role": "process_flow", "headline": distill_headline(c.solution, m), "body": c.solution})
            else:
                arc.append({"act": "proof", "role": "data_visualization", "headline": distill_headline(c.evidence, m), "body": c.evidence, "citation": c.citation})
        else:
            arc.append({"act": "body", "role": "feature_spotlight", "headline": f"{topic} — Point {idx + 1}", "body": ""})
    arc.append({"act": "close", "role": "closing_statement", "headline": topic, "focus": "Closing Summary"})
    return arc


def generate_speaker_notes(
    headline: str,
    key_points: list[str],
    mode: CopyMode | str = CopyMode.TECHNICAL_PRESENTATION,
    morph_cue: str | None = None,
    hold_sec: float = 25.0,
) -> str:
    """Create concise, natural speaker notes with optional Morph presenter pause cue."""
    m = mode if isinstance(mode, CopyMode) else CopyMode(str(mode).lower().strip())
    parts: list[str] = []
    if morph_cue:
        parts.append(morph_cue)
    if m == CopyMode.PRODUCT_LAUNCH:
        parts.append(f"【开场切入】{headline}")
    elif m == CopyMode.ACADEMIC_DEFENSE:
        parts.append(f"【本页论点】{headline}")
    else:
        parts.append(f"【核心要点】{headline}")
    if key_points:
        parts.append("展开说明：" + "；".join(key_points[:3]))
    parts.append(f"建议停留：约 {int(round(hold_sec))} 秒")
    return "\n".join(parts)


def audit_grounding(
    draft_texts: list[str],
    ledger: FactLedger,
    strict: bool = False,
    ignored_numbers: set[str] | None = None,
) -> list[str]:
    """Verify draft copy introduces no ungrounded numbers beyond slide indices or FactLedger facts."""
    known = ledger.known_numeric_tokens()
    ignored = set(ignored_numbers or set()) | {str(i) for i in range(1, 31)}
    ungrounded: list[str] = []
    for txt in draft_texts:
        for num in re.findall(r"\d+(?:\.\d+)?", txt or ""):
            if num not in known and num not in ignored:
                ungrounded.append(f"Ungrounded numeric value {num!r} in text: {txt[:80]!r}")
    if strict and ungrounded:
        raise FactGroundingError("; ".join(ungrounded))
    return ungrounded
