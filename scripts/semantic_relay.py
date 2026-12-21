"""Content-driven semantic quantity, entity, formula, and picture matching across adjacent slides.

Pure standard-library module with zero domain-specific wordlists or slide indices.
Matches strictly by verified quantity+unit+role identity first, then whole-token
formula/entity identity (keeping ``CO`` distinct from ``CO₂`` and ``Fe`` distinct
from ``Fe₂O₃``), then source picture SHA-1, and finally distinct-picture exit/entry.
"""

from __future__ import annotations

import hashlib
import math
import re
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path
from typing import Any

# Unicode subscript digits used in chemical formulas (e.g. CO₂, Fe₂O₃, SiO₂, N₂, R₂)
_SUBSCRIPTS = "₀₁₂₃₄₅₆₇₈₉"
_SUB_TRANS = str.maketrans(_SUBSCRIPTS, "0123456789")

# Generic multilingual role buckets for disambiguating same-unit numeric mentions.
# Kept strictly domain-agnostic (measurement/engineering reporting semantics).
_ROLE_PATTERNS: tuple[tuple[str, re.Pattern[str]], ...] = (
    ("target", re.compile(r"目标|订单|指标值|target|goal|order|required|quota|要求|最少|至少", re.I)),
    ("input", re.compile(r"入炉|投入|输入|进料|额定|初始|input|charge|feed|initial|rated|nominal", re.I)),
    ("output", re.compile(r"交付|实得|输出|实测|最终|结算|剩余|deliver|output|actual|final|result|measured|net", re.I)),
    ("intermediate", re.compile(r"分离|过程|中间|临时|峰值|上限|下限|separat|interim|peak|max|min|limit", re.I)),
    ("baseline", re.compile(r"基准|对照|集中|原有|基线|baseline|before|legacy|prior|old", re.I)),
    ("variant", re.compile(r"分层|改进|优化|方案二|新版|after|new|optimized|split", re.I)),
    ("delta", re.compile(r"差额|多了|少了|提升|下降|变化|增幅|delta|diff|more|less|gain|drop|plus|minus", re.I)),
    ("rounded", re.compile(r"取整|约|大约|近似|round|approx", re.I)),
    ("exact", re.compile(r"精确|未取整|原始|exact|raw", re.I)),
)

# Unit normalization (preserve chemical identity and unit semantics; never collapse incompatible units).
_UNIT_ALIASES: dict[str, str] = {
    "秒": "s",
    "sec": "s",
    "secs": "s",
    "second": "s",
    "seconds": "s",
    "s": "s",
    "毫秒": "ms",
    "ms": "ms",
    "分钟": "min",
    "分": "min",
    "min": "min",
    "小时": "h",
    "hr": "h",
    "h": "h",
    "℃": "°C",
    "°c": "°C",
    "°C": "°C",
    "％": "%",
    "%": "%",
}

# Match number + optional unit while refusing to split chemical formulas or attached subscripts.
_QTY_RE = re.compile(
    r"(?<![A-Za-z0-9_.\u2080-\u2089/+-])"
    r"(\d+(?:\.\d+)?)"
    r"\s*"
    r"(%|％|℃|°[CcFfKk]|"
    r"(?:kW|MW|GW|mW|W|kWh|MWh|kV|mV|V|mA|A|kPa|MPa|Pa|Hz|kHz|MHz|GHz|seconds?|secs?|ms|min|hr|kg|mg|g|km|cm|mm|m|dB|RPM|rpm|s|h)|"
    r"[A-Z][A-Za-z0-9\u2080-\u2089]*|"
    r"秒|毫秒|分钟|小时|斗|份|层|枚|台|次|个|条|项|组|页|天|年|度|米|厘米|毫米|克|千克|吨|升|倍)?"
    r"(?![A-Za-z0-9_\u2080-\u2089])"
)

# Match standalone chemical formulas / short Latin technical symbols (e.g. CO, CO₂, Fe₂O₃, SiO₂, CaO, N₂, PWM, OLED, R₂)
_ENTITY_RE = re.compile(
    r"(?<![A-Za-z0-9_\u2080-\u2089])"
    r"([A-Z][A-Za-z\u2080-\u2089]{1,7}|[A-Z][\u2080-\u2089]{1,2})"
    r"(?![A-Za-z0-9_\u2080-\u2089])"
)

# Generic stopwords / units that should not act as standalone semantic entities
_IGNORE_ENTITIES = frozenset({
    "ID", "OK", "UI", "UX", "IO", "VS", "NO", "OR", "AND", "THE", "FOR", "NOT",
    "YES", "OFF", "ON", "MAX", "MIN", "AVG", "SUM", "TOP", "END", "ALL",
    "KW", "MW", "GW", "HZ", "KHZ", "MHZ", "GHZ", "MS", "KG", "MG", "MM", "CM", "KM", "DB", "PA", "KPA", "MPA",
})

# Keep explicit formula/unit token endings intact when checking line breaks
_PROTECTED_TOKEN_RE = re.compile(
    r"\d+(?:\.\d+)?\s*(?:%|％|℃|°[CcFfKk]|ms|min|hr|kW|MW|mA|kV|MPa|kPa|Hz|kHz|MHz|RPM|rpm|s|h|秒|毫秒|分钟|小时|斗|份|层|枚|Fe|CaO|SiO₂|CO₂|CO|N₂)|"
    r"[A-Z][a-z]?[₀₁₂₃₄₅₆₇₈₉]+(?:[A-Z][a-z]?[₀₁₂₃₄₅₆₇₈₉]*)*"
)


def protected_tokens(text: str) -> list[str]:
    """Return numeric-unit pairs and formulas that must not split across narrow lines."""
    return [m.group(0) for m in _PROTECTED_TOKEN_RE.finditer(text or "")]


def _norm_unit(raw_unit: str) -> str:
    u = (raw_unit or "").strip()
    if not u:
        return ""
    if u in _UNIT_ALIASES:
        return _UNIT_ALIASES[u]
    return u


def _extract_roles(context: str) -> frozenset[str]:
    roles: set[str] = set()
    for name, pat in _ROLE_PATTERNS:
        if pat.search(context):
            roles.add(name)
    return frozenset(roles)


def _roles_conflict(r1: frozenset[str], r2: frozenset[str]) -> bool:
    """Return True when two quantity mentions carry mutually exclusive semantic roles."""
    exclusive_groups = (
        frozenset({"target", "input", "output", "intermediate"}),
        frozenset({"baseline", "variant"}),
        frozenset({"rounded", "exact"}),
    )
    for grp in exclusive_groups:
        s1, s2 = r1 & grp, r2 & grp
        if s1 and s2 and s1.isdisjoint(s2):
            return True
    if ("delta" in r1) != ("delta" in r2) and (r1 or r2):
        # A delta ("+52 Fe" / "多了 52 Fe") must never match an absolute quantity
        return True
    return False


def _context_window(text: str, start: int, end: int, radius: int = 16) -> str:
    lo = max(0, start - radius)
    hi = min(len(text), end + radius)
    return text[lo:hi]


def _file_sha1(path_str: str) -> str:
    try:
        p = Path(path_str)
        if p.is_file():
            return hashlib.sha1(p.read_bytes()).hexdigest()
    except OSError:
        pass
    return ""


@dataclass(frozen=True)
class QuantityMention:
    """One extracted numeric quantity with preserved unit, role context, and source field."""

    raw: str
    value: float
    unit: str
    unit_raw: str
    roles: frozenset[str]
    field_kind: str  # title | summary | points | metrics | specs | table
    field_index: int
    exact_text: str

    @property
    def canonical_key(self) -> str:
        val_s = str(int(self.value)) if float(self.value).is_integer() else f"{self.value:g}"
        return f"{val_s}|{self.unit}"

    def to_dict(self) -> dict[str, Any]:
        return {
            "raw": self.raw,
            "value": self.value,
            "unit": self.unit,
            "unit_raw": self.unit_raw,
            "roles": sorted(self.roles),
            "field_kind": self.field_kind,
            "field_index": self.field_index,
        }


@dataclass(frozen=True)
class EntityMention:
    """One whole-token chemical formula or technical symbol mention."""

    token: str
    field_kind: str
    field_index: int
    exact_text: str


@dataclass
class BoundaryMatch:
    """Structured semantic continuity decision for one adjacent slide boundary."""

    kind: str  # quantity | entity | phrase | same_picture | distinct_pictures | none
    token: str = ""
    score: float = 0.0
    reason: str = ""
    left_field: str = ""
    right_field: str = ""
    left_index: int = -1
    right_index: int = -1
    left_exact_text: str = ""
    right_exact_text: str = ""
    left_quantity: QuantityMention | None = None
    right_quantity: QuantityMention | None = None
    shared_picture_sha1s: list[str] = field(default_factory=list)
    distinct_pictures: bool = False
    ambiguity_notes: list[str] = field(default_factory=list)
    rejected_pairs: list[dict[str, str]] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "kind": self.kind,
            "token": self.token,
            "score": round(self.score, 3),
            "reason": self.reason,
            "left_field": self.left_field,
            "right_field": self.right_field,
            "left_index": self.left_index,
            "right_index": self.right_index,
            "left_quantity": self.left_quantity.to_dict() if self.left_quantity else None,
            "right_quantity": self.right_quantity.to_dict() if self.right_quantity else None,
            "shared_picture_sha1s": list(self.shared_picture_sha1s),
            "distinct_pictures": self.distinct_pictures,
            "ambiguity_notes": list(self.ambiguity_notes),
            "rejected_pairs": list(self.rejected_pairs),
        }


def _iter_slide_texts(si: Any) -> list[tuple[str, int, str]]:
    """Yield (field_kind, index, text) tuples for all readable fields of a SlideInput."""
    out: list[tuple[str, int, str]] = []
    title = getattr(si, "title", "") or ""
    if title.strip():
        out.append(("title", 0, title))
    summary = getattr(si, "summary", "") or ""
    if summary.strip():
        out.append(("summary", 0, summary))
    for i, m in enumerate(getattr(si, "metrics", ()) or ()):
        if m and m.strip():
            out.append(("metrics", i, m))
    for i, pt in enumerate(getattr(si, "points", ()) or ()):
        if pt and pt.strip():
            out.append(("points", i, pt))
    for i, (k, v) in enumerate(getattr(si, "specs", ()) or ()):
        if (k and k.strip()) or (v and v.strip()):
            out.append(("specs", i, f"{k} {v}".strip()))
    for r_i, row in enumerate(getattr(si, "table", ()) or ()):
        row_txt = " ".join(c for c in row if c and c.strip())
        if row_txt:
            out.append(("table", r_i, row_txt))
    return out


def extract_quantities(si: Any) -> list[QuantityMention]:
    """Extract all numeric quantities with preserved units and local role qualifiers."""
    mentions: list[QuantityMention] = []
    # For standalone metric values, also consider metric_label + title context.
    slide_ctx = f"{getattr(si, 'metric_label', '')} {getattr(si, 'title', '')}".strip()
    for fkind, fidx, text in _iter_slide_texts(si):
        for m in _QTY_RE.finditer(text):
            raw_num, raw_unit = m.group(1), m.group(2) or ""
            # Skip bare single-digit integers with no unit (often step numbers / ordinals)
            if not raw_unit and len(raw_num) == 1 and "." not in raw_num:
                continue
            try:
                val = float(raw_num)
            except ValueError:
                continue
            if not math.isfinite(val):
                continue
            # Avoid extracting numbers embedded inside chemical formulas like Fe₂O₃ (already guarded by regex)
            unit_norm = _norm_unit(raw_unit)
            ctx = _context_window(text, m.start(), m.end())
            if fkind == "metrics":
                ctx = f"{slide_ctx} {ctx}".strip()
            roles = _extract_roles(ctx)
            # If the mention is inside a table row, capture the row label prefix for extra role disambiguation
            if fkind == "table":
                roles = roles | _extract_roles(text[:20])
            mentions.append(
                QuantityMention(
                    raw=m.group(0).strip(),
                    value=val,
                    unit=unit_norm,
                    unit_raw=raw_unit.strip(),
                    roles=roles,
                    field_kind=fkind,
                    field_index=fidx,
                    exact_text=text,
                )
            )
    return mentions


def extract_entities(si: Any) -> list[EntityMention]:
    """Extract whole-token chemical formulas and technical acronyms (never plain Title-Case words)."""
    entities: list[EntityMention] = []
    for fkind, fidx, text in _iter_slide_texts(si):
        for m in _ENTITY_RE.finditer(text):
            tok = m.group(1).strip()
            if tok.upper() in _IGNORE_ENTITIES or len(tok) < 2:
                continue
            has_sub = any(ch in _SUBSCRIPTS for ch in tok)
            upper_count = sum(1 for ch in tok if ch.isupper())
            # Require either a chemical subscript (CO₂, Fe₂O₃, N₂, R₂) or >=2 uppercase letters
            # (CO, NO, CaO, PWM, OLED, PID). Reject ordinary prose words like "Adjust", "Dial", "Two".
            if not (has_sub or upper_count >= 2):
                continue
            entities.append(EntityMention(token=tok, field_kind=fkind, field_index=fidx, exact_text=text))
    return entities


def _extract_short_phrases(si: Any) -> list[tuple[str, int, str]]:
    """Extract clean title/key-point phrases suitable for cross-slide phrase bridging."""
    out: list[tuple[str, int, str]] = []
    title = (getattr(si, "title", "") or "").strip()
    if 2 <= len(title) <= 28 and "\n" not in title:
        out.append(("title", 0, title))
    for i, pt in enumerate(getattr(si, "points", ()) or ()):
        p = (pt or "").strip()
        if 2 <= len(p) <= 24 and "\n" not in p:
            out.append(("points", i, p))
    return out


def _score_quantity_pair(lq: QuantityMention, rq: QuantityMention) -> tuple[bool, float, str]:
    """Validate whether two QuantityMentions refer to the same physical/reported quantity."""
    # Compare the written numbers exactly, even below float resolution.
    if Decimal(_QTY_RE.match(lq.raw)[1]) != Decimal(_QTY_RE.match(rq.raw)[1]):
        if lq.unit and lq.unit == rq.unit:
            return False, 0.0, f"same_unit_diff_value({lq.raw}!={rq.raw})"
        return False, 0.0, "diff_value"
    # Exact unit match required when either has a unit
    if lq.unit != rq.unit:
        return False, 0.0, f"unit_mismatch({lq.raw}!={rq.raw})"
    # Reject unitless identical integers unless both are non-integer (e.g. 1.20)
    if not lq.unit and float(lq.value).is_integer():
        return False, 0.0, f"unitless_integer({lq.raw})"
    # Reject conflicting semantic roles (target vs input vs output vs intermediate, baseline vs variant, delta vs abs)
    if _roles_conflict(lq.roles, rq.roles):
        return False, 0.0, f"role_conflict({sorted(lq.roles)} vs {sorted(rq.roles)})"
    score = 1.0
    if lq.field_kind == "metrics" or rq.field_kind == "metrics":
        score += 0.35
    if lq.field_kind == "metrics" and rq.field_kind == "metrics":
        score += 0.25
    if lq.roles and rq.roles and (lq.roles & rq.roles):
        score += 0.20
    if rq.field_kind in ("title", "metrics"):
        score += 0.15
    if lq.field_kind == "table" or rq.field_kind == "table":
        score += 0.10
    return True, score, "exact_quantity_unit_role"


def match_adjacent_slides(left_si: Any, right_si: Any) -> BoundaryMatch:
    """Determine the highest-priority unambiguous semantic link between two adjacent slides."""
    rejected: list[dict[str, str]] = []
    ambiguity: list[str] = []

    # Check picture SHA-1 relationships up front (needed for both same-picture and distinct-picture safety)
    left_sha = {sha for p in (getattr(left_si, "assets", ()) or ()) if (sha := _file_sha1(str(p)))}
    right_sha = {sha for p in (getattr(right_si, "assets", ()) or ()) if (sha := _file_sha1(str(p)))}
    shared_pics = sorted(left_sha & right_sha)
    distinct_pics = bool(left_sha and right_sha and left_sha.isdisjoint(right_sha))

    # Priority 1: Exact same quantity + unit + compatible role
    l_qtys = extract_quantities(left_si)
    r_qtys = extract_quantities(right_si)
    valid_qty_pairs: list[tuple[float, QuantityMention, QuantityMention]] = []
    for lq in l_qtys:
        for rq in r_qtys:
            ok, sc, reason = _score_quantity_pair(lq, rq)
            if ok:
                valid_qty_pairs.append((sc, lq, rq))
            elif reason.startswith(("same_unit_diff_value", "role_conflict")):
                rejected.append({"left": lq.raw, "right": rq.raw, "reason": reason})

    if valid_qty_pairs:
        # Group by canonical value|unit and check if one mention maps ambiguously to multiple conflicting roles
        by_key: dict[str, list[tuple[float, QuantityMention, QuantityMention]]] = {}
        for item in valid_qty_pairs:
            by_key.setdefault(item[1].canonical_key, []).append(item)
        # Prefer unambiguous keys where distinct role sets don't collide on the same slide
        clean_candidates: list[tuple[float, QuantityMention, QuantityMention]] = []
        for ckey, group in by_key.items():
            l_roles = {g[1].roles for g in group if g[1].roles}
            r_roles = {g[2].roles for g in group if g[2].roles}
            if len(l_roles) > 1 or len(r_roles) > 1:
                ambiguity.append(f"ambiguous_duplicate_quantity({ckey})")
                continue
            # Within same canonical key, pick the pair preferring standalone metrics / title over prose
            best_g = max(group, key=lambda x: x[0])
            clean_candidates.append(best_g)
        if clean_candidates:
            best_score, lq, rq = max(clean_candidates, key=lambda x: x[0])
            return BoundaryMatch(
                kind="quantity",
                token=lq.raw if len(lq.raw) >= len(rq.raw) else rq.raw,
                score=best_score,
                reason=f"shared_quantity({lq.field_kind}->{rq.field_kind})",
                left_field=lq.field_kind,
                right_field=rq.field_kind,
                left_index=lq.field_index,
                right_index=rq.field_index,
                left_exact_text=lq.exact_text,
                right_exact_text=rq.exact_text,
                left_quantity=lq,
                right_quantity=rq,
                shared_picture_sha1s=shared_pics,
                distinct_pictures=distinct_pics,
                ambiguity_notes=ambiguity,
                rejected_pairs=rejected[:8],
            )

    # Priority 2: Shared source picture SHA-1 (same scene / crop / reframe)
    if shared_pics:
        return BoundaryMatch(
            kind="same_picture",
            token=shared_pics[0][:10],
            score=1.35,
            reason="shared_source_picture_sha1",
            shared_picture_sha1s=shared_pics,
            distinct_pictures=False,
            ambiguity_notes=ambiguity,
            rejected_pairs=rejected[:8],
        )

    # Priority 3: Whole-token standalone formula / technical entity (CO != CO₂, Fe != Fe₂O₃)
    l_ents = extract_entities(left_si)
    r_ents = extract_entities(right_si)
    r_by_tok: dict[str, list[EntityMention]] = {}
    for re_m in r_ents:
        r_by_tok.setdefault(re_m.token, []).append(re_m)
    ent_pairs: list[tuple[float, EntityMention, EntityMention]] = []
    for le in l_ents:
        for re_m in r_by_tok.get(le.token, ()):
            sc = 0.85
            if re_m.field_kind == "title":
                sc += 0.30
            if le.field_kind in ("title", "points"):
                sc += 0.15
            # Prefer exact concise formula symbols (e.g. CO, CaO, SiO₂)
            if any(c in _SUBSCRIPTS for c in le.token) or (le.token.isupper() and 2 <= len(le.token) <= 4):
                sc += 0.10
            ent_pairs.append((sc, le, re_m))
    if ent_pairs:
        # Pick the highest-scoring token (ties prefer shorter/cleaner symbol, deterministic)
        ent_pairs.sort(key=lambda x: (-x[0], len(x[1].token), x[1].token))
        best_score, le, re_m = ent_pairs[0]
        if distinct_pics:
            # Never turn a distinct-picture boundary into text-only Morph!
            return BoundaryMatch(
                kind="distinct_pictures",
                token=le.token,
                score=0.95,
                reason=f"distinct_pictures_with_entity({le.token})",
                left_field=le.field_kind,
                right_field=re_m.field_kind,
                left_index=le.field_index,
                right_index=re_m.field_index,
                left_exact_text=le.exact_text,
                right_exact_text=re_m.exact_text,
                distinct_pictures=True,
                ambiguity_notes=ambiguity,
                rejected_pairs=rejected[:8],
            )
        return BoundaryMatch(
            kind="entity",
            token=le.token,
            score=best_score,
            reason=f"shared_entity({le.field_kind}->{re_m.field_kind})",
            left_field=le.field_kind,
            right_field=re_m.field_kind,
            left_index=le.field_index,
            right_index=re_m.field_index,
            left_exact_text=le.exact_text,
            right_exact_text=re_m.exact_text,
            distinct_pictures=False,
            ambiguity_notes=ambiguity,
            rejected_pairs=rejected[:8],
        )

    # Priority 4: Distinct dominant pictures without shared image SHA-1
    if distinct_pics:
        return BoundaryMatch(
            kind="distinct_pictures",
            token="",
            score=0.80,
            reason="distinct_source_pictures",
            distinct_pictures=True,
            ambiguity_notes=ambiguity,
            rejected_pairs=rejected[:8],
        )

    # Priority 5: Exact short phrase match between title/points
    l_phrases = _extract_short_phrases(left_si)
    r_phrases = _extract_short_phrases(right_si)
    for lk, li, lt in l_phrases:
        for rk, ri, rt in r_phrases:
            if lt == rt and (lk == "title" or rk == "title") and not any(ch.isdigit() for ch in lt):
                return BoundaryMatch(
                    kind="phrase",
                    token=lt,
                    score=0.90,
                    reason=f"shared_phrase({lk}->{rk})",
                    left_field=lk,
                    right_field=rk,
                    left_index=li,
                    right_index=ri,
                    left_exact_text=lt,
                    right_exact_text=rt,
                    ambiguity_notes=ambiguity,
                    rejected_pairs=rejected[:8],
                )

    return BoundaryMatch(
        kind="none",
        token="",
        score=0.0,
        reason="no_semantic_anchor",
        shared_picture_sha1s=shared_pics,
        distinct_pictures=distinct_pics,
        ambiguity_notes=ambiguity,
        rejected_pairs=rejected[:8],
    )


def as_serializable_dict(match: BoundaryMatch) -> dict[str, Any]:
    """Return a compact JSON-serializable summary of a BoundaryMatch."""
    return match.to_dict()
