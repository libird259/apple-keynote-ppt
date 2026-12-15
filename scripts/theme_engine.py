"""Multi-theme engine with OS-aware CJK/Latin/Mono font fallbacks for apple-keynote-ppt."""
from __future__ import annotations

import json
import sys
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

from .exceptions import InvalidParameterError, ThemeNotFoundError

ASSETS_THEMES_DIR = Path(__file__).resolve().parent.parent / "assets" / "themes"

THEME_ALIASES: dict[str, str] = {
    "dark": "keynote_dark",
    "keynote-dark": "keynote_dark",
    "light": "keynote_light",
    "keynote-light": "keynote_light",
    "titanium": "pro_titanium",
    "pro-titanium": "pro_titanium",
    "intelligence": "intelligence_gradient",
    "intelligence-gradient": "intelligence_gradient",
    "wwdc": "wwdc_developer",
    "wwdc-developer": "wwdc_developer",
    "developer": "wwdc_developer",
    "glass": "liquid_glass",
    "liquid-glass": "liquid_glass",
    "edu": "education",
    "academic": "education",
    "cinema": "cinematic",
}


def normalize_hex(hex_color: str) -> str:
    """Validate and normalize a 6-digit hex RGB color string (without '#')."""
    cleaned = hex_color.strip().lstrip("#").upper()
    if len(cleaned) != 6 or any(c not in "0123456789ABCDEF" for c in cleaned):
        raise InvalidParameterError(f"Expected 6-digit hex RGB color, got {hex_color!r}")
    return cleaned


def hex_to_rgb_tuple(hex_color: str) -> tuple[int, int, int]:
    h = normalize_hex(hex_color)
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def relative_luminance(hex_color: str) -> float:
    """WCAG 2.1 relative luminance for sRGB hex color."""
    r, g, b = (c / 255.0 for c in hex_to_rgb_tuple(hex_color))

    def lin(v: float) -> float:
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4

    return 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b)


def wcag_contrast_ratio(fg_hex: str, bg_hex: str) -> float:
    """Return WCAG 2.1 contrast ratio in [1.0, 21.0]."""
    l1 = relative_luminance(fg_hex)
    l2 = relative_luminance(bg_hex)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


@dataclass(frozen=True)
class FontStack:
    latin_primary: str = "Segoe UI"
    latin_fallbacks: tuple[str, ...] = ("SF Pro Display", "Inter", "Helvetica Neue", "Liberation Sans", "Arial")
    cjk_bold: str = "Microsoft YaHei"
    cjk_light: str = "Microsoft YaHei Light"
    cjk_fallbacks: tuple[str, ...] = ("PingFang SC", "Noto Sans CJK SC", "Source Han Sans SC", "WenQuanYi Micro Hei", "SimHei")
    mono: str = "Consolas"
    mono_fallbacks: tuple[str, ...] = ("SF Mono", "JetBrains Mono", "DejaVu Sans Mono", "Liberation Mono")


@dataclass(frozen=True)
class TypeScale:
    eyebrow: float = 13.0
    hero_title: float = 56.0
    slide_title: float = 42.0
    section_title: float = 48.0
    card_title: float = 20.0
    body: float = 14.0
    caption: float = 11.5
    footer: float = 10.0
    giant_metric: float = 110.0


@dataclass(frozen=True)
class SpacingSpec:
    margin_x: float = 0.90
    margin_top: float = 0.72
    margin_bottom: float = 0.48
    gutter: float = 0.22
    card_padding: float = 0.24
    grid_columns: int = 12


@dataclass(frozen=True)
class RadiusSpec:
    card: float = 0.16
    pill: float = 0.28
    device: float = 0.42
    image: float = 0.14


@dataclass(frozen=True)
class ShadowSpec:
    opacity: float = 0.45
    blur_px: int = 24
    offset_y_px: int = 10


@dataclass(frozen=True)
class GlowSpec:
    primary_color: str = "2997FF"
    secondary_color: str = "8168FF"
    default_alpha: int = 28
    default_radius: float = 3.4


@dataclass(frozen=True)
class MotionStyle:
    style: str = "cinematic_precision"
    morph_duration_ms: int = 950
    hero_morph_duration_ms: int = 1150
    build_fade_ms: int = 500
    build_move_ms: int = 620
    stagger_ms: int = 95


@dataclass
class ThemeSpec:
    """Complete presentation theme specification."""

    name: str
    display_name: str
    mode: str = "dark"
    description: str = ""
    colors: dict[str, Any] = field(default_factory=dict)
    fonts: FontStack = field(default_factory=FontStack)
    type_scale: TypeScale = field(default_factory=TypeScale)
    spacing: SpacingSpec = field(default_factory=SpacingSpec)
    radius: RadiusSpec = field(default_factory=RadiusSpec)
    shadow: ShadowSpec = field(default_factory=ShadowSpec)
    glow: GlowSpec = field(default_factory=GlowSpec)
    motion: MotionStyle = field(default_factory=MotionStyle)

    def color(self, key: str, default: str = "F5F5F7") -> str:
        val = self.colors.get(key, default)
        if isinstance(val, (list, tuple)):
            return normalize_hex(str(val[0]))
        return normalize_hex(str(val))

    def gradient(self, key: str, default: tuple[str, str] = ("2997FF", "5AC8FA")) -> tuple[str, str]:
        val = self.colors.get(key, default)
        if isinstance(val, (list, tuple)) and len(val) >= 2:
            return (normalize_hex(str(val[0])), normalize_hex(str(val[1])))
        c = normalize_hex(str(val))
        return (c, c)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> ThemeSpec:
        if "name" not in data or not str(data["name"]).strip():
            raise InvalidParameterError("Theme dictionary must include a non-empty 'name'")
        fonts_raw = data.get("fonts", {})
        fonts = FontStack(
            latin_primary=fonts_raw.get("latin_primary", "Segoe UI"),
            latin_fallbacks=tuple(fonts_raw.get("latin_fallbacks", FontStack.latin_fallbacks)),
            cjk_bold=fonts_raw.get("cjk_bold", "Microsoft YaHei"),
            cjk_light=fonts_raw.get("cjk_light", "Microsoft YaHei Light"),
            cjk_fallbacks=tuple(fonts_raw.get("cjk_fallbacks", FontStack.cjk_fallbacks)),
            mono=fonts_raw.get("mono", "Consolas"),
            mono_fallbacks=tuple(fonts_raw.get("mono_fallbacks", FontStack.mono_fallbacks)),
        )
        return cls(
            name=str(data["name"]),
            display_name=str(data.get("display_name", data["name"])),
            mode=str(data.get("mode", "dark")),
            description=str(data.get("description", "")),
            colors=dict(data.get("colors", {})),
            fonts=fonts,
            type_scale=TypeScale(**data.get("type_scale", {})),
            spacing=SpacingSpec(**data.get("spacing", {})),
            radius=RadiusSpec(**data.get("radius", {})),
            shadow=ShadowSpec(**data.get("shadow", {})),
            glow=GlowSpec(**data.get("glow", {})),
            motion=MotionStyle(**data.get("motion", {})),
        )


_CUSTOM_REGISTRY: dict[str, ThemeSpec] = {}


def _load_builtin_themes() -> dict[str, ThemeSpec]:
    loaded: dict[str, ThemeSpec] = {}
    if ASSETS_THEMES_DIR.is_dir():
        for fp in sorted(ASSETS_THEMES_DIR.glob("*.json")):
            data = json.loads(fp.read_text(encoding="utf-8"))
            spec = ThemeSpec.from_dict(data)
            loaded[spec.name] = spec
    return loaded


def register_theme(spec: ThemeSpec | dict[str, Any]) -> ThemeSpec:
    """Register a custom ThemeSpec in memory for subsequent DeckBuilder lookups."""
    theme = spec if isinstance(spec, ThemeSpec) else ThemeSpec.from_dict(spec)
    _CUSTOM_REGISTRY[theme.name.lower()] = theme
    return theme


def load_theme(path: str | Path) -> ThemeSpec:
    """Load a ThemeSpec from a JSON file on disk."""
    p = Path(path)
    if not p.is_file():
        raise ThemeNotFoundError(f"Theme JSON file not found: {p}")
    data = json.loads(p.read_text(encoding="utf-8"))
    return ThemeSpec.from_dict(data)


def list_themes() -> list[str]:
    """Return sorted names of all built-in and registered custom themes."""
    names = set(_load_builtin_themes().keys()) | set(_CUSTOM_REGISTRY.keys())
    return sorted(names)


def get_theme(name_or_spec: str | Path | ThemeSpec | None = None) -> ThemeSpec:
    """Resolve a theme name, alias, JSON file path, or ThemeSpec into a ThemeSpec."""
    if name_or_spec is None:
        return get_theme("keynote_dark")
    if isinstance(name_or_spec, ThemeSpec):
        return name_or_spec
    if isinstance(name_or_spec, Path):
        return load_theme(name_or_spec)
    raw = str(name_or_spec).strip()
    if not raw:
        raise InvalidParameterError("Theme name cannot be empty")
    if raw.lower().endswith(".json") and Path(raw).is_file():
        return load_theme(raw)
    key = raw.lower().replace(" ", "_")
    key = THEME_ALIASES.get(key, key)
    if key in _CUSTOM_REGISTRY:
        return _CUSTOM_REGISTRY[key]
    builtins = _load_builtin_themes()
    if key in builtins:
        return builtins[key]
    raise ThemeNotFoundError(
        f"Unknown theme {name_or_spec!r}. Available themes: {', '.join(list_themes())}"
    )


def resolve_os_fonts(theme: ThemeSpec, platform_override: str | None = None) -> dict[str, str]:
    """Resolve safe, cross-platform Latin, CJK, and monospace fonts without bundling commercial fonts.

    Args:
        theme: Theme specification containing base fonts and fallback chains.
        platform_override: Optional 'win32', 'darwin', or 'linux' for testing/targeting a remote OS.
    """
    plat = (platform_override or sys.platform).lower()
    f = theme.fonts

    if plat.startswith("win"):
        return {
            "latin": f.latin_primary or "Segoe UI",
            "cjk_bold": f.cjk_bold or "Microsoft YaHei",
            "cjk_light": f.cjk_light or "Microsoft YaHei Light",
            "mono": f.mono or "Consolas",
            "latin_fallback": "Arial",
            "cjk_fallback": "SimHei",
        }
    if plat == "darwin":
        return {
            "latin": "SF Pro Display" if "SF Pro Display" in f.latin_fallbacks else "Helvetica Neue",
            "cjk_bold": "PingFang SC",
            "cjk_light": "PingFang SC",
            "mono": "SF Mono" if "SF Mono" in f.mono_fallbacks else "Menlo",
            "latin_fallback": "Helvetica Neue",
            "cjk_fallback": "Hiragino Sans GB",
        }
    # Linux / headless CI
    return {
        "latin": "Liberation Sans" if "Liberation Sans" in f.latin_fallbacks else "DejaVu Sans",
        "cjk_bold": "Noto Sans CJK SC" if "Noto Sans CJK SC" in f.cjk_fallbacks else "WenQuanYi Micro Hei",
        "cjk_light": "Noto Sans CJK SC" if "Noto Sans CJK SC" in f.cjk_fallbacks else "WenQuanYi Micro Hei",
        "mono": "DejaVu Sans Mono" if "DejaVu Sans Mono" in f.mono_fallbacks else "Liberation Mono",
        "latin_fallback": "DejaVu Sans",
        "cjk_fallback": "WenQuanYi Micro Hei",
    }
