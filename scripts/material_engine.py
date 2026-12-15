"""Visual component & material rendering engine for apple-keynote-ppt v2.0.0."""
from __future__ import annotations

import hashlib
import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import numpy as np
from lxml import etree
from PIL import Image, ImageDraw, ImageFilter
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from .exceptions import InvalidParameterError, MaterialNotFoundError
from .theme_engine import ThemeSpec, hex_to_rgb_tuple, normalize_hex

EMU = 914400
ASSETS_CATALOG_PATH = Path(__file__).resolve().parent.parent / "assets" / "materials" / "catalog.json"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


@dataclass(frozen=True)
class MaterialSpec:
    """Metadata contract describing a visual component's implementation, limits, and fallbacks."""

    name: str
    display_name: str
    category: str
    implementation: str
    use_cases: tuple[str, ...]
    param_ranges: dict[str, Any]
    native_editability: str
    fallback: str
    performance_impact: str


def _load_catalog() -> dict[str, MaterialSpec]:
    raw = json.loads(ASSETS_CATALOG_PATH.read_text(encoding="utf-8"))
    out: dict[str, MaterialSpec] = {}
    for item in raw["materials"]:
        spec = MaterialSpec(
            name=item["name"],
            display_name=item["display_name"],
            category=item["category"],
            implementation=item["implementation"],
            use_cases=tuple(item["use_cases"]),
            param_ranges=dict(item["param_ranges"]),
            native_editability=item["native_editability"],
            fallback=item["fallback"],
            performance_impact=item["performance_impact"],
        )
        out[spec.name] = spec
    return out


_MATERIAL_CATALOG = _load_catalog()


def list_materials() -> list[str]:
    """Return all registered material/component names."""
    return sorted(_MATERIAL_CATALOG.keys())


def get_material_spec(name: str) -> MaterialSpec:
    """Return the MaterialSpec for a component."""
    key = name.strip().lower()
    if key not in _MATERIAL_CATALOG:
        raise MaterialNotFoundError(f"Unknown material {name!r}. Available: {', '.join(list_materials())}")
    return _MATERIAL_CATALOG[key]


def rgb(hex6: str) -> RGBColor:
    """Convert a 6-digit hex color string to python-pptx RGBColor."""
    return RGBColor.from_string(normalize_hex(hex6))


def _ensure_cache_dir(cache_dir: str | Path | None) -> Path:
    base = Path(cache_dir) if cache_dir else (Path.cwd() / ".akp_cache" / "materials")
    base.mkdir(parents=True, exist_ok=True)
    return base


def _rounded_mask(w: int, h: int, r: int) -> Image.Image:
    mask = Image.new("L", (w, h), 0)
    draw = ImageDraw.Draw(mask)
    rr = max(1, min(r, min(w, h) // 2))
    draw.rounded_rectangle([0, 0, w - 1, h - 1], radius=rr, fill=255)
    return mask


def _apply_alpha_to_fill_elements(spPr: etree._Element, alpha_pct: float) -> None:
    val = str(max(0, min(100000, int(round(alpha_pct * 1000)))))
    for clr in spPr.findall(".//" + qn("a:srgbClr")):
        for existing in clr.findall(qn("a:alpha")):
            clr.remove(existing)
        etree.SubElement(clr, qn("a:alpha")).set("val", val)


def _insert_gradfill_in_rpr(rPr: etree._Element, stops: list[tuple[int, str]], angle_deg: float = 0.0) -> None:
    """Insert `<a:gradFill>` in strict ECMA-376 `CT_TextCharacterProperties` child order."""
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill"):
        for node in rPr.findall(qn(tag)):
            rPr.remove(node)

    gs_xml = "".join(
        f'<a:gs pos="{pos}"><a:srgbClr val="{normalize_hex(col)}"/></a:gs>' for pos, col in stops
    )
    ang_val = int(round((angle_deg % 360) * 60000))
    grad_el = etree.fromstring(
        f'<a:gradFill xmlns:a="{A_NS}"><a:gsLst>{gs_xml}</a:gsLst>'
        f'<a:lin ang="{ang_val}" scaled="0"/></a:gradFill>'
    )
    # In CT_TextCharacterProperties, fill properties follow `a:ln` and precede `a:effectLst`/`a:latin`.
    after_tags = {qn("a:ln")}
    before_tags = {
        qn("a:effectLst"), qn("a:effectDag"), qn("a:highlight"), qn("a:uLnTx"),
        qn("a:uLn"), qn("a:uFillTx"), qn("a:uFill"), qn("a:latin"), qn("a:ea"), qn("a:cs"),
        qn("a:sym"), qn("a:hlinkClick"), qn("a:hlinkMouseOver"), qn("a:rtl"), qn("a:extLst"),
    }
    insert_idx = 0
    for idx, child in enumerate(list(rPr)):
        if child.tag in after_tags:
            insert_idx = idx + 1
        elif child.tag in before_tags:
            insert_idx = idx
            break
    else:
        insert_idx = len(rPr)
    rPr.insert(insert_idx, grad_el)


def apply_gradient_typography(run, stops: list[str] | tuple[str, ...], angle_deg: float = 0.0) -> None:
    """Apply a multi-stop native editable OOXML text gradient to a python-pptx text run."""
    if len(stops) < 2:
        raise InvalidParameterError("Gradient typography requires at least 2 color stops.")
    rPr = run._r.get_or_add_rPr()
    n = len(stops)
    indexed = [(int(round(i * 100000 / (n - 1))), col) for i, col in enumerate(stops)]
    _insert_gradfill_in_rpr(rPr, indexed, angle_deg=angle_deg)


def apply_outer_shadow(shape, blur_pt: float = 20.0, dist_pt: float = 8.0, alpha: float = 0.35, color: str = "000000", angle_deg: float = 90.0) -> None:
    """Attach native OOXML `<a:outerShdw>` to a shape."""
    spPr = shape._element.spPr
    for node in spPr.findall(qn("a:effectLst")):
        spPr.remove(node)
    blur_emu = int(round(max(0.0, blur_pt) * 12700))
    dist_emu = int(round(max(0.0, dist_pt) * 12700))
    dir_val = int(round((angle_deg % 360) * 60000))
    alpha_val = int(round(max(0.0, min(1.0, alpha)) * 100000))
    eff = etree.fromstring(
        f'<a:effectLst xmlns:a="{A_NS}">'
        f'<a:outerShdw blurRad="{blur_emu}" dist="{dist_emu}" dir="{dir_val}" algn="ctr" rotWithShape="0">'
        f'<a:srgbClr val="{normalize_hex(color)}"><a:alpha val="{alpha_val}"/></a:srgbClr>'
        f"</a:outerShdw></a:effectLst>"
    )
    spPr.append(eff)


def crop_to_aspect(image_path: str | Path, target_w: float, target_h: float, out_dir: str | Path | None = None) -> Path:
    """Center-crop an image cleanly to match target_w/target_h aspect ratio without distortion."""
    src = Path(image_path)
    if not src.is_file():
        raise InvalidParameterError(f"Image file not found: {src}")
    if target_w <= 0 or target_h <= 0:
        raise InvalidParameterError("target_w and target_h must be positive")
    target_ratio = target_w / target_h
    with Image.open(src) as im:
        w, h = im.size
        if w <= 0 or h <= 0:
            raise InvalidParameterError(f"Invalid image dimensions for {src}")
        cur_ratio = w / h
        if abs(cur_ratio - target_ratio) / target_ratio <= 0.03:
            return src
        if cur_ratio > target_ratio:
            new_w = max(1, int(round(h * target_ratio)))
            left = (w - new_w) // 2
            box = (left, 0, left + new_w, h)
        else:
            new_h = max(1, int(round(w / target_ratio)))
            top = (h - new_h) // 2
            box = (0, top, w, top + new_h)
        cropped = im.crop(box)
        cache = _ensure_cache_dir(out_dir)
        sig = hashlib.sha1(f"{src.resolve()}|{src.stat().st_mtime_ns}|{target_w:.3f}x{target_h:.3f}".encode()).hexdigest()[:12]
        out_path = cache / f"{src.stem}_crop_{sig}.png"
        cropped.save(out_path, "PNG")
        return out_path


def apply_rounded_image_mask(pic, radius_in: float):
    """Apply crisp rounded-rectangle vector mask to an existing picture shape."""
    if radius_in < 0:
        raise InvalidParameterError("radius_in must be non-negative")
    pic.auto_shape_type = MSO_SHAPE.ROUNDED_RECTANGLE
    prstGeom = pic._element.spPr.find(qn("a:prstGeom"))
    av = prstGeom.find(qn("a:avLst"))
    if av is None:
        av = etree.SubElement(prstGeom, qn("a:avLst"))
    for gd in list(av.findall(qn("a:gd"))):
        av.remove(gd)
    min_dim = max(0.01, min(pic.width, pic.height) / EMU)
    adj_val = int(round(min(50000.0, (radius_in / min_dim) * 100000.0)))
    gd = etree.SubElement(av, qn("a:gd"))
    gd.set("name", "adj")
    gd.set("fmla", f"val {adj_val}")
    return pic


def render_mesh_gradient_png(
    out_path: str | Path,
    width_px: int = 960,
    height_px: int = 540,
    base_hex: str = "09101D",
    poles: list[tuple[float, float, str, float]] | None = None,
    noise_strength: float = 0.02,
) -> Path:
    """Synthesize a smooth multi-pole mesh gradient PNG with optional anti-banding grain."""
    if width_px < 64 or height_px < 64:
        raise InvalidParameterError("Mesh gradient dimensions must be >= 64x64")
    poles = poles or [
        (0.18, 0.22, "2997FF", 0.55),
        (0.78, 0.28, "8168FF", 0.48),
        (0.52, 0.82, "30D158", 0.25),
    ]
    base_rgb = np.array(hex_to_rgb_tuple(base_hex), dtype=np.float32)
    yy, xx = np.mgrid[0:height_px, 0:width_px].astype(np.float32)
    nx = xx / max(1, width_px - 1)
    ny = yy / max(1, height_px - 1)

    canvas = np.broadcast_to(base_rgb, (height_px, width_px, 3)).copy()
    for px, py, col_hex, strength in poles:
        col = np.array(hex_to_rgb_tuple(col_hex), dtype=np.float32)
        d2 = (nx - px) ** 2 + (ny - py) ** 2
        w = np.exp(-d2 / 0.16) * float(np.clip(strength, 0.0, 1.0))
        canvas = canvas * (1.0 - w[..., None]) + col * w[..., None]

    if noise_strength > 0:
        rng = np.random.default_rng(42)
        grain = rng.normal(0.0, 255.0 * noise_strength, size=(height_px, width_px, 1)).astype(np.float32)
        canvas = canvas + grain

    arr = np.clip(canvas, 0, 255).astype(np.uint8)
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    Image.fromarray(arr, mode="RGB").save(out, "PNG")
    return out


def render_liquid_glass_png(
    out_path: str | Path,
    width_in: float,
    height_in: float,
    radius_in: float = 0.22,
    theme: ThemeSpec | None = None,
    backdrop_image: str | Path | Image.Image | None = None,
    panel_box_norm: tuple[float, float, float, float] | None = None,
    blur_radius_px: int = 18,
    refraction_px: float = 12.0,
    dispersion_px: float = 1.6,
    tint_alpha: float = 0.18,
    dpi: int = 144,
) -> Path:
    """Render an authentic multi-layer Liquid Glass plate with refraction, dispersion, caustic rim, and soft shadow.

    Args:
        out_path: Output PNG file path.
        width_in: Target panel width in inches.
        height_in: Target panel height in inches.
        radius_in: Corner radius in inches.
        theme: Optional ThemeSpec used when synthesizing a backdrop patch if backdrop_image is omitted.
        backdrop_image: Optional full-slide or patch backdrop image for genuine background sampling & refraction.
        panel_box_norm: Normalized (x0, y0, x1, y1) region in [0, 1] on backdrop_image.
        blur_radius_px: Gaussian frost blur radius in pixels.
        refraction_px: Optical rim magnification/refraction displacement in pixels.
        dispersion_px: RGB chromatic dispersion shift along the glass bevel in pixels.
        tint_alpha: Glass body tint opacity in [0.0, 0.75].
        dpi: Render DPI (default 144 for crisp Retina-grade slides without bloat).
    """
    if width_in <= 0.1 or height_in <= 0.1:
        raise InvalidParameterError("Liquid glass dimensions must exceed 0.1 inches.")

    pw = max(64, int(round(width_in * dpi)))
    ph = max(64, int(round(height_in * dpi)))
    pad = 24  # Shadow margin around the glass body
    cw, ch = pw + pad * 2, ph + pad * 2
    r_px = max(8, int(round(radius_in * dpi)))

    # 1. Sample real backdrop patch or synthesize theme-harmonic atmospheric patch
    if backdrop_image is not None:
        if isinstance(backdrop_image, Image.Image):
            src_bg = backdrop_image.convert("RGB")
        else:
            src_bg = Image.open(backdrop_image).convert("RGB")
        bw, bh = src_bg.size
        if panel_box_norm is not None:
            x0, y0, x1, y1 = panel_box_norm
            crop_box = (
                max(0, int(x0 * bw)),
                max(0, int(y0 * bh)),
                min(bw, max(int(x0 * bw) + 4, int(x1 * bw))),
                min(bh, max(int(y0 * bh) + 4, int(y1 * bh))),
            )
            patch = src_bg.crop(crop_box).resize((pw, ph), Image.Resampling.BICUBIC)
        else:
            patch = src_bg.resize((pw, ph), Image.Resampling.BICUBIC)
    else:
        bg_hex = theme.color("bg", "09101D") if theme else "09101D"
        acc1 = theme.color("accent", "64D2FF") if theme else "64D2FF"
        acc2 = theme.color("accent_secondary", "A68CFF") if theme else "A68CFF"
        tmp_mesh = Path(out_path).with_suffix(".bg_tmp.png")
        render_mesh_gradient_png(
            tmp_mesh,
            width_px=pw,
            height_px=ph,
            base_hex=bg_hex,
            poles=[(0.15, 0.18, acc1, 0.42), (0.85, 0.82, acc2, 0.34)],
            noise_strength=0.0,
        )
        patch = Image.open(tmp_mesh).convert("RGB")
        tmp_mesh.unlink(missing_ok=True)

    # 2. Frosted optical blur
    blurred = patch.filter(ImageFilter.GaussianBlur(radius=max(2, blur_radius_px)))
    arr = np.asarray(blurred, dtype=np.float32)

    # 3. Rim radial refraction + chromatic dispersion (strongest near glass bevel)
    yy, xx = np.mgrid[0:ph, 0:pw].astype(np.float32)
    dx = (xx - pw * 0.5) / max(1.0, pw * 0.5)
    dy = (yy - ph * 0.5) / max(1.0, ph * 0.5)
    # Approximate normalized distance inside rounded rectangle
    edge_dist = np.maximum(np.abs(dx), np.abs(dy))
    rim_factor = np.clip((edge_dist - 0.55) / 0.45, 0.0, 1.0) ** 2.0

    # Sample displaced coordinates for R, G, B separately for optical dispersion
    def _sample(channel: np.ndarray, shift_scale: float) -> np.ndarray:
        sx = np.clip(xx - dx * shift_scale * rim_factor, 0, pw - 1).astype(np.int32)
        sy = np.clip(yy - dy * shift_scale * rim_factor, 0, ph - 1).astype(np.int32)
        return channel[sy, sx]

    r_ch = _sample(arr[:, :, 0], refraction_px + dispersion_px)
    g_ch = _sample(arr[:, :, 1], refraction_px)
    b_ch = _sample(arr[:, :, 2], refraction_px - dispersion_px)
    refracted = np.stack([r_ch, g_ch, b_ch], axis=-1)

    # 4. Multi-stop translucent glass body tint + directional top-left caustic lift
    is_light = theme is not None and theme.mode == "light"
    tint_rgb = np.array([255.0, 255.0, 255.0] if is_light else [235.0, 245.0, 255.0], dtype=np.float32)
    diag_light = np.clip(1.0 - (0.55 * (xx / pw) + 0.65 * (yy / ph)), 0.0, 1.0)
    caustic = (diag_light ** 2.2) * (0.16 if not is_light else 0.24)
    local_alpha = np.clip(tint_alpha + caustic + 0.06 * rim_factor, 0.08, 0.72)[..., None]

    composited = refracted * (1.0 - local_alpha) + tint_rgb * local_alpha

    # Subtle internal top specular sheen band
    sheen = np.exp(-((yy / max(1.0, ph)) / 0.14) ** 2) * (1.0 - 0.35 * (xx / max(1.0, pw)))
    composited = np.clip(composited + sheen[..., None] * 26.0, 0, 255).astype(np.uint8)

    body_img = Image.fromarray(composited, mode="RGB").convert("RGBA")
    mask = _rounded_mask(pw, ph, r_px)
    # Apply subtle inner translucency so underlying PowerPoint shapes also bleed through when composited
    alpha_scale = 0.88 if backdrop_image is None else 0.94
    body_alpha = mask.point(lambda v: int(v * alpha_scale))
    body_img.putalpha(body_alpha)

    # 5. Soft outer drop shadow + directional bevel specular stroke
    canvas = Image.new("RGBA", (cw, ch), (0, 0, 0, 0))
    shadow = Image.new("RGBA", (cw, ch), (0, 0, 0, 0))
    sdraw = ImageDraw.Draw(shadow)
    sdraw.rounded_rectangle(
        [pad, pad + 8, pad + pw - 1, pad + ph + 7],
        radius=r_px,
        fill=(0, 0, 0, 95 if not is_light else 45),
    )
    shadow = shadow.filter(ImageFilter.GaussianBlur(radius=10))
    canvas = Image.alpha_composite(canvas, shadow)
    canvas.paste(body_img, (pad, pad), body_img)

    # Specular bevel rim (brighter top-left, cool subtle bottom-right bounce)
    rim_layer = Image.new("RGBA", (cw, ch), (0, 0, 0, 0))
    rdraw = ImageDraw.Draw(rim_layer)
    rdraw.rounded_rectangle(
        [pad, pad, pad + pw - 1, pad + ph - 1],
        radius=r_px,
        outline=(255, 255, 255, 135 if not is_light else 185),
        width=2,
    )
    # Subtle chromatic secondary inner border
    rdraw.rounded_rectangle(
        [pad + 2, pad + 2, pad + pw - 3, pad + ph - 3],
        radius=max(4, r_px - 2),
        outline=(130, 212, 255, 55),
        width=1,
    )
    canvas = Image.alpha_composite(canvas, rim_layer)

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(out, "PNG")
    return out


class MaterialEngine:
    """High-level component factory creating visual layers on python-pptx slides."""

    def __init__(self, theme: ThemeSpec, cache_dir: str | Path | None = None) -> None:
        self.theme = theme
        self.cache_dir = _ensure_cache_dir(cache_dir)

    def add_atmospheric_glow(
        self,
        slide,
        cx: float,
        cy: float,
        radius: float | None = None,
        color: str | None = None,
        alpha: int | None = None,
        slot: int | None = None,
    ):
        """Add native OOXML circular `<a:path path='circle'>` radial light glow."""
        r = radius if radius is not None else self.theme.glow.default_radius
        c = normalize_hex(color or self.theme.glow.primary_color)
        a = self.theme.glow.default_alpha if alpha is None else max(1, min(100, int(alpha)))
        sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - r), Inches(cy - r), Inches(2 * r), Inches(2 * r))
        sh.line.fill.background()
        sh.shadow.inherit = False
        spPr = sh._element.spPr
        for el in spPr.findall(qn("a:solidFill")) + spPr.findall(qn("a:noFill")) + spPr.findall(qn("a:gradFill")):
            spPr.remove(el)
        grad = etree.fromstring(
            f'<a:gradFill xmlns:a="{A_NS}" rotWithShape="1"><a:gsLst>'
            f'<a:gs pos="0"><a:srgbClr val="{c}"><a:alpha val="{a * 1000}"/></a:srgbClr></a:gs>'
            f'<a:gs pos="35000"><a:srgbClr val="{c}"><a:alpha val="{int(a * 300)}"/></a:srgbClr></a:gs>'
            f'<a:gs pos="68000"><a:srgbClr val="{c}"><a:alpha val="0"/></a:srgbClr></a:gs>'
            f'<a:gs pos="100000"><a:srgbClr val="{c}"><a:alpha val="0"/></a:srgbClr></a:gs>'
            f'</a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>'
        )
        prst_idx = list(spPr).index(spPr.find(qn("a:prstGeom")))
        spPr.insert(prst_idx + 1, grad)
        idx = slot if slot is not None else (1 + sum(1 for s in slide.shapes if s.name.startswith("!!glow")))
        sh.name = f"!!glow{idx}"
        return sh

    def add_surface_card(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        material: str = "frosted_glass",
        radius: float | None = None,
        name: str | None = None,
        fill_override: tuple[str, str] | str | None = None,
        line_override: str | None = None,
        alpha: float | None = None,
        native_only: bool = False,
        backdrop_image: str | Path | Image.Image | None = None,
        slide_w: float = 13.333,
        slide_h: float = 7.5,
    ):
        """Render a surface panel using one of the registered visual materials."""
        mat = material.strip().lower()
        get_material_spec(mat)
        rad = self.theme.radius.card if radius is None else radius

        if mat == "liquid_glass" and not native_only:
            sig_src = f"{w:.3f}x{h:.3f}|r={rad:.3f}|t={self.theme.name}|{bool(backdrop_image)}"
            sig = hashlib.sha1(sig_src.encode()).hexdigest()[:12]
            png_path = self.cache_dir / f"liquid_glass_{sig}.png"
            panel_norm = (
                max(0.0, x / slide_w),
                max(0.0, y / slide_h),
                min(1.0, (x + w) / slide_w),
                min(1.0, (y + h) / slide_h),
            )
            render_liquid_glass_png(
                png_path,
                width_in=w,
                height_in=h,
                radius_in=rad,
                theme=self.theme,
                backdrop_image=backdrop_image,
                panel_box_norm=panel_norm,
            )
            pad_in = 24.0 / 144.0
            pic = slide.shapes.add_picture(
                str(png_path),
                Inches(x - pad_in),
                Inches(y - pad_in),
                Inches(w + 2 * pad_in),
                Inches(h + 2 * pad_in),
            )
            if name:
                pic.name = f"{name}::glass" if name.startswith("!!") and "::" not in name else name
            return pic

        # Native editable OOXML surface rendering
        sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        if name:
            sh.name = name
        sh.adjustments[0] = min(0.5, rad / max(0.01, min(w, h)))
        sh.text_frame.text = ""
        sh.shadow.inherit = False

        if fill_override is not None:
            fill = fill_override
        elif mat == "titanium":
            fill = ("3A3936", "1A1A1C") if self.theme.mode == "dark" else ("E5E2DC", "C9C4BA")
        elif mat == "metallic_surface":
            fill = ("2E323A", "15181E") if self.theme.mode == "dark" else ("E7EBF2", "CBD2DE")
        elif mat == "iridescent_gradient":
            fill = self.theme.gradient("brand_grad")
        elif mat == "liquid_glass":
            fill = ("2B436B", "16243D") if self.theme.mode == "dark" else ("FFFFFF", "E9F2FF")
            alpha = 52.0 if alpha is None else alpha
        else:
            fill = self.theme.gradient("card_grad")

        if isinstance(fill, tuple):
            sh.fill.gradient()
            sh.fill.gradient_angle = 135.0 if mat in ("iridescent_gradient", "metallic_surface") else 90.0
            st = sh.fill.gradient_stops
            st[0].color.rgb = rgb(fill[0])
            st[0].position = 0.0
            st[1].color.rgb = rgb(fill[1])
            st[1].position = 1.0
        else:
            sh.fill.solid()
            sh.fill.fore_color.rgb = rgb(fill)

        if alpha is not None:
            _apply_alpha_to_fill_elements(sh._element.spPr, alpha)

        line_hex = line_override or (
            self.theme.color("border_highlight") if mat in ("liquid_glass", "iridescent_gradient") else self.theme.color("border")
        )
        sh.line.color.rgb = rgb(line_hex)
        sh.line.width = Pt(1.0 if mat in ("liquid_glass", "edge_highlight") else 0.85)

        if mat in ("soft_shadow", "floating_product") or self.theme.mode == "light":
            apply_outer_shadow(sh, blur_pt=18.0, dist_pt=6.0, alpha=self.theme.shadow.opacity)
        return sh

    def add_device_mockup(
        self,
        slide,
        x: float,
        y: float,
        h: float,
        img_path: str | Path,
        device_type: str = "phone",
        tag: str | None = None,
    ) -> tuple[Any, Any, float]:
        """Create a composite device mockup (`phone`, `tablet`, `laptop`, `desktop`) with paired `::` names."""
        kind = device_type.lower().strip()
        presets = {
            "phone": (390 / 844, 0.085, 0.42, 0.34),
            "tablet": (4 / 3, 0.11, 0.24, 0.16),
            "laptop": (16 / 10, 0.12, 0.18, 0.10),
            "desktop": (16 / 9, 0.11, 0.16, 0.08),
        }
        if kind not in presets:
            raise InvalidParameterError(f"Unsupported device_type {device_type!r}; choose from {sorted(presets)}")
        aspect, bezel, r_frame, r_img = presets[kind]
        w = h * aspect
        cropped = crop_to_aspect(img_path, w, h, out_dir=self.cache_dir)

        frame_col = ("2B2B30", "121216") if self.theme.mode == "dark" else ("2E3036", "1B1C20")
        frame = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(x - bezel),
            Inches(y - bezel),
            Inches(w + bezel * 2),
            Inches(h + bezel * 2),
        )
        frame.adjustments[0] = min(0.5, r_frame / max(0.01, min(w + bezel * 2, h + bezel * 2)))
        frame.fill.gradient()
        frame.fill.gradient_angle = 90.0
        frame.fill.gradient_stops[0].color.rgb = rgb(frame_col[0])
        frame.fill.gradient_stops[1].color.rgb = rgb(frame_col[1])
        frame.line.color.rgb = rgb("6C6C75")
        frame.line.width = Pt(1.25)
        frame.shadow.inherit = False
        apply_outer_shadow(frame, blur_pt=24.0, dist_pt=10.0, alpha=0.45)

        pic = slide.shapes.add_picture(str(cropped), Inches(x), Inches(y), Inches(w), Inches(h))
        apply_rounded_image_mask(pic, r_img)

        if kind == "laptop":
            base_w = (w + bezel * 2) * 1.12
            base_x = x - bezel - (base_w - (w + bezel * 2)) * 0.5
            base = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(base_x),
                Inches(y + h + bezel * 0.85),
                Inches(base_w),
                Inches(0.14),
            )
            base.adjustments[0] = 0.4
            base.fill.solid()
            base.fill.fore_color.rgb = rgb("3A3B42")
            base.line.fill.background()
            if tag:
                base.name = f"!!{tag}::base"

        if tag:
            clean_tag = tag if tag.startswith("!!") else f"!!{tag}"
            frame.name = f"{clean_tag}::frame"
            pic.name = f"{clean_tag}::screen"
        return frame, pic, w

    def add_floating_product(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        img_path: str | Path,
        tag: str | None = None,
        with_shadow: bool = True,
    ):
        """Place a studio product render with a separate feathered elliptical contact shadow."""
        shadow_shape = None
        if with_shadow:
            sh = slide.shapes.add_shape(
                MSO_SHAPE.OVAL,
                Inches(x + w * 0.12),
                Inches(y + h - 0.18),
                Inches(w * 0.76),
                Inches(0.32),
            )
            sh.line.fill.background()
            sh.shadow.inherit = False
            spPr = sh._element.spPr
            for el in spPr.findall(qn("a:solidFill")) + spPr.findall(qn("a:noFill")):
                spPr.remove(el)
            grad = etree.fromstring(
                f'<a:gradFill xmlns:a="{A_NS}" rotWithShape="1"><a:gsLst>'
                '<a:gs pos="0"><a:srgbClr val="000000"><a:alpha val="42000"/></a:srgbClr></a:gs>'
                '<a:gs pos="70000"><a:srgbClr val="000000"><a:alpha val="0"/></a:srgbClr></a:gs>'
                '</a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>'
            )
            spPr.insert(list(spPr).index(spPr.find(qn("a:prstGeom"))) + 1, grad)
            if tag:
                clean_tag = tag if tag.startswith("!!") else f"!!{tag}"
                sh.name = f"{clean_tag}::shadow"
            shadow_shape = sh

        pic = slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), Inches(w), Inches(h))
        if tag:
            clean_tag = tag if tag.startswith("!!") else f"!!{tag}"
            pic.name = f"{clean_tag}::product"
        return pic, shadow_shape
