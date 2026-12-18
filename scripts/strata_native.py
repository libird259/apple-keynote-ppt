"""Native PowerPoint 3D OOXML, GLB thin-slab, and verified video-bridge builders for STRATA KINETIC."""
from __future__ import annotations

import json
import struct
import tempfile
from io import BytesIO
from pathlib import Path
from typing import Any
from zipfile import ZipFile

from lxml import etree
from PIL import Image
from pptx.oxml.ns import qn
from pptx.util import Inches

from .deck_builder import DeckBuilder
from .exceptions import InvalidParameterError
from .morph_engine import A_NS, AKP_DECK_NS, mark_cut_intent, set_morph
from .powerpoint_com import is_powerpoint_available
from .product_stage import insert_studio_clip
from .strata_stage import SpatialStage, _prebleed_tile

STRATA_META_EXT_URI = "{C7A91F32-5D4B-4E18-9A63-11B8E4C02F91}"

PT_EMU = 12700
ANGLE_UNIT = 60000


def write_strata_meta(
    prs,
    *,
    render_mode: str,
    choreography: str = "spatial_explode",
    fallback_reason: str = "",
) -> None:
    """Persist explicit STRATA render-mode metadata into `<p:presentation><p:extLst>`."""
    root = prs._element
    ext_lst = root.find(qn("p:extLst"))
    if ext_lst is None:
        ext_lst = etree.SubElement(root, qn("p:extLst"))
    for ext in list(ext_lst.findall(qn("p:ext"))):
        if ext.get("uri") == STRATA_META_EXT_URI:
            ext_lst.remove(ext)
    ext = etree.SubElement(ext_lst, qn("p:ext"))
    ext.set("uri", STRATA_META_EXT_URI)
    meta = etree.SubElement(ext, f"{{{AKP_DECK_NS}}}strataMeta")
    meta.set("renderMode", str(render_mode))
    meta.set("choreography", str(choreography))
    if fallback_reason:
        meta.set("fallbackReason", str(fallback_reason))


def read_strata_meta(prs) -> dict[str, str]:
    """Read STRATA render-mode metadata from `<p:presentation><p:extLst>`."""
    root = prs._element
    ext_lst = root.find(qn("p:extLst"))
    if ext_lst is None:
        return {"render_mode": "unknown", "choreography": "unknown", "fallback_reason": ""}
    for ext in ext_lst.findall(qn("p:ext")):
        if ext.get("uri") == STRATA_META_EXT_URI:
            meta = ext.find(f"{{{AKP_DECK_NS}}}strataMeta")
            if meta is not None:
                return {
                    "render_mode": meta.get("renderMode", "unknown"),
                    "choreography": meta.get("choreography", "unknown"),
                    "fallback_reason": meta.get("fallbackReason", ""),
                }
    return {"render_mode": "unknown", "choreography": "unknown", "fallback_reason": ""}


def inject_scene3d(
    shape,
    *,
    yaw_deg: float = 0.0,
    pitch_deg: float = 0.0,
    roll_deg: float = 0.0,
    fov_deg: float = 45.0,
    camera_prst: str = "perspectiveFront",
    light_rig: str = "flat",
    light_dir: str = "b",
    material: str = "flat",
) -> None:
    """Inject canonical ECMA-376 <a:scene3d> + <a:sp3d> (z=0 omitted to avoid Morph crossfade)."""
    sp_pr = shape._element.spPr
    for tag in ("a:scene3d", "a:sp3d"):
        old = sp_pr.find(qn(tag))
        if old is not None:
            sp_pr.remove(old)

    lon = round(((-yaw_deg) % 360.0) * ANGLE_UNIT)
    lat = round((pitch_deg % 360.0) * ANGLE_UNIT)
    rev = round((roll_deg % 360.0) * ANGLE_UNIT)
    fov = round(fov_deg * ANGLE_UNIT)

    scene3d = etree.Element(f"{{{A_NS}}}scene3d")
    cam = etree.SubElement(scene3d, f"{{{A_NS}}}camera", prst=camera_prst, fov=str(fov))
    etree.SubElement(cam, f"{{{A_NS}}}rot", lat=str(lat), lon=str(lon), rev=str(rev))
    etree.SubElement(scene3d, f"{{{A_NS}}}lightRig", rig=light_rig, dir=light_dir)
    sp3d = etree.Element(f"{{{A_NS}}}sp3d", prstMaterial=material)

    ext_lst = sp_pr.find(qn("a:extLst"))
    if ext_lst is not None:
        idx = list(sp_pr).index(ext_lst)
        sp_pr.insert(idx, scene3d)
        sp_pr.insert(idx + 1, sp3d)
    else:
        sp_pr.append(scene3d)
        sp_pr.append(sp3d)


def _pad4(data: bytes, pad_byte: bytes = b"\x00") -> bytes:
    rem = len(data) % 4
    return data if rem == 0 else data + pad_byte * (4 - rem)


def build_panel_glb(png_path: Path, out_glb: Path, *, unlit: bool = True, thickness: float = 0.016) -> Path:
    """Build a lightweight 16:9 thin-slab glTF 2.0 (.glb) model with embedded PNG texture."""
    png_bytes = Path(png_path).read_bytes()
    hx, hy, hz = 0.8, 0.45, float(thickness) * 0.5

    f_pos = [(-hx, +hy, +hz), (-hx, -hy, +hz), (+hx, -hy, +hz), (+hx, +hy, +hz)]
    f_nrm = [(0.0, 0.0, 1.0)] * 4
    f_uv = [(0.0, 0.0), (0.0, 1.0), (1.0, 1.0), (1.0, 0.0)]
    f_idx = [0, 1, 2, 0, 2, 3]

    sides = [
        ([(hx, hy, -hz), (hx, -hy, -hz), (-hx, -hy, -hz), (-hx, hy, -hz)], (0.0, 0.0, -1.0)),
        ([(-hx, hy, -hz), (-hx, hy, hz), (hx, hy, hz), (hx, hy, -hz)], (0.0, 1.0, 0.0)),
        ([(-hx, -hy, hz), (-hx, -hy, -hz), (hx, -hy, -hz), (hx, -hy, hz)], (0.0, -1.0, 0.0)),
        ([(-hx, hy, -hz), (-hx, -hy, -hz), (-hx, -hy, hz), (-hx, hy, hz)], (-1.0, 0.0, 0.0)),
        ([(hx, hy, hz), (hx, -hy, hz), (hx, -hy, -hz), (hx, hy, -hz)], (1.0, 0.0, 0.0)),
    ]
    c_pos: list[tuple[float, float, float]] = []
    c_nrm: list[tuple[float, float, float]] = []
    c_idx: list[int] = []
    for verts, nrm in sides:
        base = len(c_pos)
        c_pos.extend(verts)
        c_nrm.extend([nrm] * 4)
        c_idx.extend([base, base + 1, base + 2, base, base + 2, base + 3])

    def _v3(vs):
        return b"".join(struct.pack("<3f", *v) for v in vs)

    def _v2(vs):
        return b"".join(struct.pack("<2f", *v) for v in vs)

    def _u16(xs):
        return b"".join(struct.pack("<H", x) for x in xs)

    chunks = [
        ("f_pos", _v3(f_pos), 34962),
        ("f_nrm", _v3(f_nrm), 34962),
        ("f_uv", _v2(f_uv), 34962),
        ("f_idx", _u16(f_idx), 34963),
        ("c_pos", _v3(c_pos), 34962),
        ("c_nrm", _v3(c_nrm), 34962),
        ("c_idx", _u16(c_idx), 34963),
        ("png", png_bytes, None),
    ]
    bin_buf = bytearray()
    views = []
    offsets: dict[str, int] = {}
    for i, (key, blob, target) in enumerate(chunks):
        while len(bin_buf) % 4 != 0:
            bin_buf.append(0)
        off = len(bin_buf)
        bin_buf.extend(blob)
        offsets[key] = i
        bv = {"buffer": 0, "byteOffset": off, "byteLength": len(blob)}
        if target is not None:
            bv["target"] = target
        views.append(bv)
    bin_bytes = _pad4(bytes(bin_buf), b"\x00")

    accessors = [
        {"bufferView": offsets["f_pos"], "componentType": 5126, "count": 4, "type": "VEC3", "min": [-hx, -hy, hz], "max": [hx, hy, hz]},
        {"bufferView": offsets["f_nrm"], "componentType": 5126, "count": 4, "type": "VEC3"},
        {"bufferView": offsets["f_uv"], "componentType": 5126, "count": 4, "type": "VEC2"},
        {"bufferView": offsets["f_idx"], "componentType": 5123, "count": 6, "type": "SCALAR"},
        {"bufferView": offsets["c_pos"], "componentType": 5126, "count": len(c_pos), "type": "VEC3", "min": [-hx, -hy, -hz], "max": [hx, hy, hz]},
        {"bufferView": offsets["c_nrm"], "componentType": 5126, "count": len(c_nrm), "type": "VEC3"},
        {"bufferView": offsets["c_idx"], "componentType": 5123, "count": len(c_idx), "type": "SCALAR"},
    ]
    front_mat: dict[str, Any] = {
        "name": "UI_Front",
        "pbrMetallicRoughness": {"baseColorTexture": {"index": 0}, "metallicFactor": 0.0, "roughnessFactor": 0.92},
    }
    if unlit:
        front_mat["extensions"] = {"KHR_materials_unlit": {}}

    gltf: dict[str, Any] = {
        "asset": {"version": "2.0", "generator": "apple-keynote-ppt STRATA KINETIC"},
        "scene": 0,
        "scenes": [{"nodes": [0]}],
        "nodes": [{"mesh": 0, "name": "StrataPanel"}],
        "meshes": [
            {
                "name": "StrataPanelMesh",
                "primitives": [
                    {"attributes": {"POSITION": 0, "NORMAL": 1, "TEXCOORD_0": 2}, "indices": 3, "material": 0},
                    {"attributes": {"POSITION": 4, "NORMAL": 5}, "indices": 6, "material": 1},
                ],
            }
        ],
        "materials": [
            front_mat,
            {
                "name": "Chassis_Matte",
                "pbrMetallicRoughness": {"baseColorFactor": [0.09, 0.09, 0.14, 1.0], "metallicFactor": 0.10, "roughnessFactor": 0.85},
            },
        ],
        "textures": [{"sampler": 0, "source": 0}],
        "samplers": [{"magFilter": 9729, "minFilter": 9987, "wrapS": 33071, "wrapT": 33071}],
        "images": [{"bufferView": offsets["png"], "mimeType": "image/png", "name": "ui_front"}],
        "accessors": accessors,
        "bufferViews": views,
        "buffers": [{"byteLength": len(bin_bytes)}],
    }
    if unlit:
        gltf["extensionsUsed"] = ["KHR_materials_unlit"]

    json_bytes = _pad4(json.dumps(gltf, separators=(",", ":")).encode("utf-8"), b" ")
    total_len = 12 + 8 + len(json_bytes) + 8 + len(bin_bytes)
    out = Path(out_glb)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(
        struct.pack("<III", 0x46546C67, 2, total_len)
        + struct.pack("<II", len(json_bytes), 0x4E4F534A)
        + json_bytes
        + struct.pack("<II", len(bin_bytes), 0x004E4942)
        + bin_bytes
    )
    return out


def select_render_mode(
    requested: str = "auto",
    *,
    multi_layer: bool = False,
    com_available: bool | None = None,
) -> tuple[str, str]:
    """Select the concrete STRATA live render route and return (resolved_mode, reason)."""
    req = requested.strip().lower()
    valid = ("auto", "native_3d", "native_glb", "video_bridge")
    if req not in valid:
        raise InvalidParameterError(f"Unsupported render mode {requested!r}; expected one of {valid}")
    if req == "native_glb" and com_available is None:
        com_available = is_powerpoint_available()

    if req == "auto":
        if multi_layer:
            return (
                "video_bridge",
                "PowerPoint <p:pic> Morph crossfades when <a:sp3d z> or <a:xfrm> size changes across slides; "
                "selected verified video_bridge for multi-layer depth separation.",
            )
        return ("native_3d", "Native pure-OOXML <a:scene3d> 3D rotation Morph with shared image parts.")

    if req == "native_glb":
        if not com_available:
            return ("native_3d", "Windows PowerPoint COM unavailable for Add3DModel; downgraded to native_3d.")
        return ("native_glb", "Native COM Add3DModel GLB (KHR_materials_unlit) thin-slab Morph.")

    if req == "native_3d":
        return ("native_3d", "Explicit native_3d OOXML <a:scene3d> rotation Morph.")
    return ("video_bridge", "Explicit click-triggered continuous video_bridge route.")


def _encode_png_bytes(img: Image.Image) -> bytes:
    buf = BytesIO()
    img.save(buf, "PNG", compress_level=2)
    return buf.getvalue()


def _render_clip(stage: SpatialStage, t_start: float, t_end: float, duration_sec: float, fps: int, out_mp4: Path) -> tuple[Path, Image.Image, Image.Image, int]:
    import av

    count = max(8, round(duration_sec * fps))
    first_img: Image.Image | None = None
    last_img: Image.Image | None = None
    with av.open(str(out_mp4), "w") as container:
        stream = container.add_stream("libx264", rate=fps)
        stream.width, stream.height = stage.size
        stream.pix_fmt = "yuv420p"
        stream.options = {"crf": "15", "preset": "veryfast", "threads": "6"}
        for i in range(count):
            u = i / (count - 1)
            t = t_start + (t_end - t_start) * u
            img = stage.composite(t)
            if i == 0:
                first_img = img.copy()
            if i == count - 1:
                last_img = img.copy()
            frame = av.VideoFrame.from_image(img).reformat(format="yuv420p")
            frame.pts = i
            container.mux(stream.encode(frame))
        container.mux(stream.encode())
    assert first_img is not None and last_img is not None
    return out_mp4, first_img, last_img, round(count * 1000 / fps)


def build_native_3d_deck(
    stage: SpatialStage,
    out_path: str | Path,
    *,
    mode: str = "auto",
    choreography: str = "pure_rotation",
    duration_ms: int = 1050,
    poses: list[tuple[float, float, float]] | None = None,
    single_panel: bool = True,
    fps: int = 60,
    bridge_duration_sec: float = 3.2,
) -> dict[str, Any]:
    """Build a STRATA live deck under the selected render route without ghosting or asset swaps."""
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    resolved_mode, reason = select_render_mode(
        mode,
        multi_layer=(choreography != "pure_rotation" and not single_panel),
    )

    if resolved_mode == "video_bridge":
        if stage.choreography != choreography:
            from copy import copy

            stage = copy(stage)
            stage.choreography = choreography
        return _build_video_bridge_deck(
            stage,
            out,
            choreography=choreography,
            reason=reason,
            fps=fps,
            segment_sec=bridge_duration_sec,
        )

    if resolved_mode == "native_glb":
        return _build_native_glb_deck(stage, out, choreography=choreography, duration_ms=duration_ms, reason=reason)

    # Pure OOXML native_3d (Route A): identical image bytes + identical <a:xfrm> across all slides,
    # animating only <a:scene3d>/<a:camera>/<a:rot>.
    deck = DeckBuilder("STRATA")
    sw_in, sh_in = deck.sw, deck.sh
    # 74% centered 16:9 panel so 30 deg rotation stays generously within slide bounds
    panel_w = sw_in * 0.74
    panel_h = sh_in * 0.74
    panel_x = (sw_in - panel_w) * 0.5
    panel_y = (sh_in - panel_h) * 0.5

    bg_bytes = _encode_png_bytes(stage.background)
    if single_panel:
        layer_assets = [("!!strata_panel", _encode_png_bytes(stage.original))]
    else:
        layer_assets = [("!!strata_0", _encode_png_bytes(stage.base_plate.convert("RGBA")))]
        for row in stage.layers:
            a, b, c, d = row["crop_px"]
            pre = _prebleed_tile(row["tile"], pad=4)
            layer_canvas = Image.new("RGBA", stage.size, (16, 16, 25, 0))
            # Pillow clips the bleed at the boundary without shifting the tile.
            layer_canvas.paste(pre, (a - 4, b - 4))
            # Keep exact crop alpha=255 and zero outside
            alpha = Image.new("L", stage.size, 0)
            alpha.paste(255, (a, b, c, d))
            r, g, bl, _ = layer_canvas.split()
            layer_assets.append((f"!!strata_{row['idx']}", _encode_png_bytes(Image.merge("RGBA", (r, g, bl, alpha)))))

    if poses is None:
        if choreography == "pure_rotation":
            poses = [(0.0, 0.0, 0.0), (30.0, 8.0, 0.0), (0.0, 0.0, 0.0)]
            durs = [0, duration_ms, duration_ms]
        else:
            poses = [(0.0, 0.0, 0.0), (-26.0, 9.0, 0.0), (30.0, 8.0, 0.0), (16.0, 5.0, 0.0), (0.0, 0.0, 0.0)]
            durs = [0, 1060, 890, 1150, 865]
    else:
        durs = [0] + [duration_ms] * (len(poses) - 1)

    for i, ((yaw, pitch, roll), dur) in enumerate(zip(poses, durs)):
        slide = deck.new_slide(
            notes=f"[STRATA render_mode=native_3d_rotation] yaw={yaw} pitch={pitch} roll={roll}"
        )
        bg_pic = slide.shapes.add_picture(BytesIO(bg_bytes), Inches(0), Inches(0), Inches(sw_in), Inches(sh_in))
        bg_pic.name = "!!studio::screen"
        for name, png_bytes in layer_assets:
            pic = slide.shapes.add_picture(BytesIO(png_bytes), Inches(panel_x), Inches(panel_y), Inches(panel_w), Inches(panel_h))
            pic.name = name
            inject_scene3d(pic, yaw_deg=yaw, pitch_deg=pitch, roll_deg=roll)
        if i > 0:
            set_morph(slide, dur=dur, speed="slow")

    write_strata_meta(deck.prs, render_mode="native_3d_rotation", choreography=choreography, fallback_reason=reason)
    deck.save(out)
    with ZipFile(out) as z:
        media_count = sum(1 for n in z.namelist() if n.startswith("ppt/media/"))
    return {
        "render_mode": "native_3d_rotation",
        "fallback_reason": reason,
        "choreography": choreography,
        "slides": len(poses),
        "media_count": media_count,
        "editable_static_slides": list(range(1, len(poses) + 1)),
    }


def _build_native_glb_deck(
    stage: SpatialStage,
    out: Path,
    *,
    choreography: str,
    duration_ms: int,
    reason: str,
) -> dict[str, Any]:
    import shutil
    import subprocess

    with tempfile.TemporaryDirectory(prefix="strata_glb_") as td:
        td_path = Path(td)
        bg_path = td_path / "bg.png"
        ui_path = td_path / "ui.png"
        glb_path = td_path / "panel.glb"
        stage.background.save(bg_path, "PNG")
        stage.original.save(ui_path, "PNG")
        build_panel_glb(ui_path, glb_path, unlit=True)

        shell = shutil.which("powershell") or shutil.which("pwsh")
        assert shell is not None
        # Escape embedded apostrophes in PowerShell single-quoted path literals.
        def literal(path):
            return str(path.resolve()).replace("'", "''")

        ps_code = f"""
$ErrorActionPreference = 'Stop'
$existing = @(Get-Process -Name 'POWERPNT' -ErrorAction SilentlyContinue)
$started = $false
if ($existing.Count -gt 0) {{
  try {{ $ppt = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') }} catch {{ $ppt = New-Object -ComObject PowerPoint.Application }}
}} else {{
  $ppt = New-Object -ComObject PowerPoint.Application; $started = $true
}}
$pres = $null
try {{
  $pres = $ppt.Presentations.Add(0)
  $pres.PageSetup.SlideWidth = 960; $pres.PageSetup.SlideHeight = 540
  $s1 = $pres.Slides.Add(1, 12)
  $bg = $s1.Shapes.AddPicture('{literal(bg_path)}', 0, -1, 0, 0, 960, 540); $bg.Name = '!!studio::bg'
  $m = $s1.Shapes.Add3DModel('{literal(glb_path)}', 0, -1, 96, 54, 768, 432)
  $m.Name = '!!strata_panel_3d'
  $m.Model3D.ResetModel(-1)
  $s2 = $s1.Duplicate().Item(1)
  $m2 = $s2.Shapes.Item('!!strata_panel_3d')
  $m2.Model3D.RotationY = 30; $m2.Model3D.RotationX = 8
  $s2.SlideShowTransition.EntryEffect = 3954
  $s2.SlideShowTransition.Duration = {duration_ms / 1000.0}
  $s3 = $s1.Duplicate().Item(1); $s3.MoveTo(3)
  $s3.SlideShowTransition.EntryEffect = 3954
  $s3.SlideShowTransition.Duration = {duration_ms / 1000.0}
  $pres.SaveAs('{literal(out)}')
}} finally {{
  if ($pres) {{ try {{ $pres.Close() }} catch {{}} }}
  if ($started -and $ppt -and $ppt.Presentations.Count -eq 0) {{ try {{ $ppt.Quit() }} catch {{}} }}
}}
"""
        proc = subprocess.run([shell, "-NoProfile", "-Command", ps_code], capture_output=True, text=True, check=False)
        if proc.returncode != 0 or not out.is_file():
            raise RuntimeError(f"GLB COM build failed: {proc.stderr or proc.stdout}")

    from pptx import Presentation

    prs = Presentation(str(out))
    write_strata_meta(prs, render_mode="native_glb_3d", choreography=choreography, fallback_reason=reason)
    prs.save(str(out))
    with ZipFile(out) as z:
        media_count = sum(1 for n in z.namelist() if n.startswith("ppt/media/"))
    return {
        "render_mode": "native_glb_3d",
        "fallback_reason": reason,
        "choreography": choreography,
        "slides": 3,
        "media_count": media_count,
        "editable_static_slides": [1, 2, 3],
    }


def _build_video_bridge_deck(
    stage: SpatialStage,
    out: Path,
    *,
    choreography: str,
    reason: str,
    fps: int,
    segment_sec: float,
) -> dict[str, Any]:
    """Route C: click-triggered continuous 1080p60 bridge with matching source poses at static holds."""
    deck = DeckBuilder("STRATA")
    with tempfile.TemporaryDirectory(prefix="strata_bridge_") as td:
        td_path = Path(td)
        fwd_mp4, s1_img, s3_img, fwd_ms = _render_clip(stage, 0.0, 0.54, segment_sec, fps, td_path / "fwd.mp4")
        rev_mp4, _, s5_img, rev_ms = _render_clip(stage, 0.54, 1.0, segment_sec, fps, td_path / "rev.mp4")

        p1 = td_path / "s1.png"
        p3 = td_path / "s3.png"
        p5 = td_path / "s5.png"
        s1_img.save(p1, "PNG")
        s3_img.save(p3, "PNG")
        s5_img.save(p5, "PNG")

        # Slide 1: Static flat hold (editable background + flat UI panel)
        sl1 = deck.new_slide(notes=f"[STRATA render_mode=video_bridge] Static flat start | {reason}")
        sl1.shapes.add_picture(str(p1), 0, 0, deck.prs.slide_width, deck.prs.slide_height).name = "!!strata_static_start"

        # Slide 2: Forward rotate + staggered explode video bridge (auto-advances cleanly to Slide 3)
        sl2 = insert_studio_clip(
            deck,
            fwd_mp4,
            p1,
            milliseconds=fwd_ms,
            notes=f"[STRATA render_mode=video_bridge] Forward continuous bridge (NOT native Morph) | {reason}",
        )
        mark_cut_intent(sl2, "static")

        # Slide 3: Static exploded hold (waits for user click)
        sl3 = deck.new_slide(notes="[STRATA render_mode=video_bridge] Static exploded hold (click to retract)")
        sl3.shapes.add_picture(str(p3), 0, 0, deck.prs.slide_width, deck.prs.slide_height).name = "!!strata_static_hold"
        mark_cut_intent(sl3, "static")

        # Slide 4: Reverse retract + return flat video bridge (auto-advances cleanly to Slide 5)
        sl4 = insert_studio_clip(
            deck,
            rev_mp4,
            p3,
            milliseconds=rev_ms,
            notes=f"[STRATA render_mode=video_bridge] Reverse continuous bridge (NOT native Morph) | {reason}",
        )
        mark_cut_intent(sl4, "static")

        # Slide 5: Static flat return hold
        sl5 = deck.new_slide(notes="[STRATA render_mode=video_bridge] Static flat return")
        sl5.shapes.add_picture(str(p5), 0, 0, deck.prs.slide_width, deck.prs.slide_height).name = "!!strata_static_end"
        mark_cut_intent(sl5, "static")

        write_strata_meta(deck.prs, render_mode="video_bridge", choreography=choreography, fallback_reason=reason)
        deck.save(out)

    with ZipFile(out) as z:
        media_count = sum(1 for n in z.namelist() if n.startswith("ppt/media/"))
    return {
        "render_mode": "video_bridge",
        "fallback_reason": reason,
        "choreography": choreography,
        "slides": 5,
        "media_count": media_count,
        "editable_static_slides": [1, 3, 5],
        "bridge_slides": [2, 4],
        "forward_ms": fwd_ms,
        "reverse_ms": rev_ms,
    }
