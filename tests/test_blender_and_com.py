"""Real Blender 4.5 studio rendering & Windows PowerPoint COM integration tests."""
from __future__ import annotations

import shutil
import struct
import subprocess
import wave
from pathlib import Path

import pytest
from PIL import Image

from scripts import DeckBuilder
from scripts.audit_motion import audit_motion
from scripts.audit_structure import audit_structure
from scripts.audit_visual import audit_visual
from scripts.blender_renderer import detect_blender, generate_procedural_demo_hub, render_studio_shot
from scripts.powerpoint_com import is_powerpoint_available, run_com_pipeline


def _write_test_wav(path: Path, dur_sec: float = 0.15) -> Path:
    sr = 22050
    n = int(sr * dur_sec)
    with wave.open(str(path), "wb") as wf:
        wf.setnchannels(1)
        wf.setsampwidth(2)
        wf.setframerate(sr)
        frames = b"".join(struct.pack("<h", int(1200 * max(0.0, 1.0 - i / n))) for i in range(n))
        wf.writeframes(frames)
    return path


@pytest.mark.skipif(not detect_blender(), reason="Blender not available on host")
def test_real_blender_studio_render(tmp_path: Path):
    glb = generate_procedural_demo_hub(tmp_path / "hub.glb")
    assert glb.is_file() and glb.stat().st_size > 1000

    res = render_studio_shot(
        glb,
        tmp_path / "renders",
        mode="hero_float",
        width=640,
        height=480,
        samples=8,
        engine="EEVEE",
    )
    assert len(res.images) == 1
    out_png = Path(res.images[0])
    assert out_png.is_file()
    with Image.open(out_png) as im:
        assert im.size == (640, 480)
        assert im.mode == "RGBA"


@pytest.mark.skipif(not is_powerpoint_available(), reason="Windows PowerPoint COM not available")
def test_real_powerpoint_com_png_mp4_sfx_and_3d(tmp_path: Path):
    d = DeckBuilder("COM Verification", theme="keynote_dark")
    d.render_layout("hero_product", {"eyebrow": "COM TEST", "title": "Real Render Verification"})
    s2 = d.render_layout("closing_statement", {"eyebrow": "COMPLETE", "title": "Verified via Office COM."})
    d.add_morph(s2, dur=850)
    d.add_builds(s2)

    src_pptx = tmp_path / "com_src.pptx"
    d.save(src_pptx)

    wav = _write_test_wav(tmp_path / "whoosh.wav")
    models_3d = []
    if detect_blender():
        glb = generate_procedural_demo_hub(tmp_path / "mini.glb")
        models_3d = [
            {"slide": 1, "path": str(glb), "name": "!!hub_3d", "left_pt": 500, "top_pt": 90, "width_pt": 360, "height_pt": 340, "rx": 18, "ry": -25, "rz": 0},
            {"slide": 2, "path": str(glb), "name": "!!hub_3d", "left_pt": 500, "top_pt": 90, "width_pt": 360, "height_pt": 340, "rx": 18, "ry": 125, "rz": 0},
        ]

    out_pptx = tmp_path / "com_out.pptx"
    png_dir = tmp_path / "pngs"
    mp4_path = tmp_path / "com_preview.mp4"

    rep = run_com_pipeline(
        src_pptx,
        output_pptx_path=out_pptx,
        export_png_dir=png_dir,
        png_width=1280,
        png_height=720,
        export_mp4_path=mp4_path,
        default_slide_duration=1.8,
        mp4_resolution=480,
        mp4_fps=24,
        models_3d=models_3d,
        sfx=[{"slide": 2, "path": str(wav)}],
    )
    assert rep["ok"] is True
    assert len(rep["png_files"]) == 2
    assert mp4_path.is_file() and mp4_path.stat().st_size > 10000

    vis = audit_visual(out_pptx, png_dir=png_dir, out_dir=tmp_path / "qa_vis")
    assert vis["passed"] is True
    mot = audit_motion(out_pptx, mp4_path=mp4_path, out_dir=tmp_path / "qa_mot")
    assert mot["passed"] is True


@pytest.mark.skipif(not (is_powerpoint_available() and shutil.which("ffmpeg")), reason="Windows PowerPoint COM + FFmpeg required")
def test_real_powerpoint_com_mp4_video_embed_with_poster(tmp_path: Path):
    d = DeckBuilder("Video Embed Test", theme="keynote_dark")
    d.render_layout("hero_product", {"eyebrow": "MEDIA", "title": "Embedded 1080p Clip"})
    src_pptx = tmp_path / "vid_src.pptx"
    d.save(src_pptx)

    vid_mp4 = tmp_path / "clip.mp4"
    poster_png = tmp_path / "poster.png"
    Image.new("RGB", (640, 360), (28, 72, 160)).save(poster_png)
    subprocess.run(
        ["ffmpeg", "-y", "-f", "lavfi", "-i", "color=c=0x1C48A0:s=640x360:d=1.0:r=24", "-pix_fmt", "yuv420p", str(vid_mp4)],
        check=True,
        capture_output=True,
    )

    out_pptx = tmp_path / "vid_embedded.pptx"
    rep = run_com_pipeline(
        src_pptx,
        output_pptx_path=out_pptx,
        videos=[{
            "slide": 1,
            "path": str(vid_mp4),
            "poster_path": str(poster_png),
            "name": "!!promo_clip",
            "auto_play": True,
            "full_screen": False,
            "left_pt": 420,
            "top_pt": 110,
            "width_pt": 480,
            "height_pt": 270,
        }],
    )
    assert rep["ok"] is True
    assert len(rep["videos_embedded"]) == 1
    assert out_pptx.is_file()
    assert audit_structure(out_pptx)["passed"] is True


@pytest.mark.skipif(not is_powerpoint_available(), reason="Windows PowerPoint COM required")
def test_real_powerpoint_com_bridge_slideshow_and_use_timings(tmp_path: Path):
    """Verify SlideShow auto-advance on Bridge Slide + UseTimings MP4 export on Windows PowerPoint."""
    d = DeckBuilder("Bridge COM Verify", theme="keynote_dark", allow_bridge_slides=True)
    d.sequence(
        scenes=[
            {"title": "Start", "actor": "cube", "effect": "hero_to_feature"},
            {"title": "Bridge", "actor": "cube", "effect": "device_to_fullscreen", "is_bridge": True, "duration_ms": 380},
            {"title": "Finish", "actor": "cube", "effect": "device_to_fullscreen"},
        ],
        mode="continuous",
        advance="single_click",
    )
    src = tmp_path / "bridge_com.pptx"
    d.save(src)
    mp4_p = tmp_path / "bridge_com.mp4"
    rep = run_com_pipeline(
        src,
        export_mp4_path=mp4_p,
        default_slide_duration=1.6,
        mp4_resolution=480,
        mp4_fps=24,
        use_timings=True,
        verify_slideshow=True,
    )
    assert rep["ok"] is True
    assert mp4_p.is_file() and mp4_p.stat().st_size > 8000
    ss = rep.get("slideshow_verification", {})
    assert ss.get("goto_ok") is True
    assert 2 in ss.get("bridge_auto_advanced", [])

