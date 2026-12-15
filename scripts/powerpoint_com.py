"""Python wrapper for Windows PowerPoint COM automation (`export_powerpoint.ps1`)."""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

if not __package__:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
    __package__ = "scripts"

from .exceptions import InvalidParameterError, PowerPointComError

PS_SCRIPT = Path(__file__).resolve().parent / "export_powerpoint.ps1"


def is_powerpoint_available() -> bool:
    """Return True on Windows when powershell and Office PowerPoint appear installed."""
    if os.environ.get("AKP_DISABLE_COM", "").strip() in ("1", "true", "TRUE"):
        return False
    if sys.platform != "win32":
        return False
    if not (shutil.which("powershell") or shutil.which("pwsh")):
        return False
    candidates = [
        Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Microsoft Office" / "Root" / "Office16" / "POWERPNT.EXE",
        Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) / "Microsoft Office" / "Root" / "Office16" / "POWERPNT.EXE",
    ]
    if any(c.is_file() for c in candidates):
        return True
    try:
        import winreg

        with winreg.OpenKey(
            winreg.HKEY_LOCAL_MACHINE,
            r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE",
        ):
            return True
    except OSError:
        return False


def run_com_pipeline(
    pptx_path: str | Path,
    *,
    output_pptx_path: str | Path | None = None,
    in_place: bool = False,
    export_png_dir: str | Path | None = None,
    png_width: int = 1600,
    png_height: int = 900,
    export_mp4_path: str | Path | None = None,
    default_slide_duration: float = 2.4,
    mp4_resolution: int = 720,
    mp4_fps: int = 30,
    mp4_quality: int = 88,
    video_timeout_sec: int = 300,
    use_timings: bool = False,
    verify_slideshow: bool = False,
    videos: list[dict[str, Any]] | None = None,
    models_3d: list[dict[str, Any]] | None = None,
    sfx: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Execute PowerPoint COM media injection and/or PNG/MP4 export safely."""
    src = Path(pptx_path).resolve()
    if not src.is_file():
        raise InvalidParameterError(f"Presentation not found: {src}")
    if not is_powerpoint_available():
        raise PowerPointComError("Windows PowerPoint COM is unavailable on this host.")

    shell = shutil.which("powershell") or shutil.which("pwsh")
    assert shell is not None

    with tempfile.TemporaryDirectory(prefix="akp_com_") as td:
        td_path = Path(td)
        report_json = td_path / "com_report.json"
        cmd = [
            shell,
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(PS_SCRIPT),
            "-PptxPath",
            str(src),
            "-ReportJson",
            str(report_json),
            "-PngWidth",
            str(png_width),
            "-PngHeight",
            str(png_height),
            "-DefaultSlideDuration",
            str(default_slide_duration),
            "-Mp4Resolution",
            str(mp4_resolution),
            "-Mp4Fps",
            str(mp4_fps),
            "-Mp4Quality",
            str(mp4_quality),
            "-VideoTimeoutSec",
            str(video_timeout_sec),
        ]
        if output_pptx_path is not None:
            cmd.extend(["-OutputPptxPath", str(Path(output_pptx_path).resolve())])
        if in_place:
            cmd.append("-InPlace")
        if export_png_dir is not None:
            cmd.extend(["-ExportPngDir", str(Path(export_png_dir).resolve())])
        if export_mp4_path is not None:
            cmd.extend(["-ExportMp4Path", str(Path(export_mp4_path).resolve())])
        if use_timings:
            cmd.append("-UseTimings")
        if verify_slideshow:
            cmd.append("-VerifySlideShow")

        if videos or models_3d or sfx:
            cfg_path = td_path / "com_manifest.json"
            cfg_path.write_text(
                json.dumps({"videos": videos or [], "models_3d": models_3d or [], "sfx": sfx or []}, indent=2),
                encoding="utf-8",
            )
            cmd.extend(["-ConfigJson", str(cfg_path)])

        proc = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            timeout=video_timeout_sec + 120,
            check=False,
        )
        rep: dict[str, Any] = {}
        if report_json.is_file():
            rep = json.loads(report_json.read_text(encoding="utf-8-sig"))
        if proc.returncode != 0 or not rep.get("ok", False):
            raise PowerPointComError(
                f"PowerPoint COM failed (rc={proc.returncode}): {rep.get('errors') or proc.stderr or proc.stdout}"
            )
        return rep
