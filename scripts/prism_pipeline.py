"""Build PRISM from a portable story file. PowerPoint is only required for playback checks and export."""

from __future__ import annotations

import argparse
import hashlib
import json
import shutil
import tempfile
from pathlib import Path
from zipfile import ZipFile

from lxml import etree

from .art_director import PresentationBrief, SlideInput
from .deck_builder import DeckBuilder
from .exceptions import InvalidParameterError
from .powerpoint_com import run_com_pipeline
from .qa_runner import run_qa


def _digest(path):
    h = hashlib.sha256()
    with path.open("rb") as f:
        for block in iter(lambda: f.read(1048576), b""):
            h.update(block)
    return h.hexdigest()


def _write(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def _read(story):
    data = json.loads(story.read_text(encoding="utf-8-sig"))
    items = []
    inputs = {"story": _digest(story)}
    for row in data["slides"]:
        fields = dict(row)
        fields.setdefault("title", "")
        fields.setdefault("content_kind", "interface")
        if "image" in fields:
            if "assets" in fields:
                raise InvalidParameterError("Use image or assets, never both")
            fields["assets"] = [fields.pop("image")]
        paths = [(story.parent / name).resolve() for name in fields.get("assets", [])]
        for path in paths:
            if str(path) not in inputs:
                inputs[str(path)] = _digest(path)
        items.append(SlideInput(**dict(fields, assets=list(map(str, paths)))))
    root = Path(__file__).parent
    for file in root.rglob("*"):
        if file.suffix in {".py", ".ps1", ".json", ".yaml"}:
            inputs[file.relative_to(root).as_posix()] = _digest(file)
    key = hashlib.sha256(json.dumps(inputs, sort_keys=True).encode()).hexdigest()
    return data, items, key


def _check_manual(path, calm):
    with ZipFile(path) as z:
        for file in z.namelist():
            if file.startswith("ppt/slides/slide") and file.endswith(".xml"):
                doc = etree.fromstring(z.read(file))
                if doc.xpath('//*[@advTm] | //*[local-name()="timing"]') or (
                    calm and doc.xpath('//*[local-name()="morph"]')
                ):
                    raise RuntimeError(f"Unexpected motion in {path.name} {file}")


def _previous(folder, key, required):
    try:
        record = json.loads((folder / (key + ".json")).read_text(encoding="utf8"))
        name = record["run"]
        if not isinstance(name, str) or name != Path(name).name or not name.startswith(key[:10] + "-"):
            return None
        run = folder / name
        if run.resolve().parent != folder:
            return None
        if record["key"] != key or record["qa"] == "FAIL":
            return None
        for name in set(required) | set(record["files"]):
            if (
                not (run / name).resolve().is_relative_to(run)
                or Path(name).anchor
                or ".." in Path(name).parts
                or _digest(run / name) != record["files"][name]
            ):
                return None
        return record
    except (OSError, KeyError, ValueError, TypeError):
        return None


def build(story, out_dir, *, export=False, check_live=False, refresh=False, fluid=False):
    story, folder = Path(story).resolve(), Path(out_dir).resolve()
    folder.mkdir(parents=True, exist_ok=True)
    data, items, key = _read(story)
    modes = {"prism": (True, False), "prism-live": (False, False), "prism-calm": (False, True)}
    base = [name + ".pptx" for name in modes] + ["plan.json"]
    prev = None if refresh else _previous(folder, key, base)
    if (
        prev
        and (not export or "prism.mp4" in prev["files"])
        and (not check_live or "live.json" in prev["files"])
        and (not fluid or {"fluid.mp4", "fluid.pptx", "fluid.json"} <= set(prev["files"]))
    ):
        return dict(prev, cached=True)
    run = Path(tempfile.mkdtemp(prefix=key[:10] + "-", dir=folder))
    if prev:
        for name in prev["files"]:
            if name.startswith("qa/"):
                continue
            dst = run / name
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(folder / prev["run"] / name, dst)
    else:
        for name, (timed, calm) in modes.items():
            brief = PresentationBrief(
                goal=data.get("goal", "PRISM"),
                slides_input=items,
                product_type="software",
                duration_min=data.get("duration_sec", 3.6 * len(items)) / 60,
                motion_intensity=data.get("motion_intensity", "cinematic"),
                reduced_motion=calm,
                preferred_style=data.get("preferred_style"),
            )
            deck = DeckBuilder.from_brief(brief, auto_advance=timed)
            path = run / (name + ".pptx")
            deck.save(path)
            if timed:
                _write(run / "plan.json", deck.direction_plan.to_dict())
            else:
                _check_manual(path, calm)
    plan = json.loads((run / "plan.json").read_text(encoding="utf8"))
    matches = plan["prism_matches"]
    lens_moves = sum(b["transition_kind"] == "morph" and b["reason"] == "prism_lens" for b in plan["storyboard"])
    print(f"PRISM {run} | {len(items)} slides | {len(matches)} matched images | {lens_moves} lens moves", flush=True)
    if check_live and not (run / "live.json").exists():
        live = run_com_pipeline(run / "prism-live.pptx", verify_slideshow=True)
        _write(run / "live.json", live)
        checks = live["slideshow_verification"]
        if (
            checks["forward_visited"] != list(range(1, len(items) + 1))
            or checks["errors"]
            or not all(checks[k] for k in ("reverse_ok", "goto_ok", "rapid_click_ok"))
        ):
            raise RuntimeError(f"Live playback failed. Inspect {run / 'live.json'}")
    video = run / "prism.mp4"
    if export and not video.exists():
        _write(
            run / "export.json",
            run_com_pipeline(
                run / "prism.pptx",
                export_png_dir=run / "png",
                export_mp4_path=video,
                mp4_resolution=1080,
                mp4_fps=60,
                mp4_quality=95,
                use_timings=True,
            ),
        )
    if fluid and not (run / "fluid.json").exists():
        from .prism_fluid import render

        print("Rendering fluid optics", flush=True)
        _write(run / "fluid.json", render(run, items, plan))
    report = run_qa(
        run / "prism.pptx",
        out_dir=run / "qa",
        continuity_profile="standard",
        png_dir=run / "png" if video.exists() else None,
        mp4_path=video if video.exists() else None,
    )
    tracks = [t["prism_track"] for t in report["tier3"].get("timeline", []) if t.get("prism_track")]
    result = dict(
        lens_moves=lens_moves,
        workspace_reviews=sum((t.get("workspace_loss") or 0) > 0.46 for t in report["tier3"].get("timeline", [])),
        tracked=len(tracks),
        review_tracks=sum(t["review"] for t in tracks),
        key=key,
        run=run.name,
        qa=report["status"],
        slides=len(items),
        relays=sum(m["resolved"] == "morph" for m in matches),
        files={p.relative_to(run).as_posix(): _digest(p) for p in run.rglob("*") if p.is_file()},
    )
    _write(run / "result.json", result)
    if report["status"] != "FAIL" and (not export or report["qa_coverage"]["rendered_mp4_video"]):
        pointer = folder / (run.name + ".tmp")
        _write(pointer, result)
        pointer.replace(folder / (key + ".json"))
    return dict(result, cached=False)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("story", type=Path)
    parser.add_argument("--out-dir", type=Path, default=Path("build/prism"))
    for flag in ("export", "check-live", "refresh", "fluid"):
        parser.add_argument("--" + flag, action="store_true")
    result = build(**vars(parser.parse_args()))
    print({k: v for k, v in result.items() if k not in ("files", "key")})
    return int(result["qa"] == "FAIL")


if __name__ == "__main__":
    raise SystemExit(main())
