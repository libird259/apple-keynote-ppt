"""Build the installable skill and its optional examples from tracked files."""

import argparse
import hashlib
import re
import subprocess
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

ROOT = Path(__file__).resolve().parents[1]
NAME = "apple-keynote-ppt"
RUNTIME = ("SKILL.md", "LICENSE", "CONTRIBUTING.md", "README.md", "README.en.md", "pyproject.toml",
           "agents", "assets", "references", "scripts", "CHANGELOG.md")
EXTRAS = ("examples", "docs", "tests")
REPO = "https://github.com/libird259/apple-keynote-ppt"


def runtime_links(content):
    """Point links to optional media and source files at the public repository."""
    def target(match):
        path = match[1]
        view = "raw" if path.startswith("docs/previews/") else "blob"
        return f"]({REPO}/{view}/main/{path}"

    return re.sub(r"\]\((?:\.\.?/)?((?:examples|docs|tests)/[^)#\s]+)", target, content)


def pack(folder, version, kind, included):
    archive = folder / f"{NAME}-v{version}-{kind}.zip"
    tracked = subprocess.check_output(["git", "ls-files", "-z", "--", *included], cwd=ROOT)
    names = tracked.decode("utf-8").rstrip("\0").split("\0")
    missing = set(included) - {name.split("/")[0] for name in names}
    if missing:
        raise ValueError(f"Package missing {sorted(missing)}")
    with ZipFile(archive, "w") as bundle:
        for name in names:
            data = (ROOT / name).read_bytes()
            if kind == "runtime" and name.endswith(".md"):
                data = runtime_links(data.decode("utf-8")).encode("utf-8")
            entry = ZipInfo(f"{NAME}/{name}")  # fixed timestamps for repeatable local builds
            entry.create_system = 3
            entry.external_attr = 0o100644 << 16
            bundle.writestr(entry, data, compress_type=ZIP_DEFLATED)
    print(f"{archive.name}  {len(names)} files  {archive.stat().st_size / 2**20:.2f} MiB")
    digest = hashlib.sha256()
    with archive.open("rb") as source:
        for block in iter(lambda: source.read(1024 * 1024), b""):
            digest.update(block)
    return f"{digest.hexdigest()}  {archive.name}\n"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out-dir", type=Path, default=ROOT / "build" / "dist")
    folder = parser.parse_args().out_dir.resolve()
    folder.mkdir(parents=True, exist_ok=True)
    metadata = (ROOT / "pyproject.toml").read_text("utf-8")
    version = re.search(r'^version = "([0-9A-Za-z.+-]+)"$', metadata, re.MULTILINE)[1]
    hashes = pack(folder, version, "runtime", RUNTIME) + pack(folder, version, "examples", EXTRAS)
    (folder / "SHA256SUMS.txt").write_text(hashes, encoding="ascii", newline="\n")


if __name__ == "__main__":
    main()
