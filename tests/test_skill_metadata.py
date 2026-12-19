"""Tests for SKILL.md frontmatter and agents/openai.yaml compliance."""
from __future__ import annotations

import re
from pathlib import Path

import yaml

import scripts

REPO_ROOT = Path(__file__).resolve().parent.parent


def test_skill_md_frontmatter_codex_rules():
    skill_md = REPO_ROOT / "SKILL.md"
    assert skill_md.is_file()
    content = skill_md.read_text(encoding="utf-8")
    assert content.startswith("---")
    m = re.match(r"^---\n(.*?)\n---", content, re.DOTALL)
    assert m is not None
    fm = yaml.safe_load(m.group(1))
    assert isinstance(fm, dict)
    allowed = {"name", "description", "license", "allowed-tools", "metadata"}
    assert set(fm.keys()) <= allowed
    assert fm["name"] == "apple-keynote-ppt"
    project = (REPO_ROOT / "pyproject.toml").read_text(encoding="utf-8")
    version = re.search(r'^version = "([^"]+)"$', project, flags=re.MULTILINE)
    assert version and version[1] == fm["metadata"]["version"] == scripts.__version__
    desc = fm["description"].strip()
    assert 40 <= len(desc) <= 1024
    assert "<" not in desc and ">" not in desc
    assert not desc.startswith("[TODO:")


def test_agents_openai_yaml_valid():
    cfg_path = REPO_ROOT / "agents" / "openai.yaml"
    assert cfg_path.is_file()
    cfg = yaml.safe_load(cfg_path.read_text(encoding="utf-8"))
    assert "interface" in cfg
    iface = cfg["interface"]
    assert iface["display_name"] == "PRISM · Apple Keynote PPT"
    assert len(iface["short_description"]) <= 64
    assert (REPO_ROOT / iface["icon_small"].lstrip("./")).is_file()
    assert (REPO_ROOT / iface["icon_large"].lstrip("./")).is_file()
