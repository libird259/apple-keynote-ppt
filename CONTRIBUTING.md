# Contributing to `apple-keynote-ppt`

Thank you for helping improve `apple-keynote-ppt`!

## Development Setup

```bash
git clone https://github.com/libird259/apple-keynote-ppt.git
cd apple-keynote-ppt
python -m pip install -e ".[all]"
```

## Code & Skill Quality Checks

Before opening a pull request, please run:

```bash
# 1. Lint & formatting
ruff check .

# 2. Automated unit, negative, and regression tests
pytest -v

# 3. Validate SKILL.md & agents/openai.yaml (if Codex quick_validate.py is available)
python ~/.codex/skills/.system/skill-creator/scripts/quick_validate.py .
```

## Guidelines

1. **Preserve Native Editability**: Prefer native OOXML shapes, editable textboxes, and standard PowerPoint transitions over flattened full-slide raster images.
2. **Real Solvers & Honest Docs**: Never document unimplemented parameters or fabricate benchmarks/screenshots. Distinguish deterministic checks from heuristics in QA modules.
3. **No Private or Unlicensed Assets**: Do not commit personal screenshots, API keys, or unlicensed commercial fonts.
4. **Backward Compatibility**: Maintain compatibility with `scripts/apple_deck_kit.py` and `scripts/audit_pptx.py` when evolving `DeckBuilder` or QA modules.
