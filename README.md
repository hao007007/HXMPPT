# HXMPPT

A presentation creation and export skill for AI agents, built around Moonshot AI's **PPTD** format — a YAML slide DSL (`reference/pptd.md`) that abstracts away OOXML complexity and keeps every page self-contained.

The skill produces **both** deliverables by default:

1. a complete, editable **PPTD project** (`.pptd` manifest + `pages/` + `media/`);
2. a locally generated **`.pptx`** with a fade slide transition on every slide.

Export runs 100% locally through python-pptx — **no Node.js, no browser, no Kimi public editor**. The only network access is downloading remote image URLs explicitly referenced inside the deck (cached under the system temp dir, keyed by URL). The earlier exporter drove Kimi's public editor through a reverse-engineered bridge; after Moonshot shut that path down, everything was rebuilt as a self-contained Python renderer.

> Current direction: the local writer renders **PPTD → PPTX** and offers a **best-effort PPTX → PPTD import** for editing existing decks. There is no lossless PPTX round-trip: the importer skips charts, groups, embedded media, animations and notes (each with a warning).

## What it can do

| Capability | Status |
|---|---|
| **Font policy** | ✅ **locked to 微软雅黑 (Microsoft YaHei)** — every run/cell/chart/icon is forced to it at export time; hierarchy comes from size/weight/color/spacing |
| Text (rich text, ordered-list marker styles, multi-column, text gradient/outline/shadow/glow) | ✅ native |
| Gradients (multi-stop + radial, on shapes and text) | ✅ native |
| Shape effects: shadow, glow, softEdge, reflection | ✅ native |
| Photo treatments: duotone / grayscale / blur / darken | ✅ native (shared PIL pipeline) |
| Speaker notes export + import | ✅ native |
| 8-digit hex alpha (`#RRGGBBAA`) + element opacity on fills / lines / text / images / gradients | ✅ native |
| Shadows (`blur` / `color` / `offset` → `outerShdw`) | ✅ native |
| Shapes (177 built-ins + `custom` SVG paths with Bézier/arc sampling, multi-contour hollows) | ✅ native |
| Lines (2-point arrows, multi-point sharp / round / smooth curves) | ✅ native |
| Images (crop incl. negative "outset" → fit → cropShape, remote URLs cached by URL hash) | ✅ native (cropShape: roundRect/ellipse/rect) |
| Image fills on shapes (`a:blipFill`, incl. opacity) | ✅ native |
| Icons (500+ bundled vector names as native editable shapes + FA alias map, Unicode-glyph & placeholder fallbacks) | ✅ native |
| Tables (column/row ratios, merged cells, per-side BorderSpec arrays, bodyStyles) | ✅ native |
| Charts — bar / line / area / scatter / bubble / pie / donut / radar | ✅ **native, editable** |
| Charts — candlestick / waterfall / heatmap / treemap / sunburst / sankey / mixed combos | ✅ image fallback (matplotlib) |
| LaTeX: a text element holding exactly one `\(...\)` formula | ✅ mathtext image |
| PPTX → PPTD import (text/shapes/pictures/tables/connectors; charts/groups skipped with warnings) | ✅ best effort |
| Slide transitions: fade (default) + 19 more (push/wipe/cover/split/zoom/…) with OOXML order validation | ✅ |
| Font embedding, element animations | ❌ documented limitations |

## Installation

**As a skill** (Claude Code / WorkBuddy / any agent that loads `SKILL.md`):

```bash
cd HXMPPT
./install.sh            # symlinks into ~/.claude/skills and ~/.workbuddy/skills
```

`install.sh` requires bash (macOS / Linux / Git Bash on Windows). On Windows without bash, copy or symlink the folder into the target skill directory manually.

The skill is **path-independent**: `SKILL.md` refers to scripts relative to the skill root, and the scripts locate the project through the input path only. You can also just use the folder in place — pass the absolute path to `scripts/` when invoking commands.

**Python requirements** (auto-installed on first use via pip, venv-aware):

- Python 3.9+
- PyYAML, python-pptx ≥ 1.0, Pillow (always)
- matplotlib (on demand, for exotic/mixed chart types and LaTeX formulas)

Set `HXMPPT_NO_INSTALL=1` to disable auto-install (air-gapped / CI) — the exporter then reports exactly which package is missing. On Windows, use `python` instead of `python3`.

## Usage

```bash
# Export a PPTD project to PPTX (fade transitions by default)
python3 scripts/export_pptx.py /path/to/deck/deck.pptd --output /path/to/deck/deck.pptx

# Visual QA previews (per-page JPEGs + stitched overview; sketches common
# chart types from the real data)
python3 scripts/export_images.py /path/to/deck/deck.pptd --output /path/to/deck/.qa-images

# Structural lint: out-of-bounds, text overflow risk, overlaps, contrast,
# chart data problems, missing media, unknown icons (exits 1 on errors)
python3 scripts/lint_pptd.py /path/to/deck/deck.pptd

# Convert a data file (CSV/JSON/XLSX) into a PPTD chart element with a
# recommended chart type; prints ready-to-paste YAML (add --json for a summary)
python3 scripts/data_to_chart.py /path/to/data.csv

# Import an existing PPTX for editing (best effort, see warnings)
python3 scripts/import_pptx.py /path/to/deck.pptx --output /path/to/project

# Options
#   export_pptx.py:  --transition fade|push|wipe|cover|split|dissolve|zoom|...|none
#                    --embed-fonts/--no-embed-fonts  --force
#   export_images.py: --scale 1.5  --force
#   import_pptx.py:  --force
```

Run the test suite:

```bash
python3 -m unittest discover -s tests -p 'test_*.py'
```

## Project layout

```
SKILL.md                     agent workflow: requirements → design → QA → export
reference/pptd.md            the PPTD DSL specification (authoritative)
reference/layout.md          default 960×540 layout geometry (margins/grids/sizes)
reference/patterns.md         parameterized decoration pattern library + page recipes
reference/icons.md           bundled vector icon catalog (500+ names, by category)
reference/slides_categories.md, *.md   design guides per scenario
reference/design_system/     45 preset design systems (see its README index); default house style: 蒙牛风 (mengniu-green-gold-training)
scripts/export_pptx.py       local PPTD → PPTX renderer
scripts/data_to_chart.py     CSV/JSON/XLSX → PPTD chart element (type inference)
scripts/import_pptx.py       best-effort PPTX → PPTD importer
scripts/export_images.py     local PPTD → JPEG QA previews (with chart sketches)
scripts/lint_pptd.py         structural defect linter for QA
scripts/icon_catalog.py      embedded vector icon path data (503 icons)
scripts/charts.py            chart rendering (native + matplotlib fallback)
tests/                       unit + end-to-end tests
install.sh                   installs the skill into agent skill directories
```

## License

MIT — see [LICENSE](LICENSE). The PPTD format definition and design-system references originate from Moonshot AI's open-ppt-dsl / kimi PPT ecosystem.
