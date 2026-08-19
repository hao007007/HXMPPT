# Changelog

All notable changes to the HXMPPT skill are documented here.

## [2.9.0-branch] - dense MECHANISMS only (feature/dense-mechanisms)

Renderer/lint mechanisms salvaged from the rejected feature/dense-pages
exploration; no density presets or reference docs — visuals stay with
layout.md / design systems.

- **Renderer: `padding` / `cellPadding`** — explicit text-frame and table-cell
  insets (PowerPoint's fat defaults: 7.2pt l/r + 3.6pt t/b are the density
  killer). Accepts number | [v,h] | [t,h,b] | [t,r,b,l]; table-level
  cellPadding applies to all cells, per-cell padding wins.
- **Renderer: `fit: shrink`** — measures parsed runs (per-run sizes, actual
  line heights, CJK-aware widths) and scales the whole text down (min 50%)
  when it cannot fit the frame, also writing `a:normAutofit` so PowerPoint
  keeps auto-fitting on later edits. For uncontrolled-length text (AI
  summaries, verbatim quotes), not titles.
- **lint**: overflow estimation is now line-height aware (honors declared
  lineHeight instead of fixed 1.3), so dense 1.15-1.25 line heights no
  longer over-warn.
- Tests: 164 → 169.

## [2.8.0] - visual-effects upgrade (gradients, effects, native combos)

Element animations remain intentionally NOT implemented (user policy).

### Native rendering upgrades (previously warned/skipped)
- **Multi-stop + radial gradients** on shapes and text: full `gsLst` stop
  writing incl. per-stop alpha, circular `a:path` for radial; the QA preview
  interpolates multi-stop linear and approximates radial with concentric
  ellipses.
- **Shape effects**: `glow {color, radius}`, `softEdge {radius}`, and
  `reflection {strength}` — one combined effectLst per shape in strict
  CT_EffectList order (glow → outerShdw → reflection → softEdge). Also fixed
  a latent schema violation: effectLst is now written after `a:ln` where the
  shape-properties sequence requires it.
- **Text effects**: text gradient (gradFill in rPr), text outline
  (`outline {color, width}` → a:ln), text shadow/glow/softEdge on runs.
- **Speaker notes**: `notes` on a page exports to the notes slide, and
  `import_pptx.py` imports notes back.
- **Ordered-list marker styles** (`list-style-type`: decimal/lower-alpha/
  upper-alpha/lower-roman/upper-roman/none) and **multi-column text**
  (`content.columns` → bodyPr numCol).
- **Photo treatments**: `treatment {type: duotone|grayscale|blur|darken,
  color, strength}` in the shared PIL pipeline (preview matches export).

### Charts
- **Native bar+line combo with secondary axis**: line series are moved into
  a `c:lineChart` group inside the same plotArea via XML surgery
  (`yAxisIndex: 1` + two-entry `yAxis` list clones a hidden catAx + right
  valAx with crosses=max); any structural failure falls back to matplotlib
  as before. Verified by re-opening the file with python-pptx.
- Chart polish: series `trendline {type, period}` (PowerPoint computes the
  fit), `barGap`→overlap / `categoryGap`→gap_width mapping, donut
  `innerRadius`→`c:holeSize`, and single-series unstyled bars get
  vary-by-category coloring.
- **Theme-driven chart palettes**: explicit `chart1..chart8` theme tokens
  win; otherwise a theme with ≥3 brand tokens (primary/secondary/accent/
  seriesAlt…) cycles them; else the built-in default. Applies to native and
  matplotlib fallback charts.

### Slides & assets
- **19 more slide transitions** besides fade: push, wipe, cover, split,
  dissolve, zoom, circle, wheel, blinds, checker, comb, cut, diamond,
  newsflash, plus, pull, random-bar, strips, wedge (+ none); per-type
  validation generalized.
- **`reference/patterns.md`**: parameterized decoration library (dot grids,
  corner arcs, diagonal bands, concentric rings, radial glow blobs, photo
  scrims, title accent bars, hairline dividers, KPI plateaus, progress dots),
  three ready page recipes, and restraint rules; linked from SKILL.md.

Tests: 148 → 161, all green.

## [2.7.0] - 蒙牛风 built in as the default house style

- **New preset `work/mengniu-green-gold-training`（蒙牛风）**: the user's
  cross-project default PPT style, transcribed into the Signature System
  format (PART A corporate-training baseline + PART B signature) with
  concrete 960×540 geometry. Palette: brand deep green #00594B (≈60% visual
  weight) + matte gold split by surface (champagne #D9C08C on green,
  bronze #8C6D3F on white) + cream #FAFAF8 background; bright gold #D4A017
  explicitly banned. Per-page skeleton: top brand bar → deep-green title →
  gold takeaway badge (top-right) → white rounded content card with soft
  shadow → bottom green icon rail. Nine slide types (cover, section,
  agenda, content, data, KPI, quote, checkpoint, action) with exact bounds,
  a ready-to-copy PPTD theme-token block, a chart series order, and a
  density baseline (training body text 14-16px, no >2 consecutive
  text-only pages).
- **It is the DEFAULT**: SKILL.md self-directed design now defaults to
  mengniu-green-gold-training whenever the user does not name a style (the
  previous "never auto-pick a preset" rule keeps applying to every other
  preset); front-matter description announces the default.
- Catalog: design_system README + project README updated (44 → 45 presets).

## [2.6.0] - quality guardrails (layout baseline, structural lint, chart sketches)

- **New `reference/layout.md`** — the default 960×540 geometry system: page
  margins (48/40), title zone, 2/3/4-column grids with exact x-ranges, card
  component anatomy, icon sizing classes, YaHei type scale, standard chart
  bounds, density guardrails, and contrast floors. SKILL.md self-directed
  design now mandates snapping to these grids instead of inventing per-page
  coordinates (a direct fix for unstable self-directed layouts).
- **New `scripts/lint_pptd.py`** — structural defect linter (no eyes needed):
  ERROR on out-of-bounds elements (>16px), chart data problems (duplicate
  columns, row length, encode refs), and missing local images; WARN on
  marginal overhang, text-overflow risk (CJK-aware width estimation),
  text-on-text overlap (>30%), text/background contrast below 3:1 (WCAG
  luminance math), unknown icon names, degenerate elements, and mixed chart
  types that degrade to static images. Text/JSON report; exit 1 on errors.
  SKILL.md step5 now runs it before the visual checklist.
- **Chart sketches in QA previews** — `export_images.py` draws bar/line/area/
  pie/donut/scatter from the real `data.cols/rows` with resolved theme
  colors (grouped bars, polylines with markers, sliced pies with percentage
  labels and donut holes, scatter dots, legends, thinned axis labels), so the
  model can judge chart correctness in the overview image. Exotic types and
  mixed series keep the labeled placeholder.
- **SKILL.md**: new "Icons and charts usage" generation guidance (when each
  page must carry icons/charts, how to pick chart type by argument, style
  consistency rules); step5 renumbered with lint first.
- Tests: +15 (lint 12, chart sketches 3). Suite 107 → 122, all green.

## [2.5.0] - data files to charts

- New `scripts/data_to_chart.py`: reads **CSV / JSON / XLSX** (openpyxl
  auto-installed on demand, same opt-out as matplotlib), infers column
  semantics (numeric / categorical / date), and emits a ready-to-paste PPTD
  `elementType: chart` element with the recommended chart type plus the
  reasoning (`--json` exposes both).
- Recommendation heuristics: OHLC columns → candlestick; source/target/flow →
  sankey; parent/child hierarchy → treemap; dense two-category matrix →
  heatmap; time axis → line; two/three numerics → scatter/bubble; positive
  parts-of-a-whole (≤6) → pie; total/subtotal markers → waterfall; otherwise
  grouped bar. `--type` forces any of the 13 series types with automatic plan
  adaptation; `--x/--y/--title/--sheet/--max-rows` refine the output.
- Output hygiene: integral floats stay ints, bare quarters (Q1..Q4) count as
  categories (grouped bar, not fake time series), pie/donut roll >6 slices
  into 其他, bar aggregates >20 categories to top-19 + 其他, time series cap
  at --max-rows. Single-series charts reference theme tokens (`$primary`) so
  they inherit the deck palette.
- SKILL.md step3 gained a "Data files → charts" workflow (never retype data by
  hand; chart type follows the page's argument, not just the data shape).
- Tests: new `tests/test_data_to_chart.py` (22 cases — all 9 shape
  recommendations, JSON inputs, overrides, coercion, and round-trips that
  render the generated element through the real exporter). Suite 83 → 105.

## [2.4.0] - vector icon catalog

- **Icons are now native vector shapes**: a bundled catalog of 503 icon names
  (`scripts/icon_catalog.py`, Material Design Icons / Apache 2.0, path data
  embedded at development time — zero runtime network access) renders each icon
  as an editable PowerPoint freeform with fill/border/shadow/opacity honored and
  the aspect ratio always preserved (centered, never stretched).
- Lookup order: catalog → Font Awesome alias map (63 legacy FA-style names like
  `fas:heart`, `magnifying-glass` keep working, now upgraded to vectors) →
  legacy Unicode glyphs → rounded-rect placeholder with a warning. Optional
  `fas:`/`far:`/`mdi:` prefixes are stripped.
- Refactor: `_render_custom_shape` now delegates to a shared
  `_build_path_freeform` helper (with `preserve_aspect` mode); icons apply
  rotation/flip without resetting their aspect-preserved geometry.
- QA previews (`export_images.py`) draw real vector silhouettes for icons and
  custom SVG-path shapes via an even-odd XOR mask (hollows render as holes);
  the Unicode-glyph fallback remains for non-catalog names.
- Docs: new `reference/icons.md` catalog index (17 categories, aliases listed);
  `reference/pptd.md` icon section rewritten; README capability table updated.
- Tests: new `IconShapeTests` (resolution, catalog integrity, aspect-ratio
  property, fallback chain); suite 75 → 83, all green.

## [2.3.0] - font locked to Microsoft YaHei

- 微软雅黑 (Microsoft YaHei) is now the **only** font: `font_name()` is the
  single enforcement point and always returns it, so any `fontFamily` in the
  PPTD (or in design-system docs) is overridden at export time.
- East Asian typefaces are written explicitly (`a:ea` on every run, `c:ea` on
  chart fonts) so CJK glyphs render in YaHei instead of the viewer default.
- `reference/fonts.md` rewritten as the locked-font policy (hierarchy via
  size/weight/color/spacing, custom fonts disabled).
- SKILL.md content guideline #1 now mandates YaHei; Limitations documents the
  substitution behavior on machines without the font.
- Tests: `LockedFontTests` asserts YaHei in slide + chart XML and that Arial /
  Liter / Times New Roman never appear (75 tests total).

## [2.2.1] - gate hardening after a real test

A live session skipped the human gate and self-QA'd a draft. Fixes:

- New **"THE #1 RULE" block at the very top of SKILL.md**: draft → show → STOP,
  with the QA checklist explicitly locked behind human approval.
- step4 now says "**END YOUR TURN HERE — make no further tool calls this
  turn**" and lists the forbidden actions (self-QA, polishing, re-export,
  editing pages in the same turn).
- The tools themselves now remind the agent: `export_images.py` prints and
  returns a `HUMAN GATE` reminder in its JSON summary; `export_pptx.py`
  returns a `note` that a first draft must be shown to the human and wait.
- `install.sh` now creates symlinks (single source of truth at the desktop
  canonical copy) so every harness session always reads the latest version.

## [2.2.0] - draft-first workflow with a mandatory human gate

Reworked the production workflow in `SKILL.md` for speed and cheap failure
(user feedback: creation was too slow and self-QA wasted effort):

- **One round of questions max** (step2): batch everything, provide defaults,
  state assumptions in one line when the user doesn't answer, and proceed.
- **First draft in a single pass** (step3): all pages written in parallel
  batches; no self-iteration, no self-QA before the human sees it. The draft's
  job is to let the human judge storyline/structure/style.
- **Mandatory human review gate** (new step4): render the overview image +
  draft pptx, present them, and STOP. Verdicts: approve → final QA; concrete
  feedback → targeted edits on the mentioned pages only; wrong direction →
  regenerate from scratch (the user may switch model or instructions).
- **Final QA is a single pass for bugs only** (step5): overflow, out-of-bounds,
  missing images, garbled text — not taste. Taste was settled at the gate.
- Delivery renumbered to step6; front-matter description now announces the
  draft-first workflow so other sessions follow it.

## [2.1.0] - cold-review remediation

A two-agent independent review produced a prioritized backlog (`待改进.md`);
this release fixes every P0 and 12 of 14 P1 items from it.

### Fixed (P0 — wrong-output bugs)
- **Merged tables**: cells covered by `rowSpan`/`colSpan` are now skipped via a
  grid-cursor, so neighbors land at their real grid positions (was: content
  written into hidden spanned cells and lost).
- **Matplotlib fallback charts + LaTeX images** are placed at the exact
  declared `bounds` (was: native PNG size, ~44% oversize).
- **`fit: cover`** now upscales small images and never pads with black.
- **Negative image crop** (outset) pads with transparent pixels; the whole
  pipeline keeps alpha until the final write (`_flatten_if_opaque`).
- **PPTX → PPTD import exists**: new `scripts/import_pptx.py` (text/shapes/
  custom geometry/pictures/tables/connectors/rotation/background; charts,
  groups, animations, notes skipped with warnings). SKILL.md edit/template
  workflows now point at it.

### Fixed (P1 — spec conformance / silent degradation)
- `line` `curve: smooth` now follows the spec (endpoints passed through,
  middle points as cubic Bezier controls) instead of Catmull-Rom.
- area `stack: percent` → `AREA_STACKED_100`; `stream` warns and approximates.
- Chart orientation honors explicit `xAxis.type`/`yAxis.type`; axisLine and
  gridLine styling added.
- Implemented element `opacity` (shapes/lines/icons/images/text), text
  highlight (`backgroundColor`), `letterSpacing`, vertical `textDirection`;
  text gradient/shadow warn honestly.
- `shadow` renders a real `outerShdw` (blur/offset/color).
- ImageFill `opacity` and spec-default `fit: cover` honored.
- Table `BorderSpec` arrays (`[tb, lr]` / `[t, r, b, l]`, null edges) and
  `bodyStyles` alternating rows implemented.
- Mixed stacked+unstacked series degrade to the image fallback instead of
  dropping the chart.
- Sankey ribbons stack inside node columns (no more overlap).
- `requirements.txt` pins `python-pptx>=1.0.0` (the code uses 1.0 APIs).
- Rich-text: unclosed inline tags no longer leak past `</p>`; inter-paragraph
  whitespace from block scalars no longer becomes a run.
- `safe_project_path` resolves the root (macOS `/var` → `/private/var`
  symlink made legit paths look like escapes).
- Network wording fixed: only remote images referenced in the deck are
  downloaded, with URL-hash caching, a User-Agent, a 50 MB cap, and PEP 668
  guidance in the install error.

### Docs / packaging
- SKILL.md/README rewritten to match reality (chart support, import tool,
  step0/step5 consistency, 44 design systems, Windows note for install.sh).
- `.gitignore` added; stale `__pycache__` removed.
- Test suite: 46 → 73 tests (image pipeline, merged tables, chart sizing,
  shadows, lines, path safety, pptx round-trip, per-type chart smoke tests
  for all 13 chart types, fallback/validation/failure paths).

## [2.0.0] - local-first rewrite, hardened

- Rich-text inline-style reset; 8-digit hex alpha; dense Bezier/arc sampling
  with multi-contour freeforms; multi-point lines; image fills on shapes via
  blipFill; icon glyph fallbacks; venv-aware auto-install; native charts for
  bar/line/area/scatter/bubble/pie/radar + matplotlib fallback for exotic
  types; LaTeX mathtext; packaging files; design-system catalog index.

## [1.0.0] - local exporter baseline

- PPTD → PPTX local rendering; fade transition injection with CT_Slide order
  validation; Pillow QA previews.
