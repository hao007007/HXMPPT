# Changelog

All notable changes to the HXMPPT skill are documented here.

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
