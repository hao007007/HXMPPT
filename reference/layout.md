# Layout geometry system (960×540 canvas)

Concrete numbers for PPTD pages so self-directed designs stop re-inventing
geometry per run. Units are px on the default 16:9 canvas (`size: [960, 540]`,
1px = 1pt). When a design system (`reference/design_system/`) or a template
specifies its own geometry, THAT wins; this file is the default baseline for
self-directed design and the fallback when nothing else is specified.

## Page anatomy

```text
0        48                                          912      960
 +--------+--------------------------------------------+--------+
 |        |  TITLE ZONE  y: 36..92   (title 28-32px)  |        |
 |  40    |  subtitle     y: 96..124 (14-16px, muted) |        |
 |        |  divider line y: 132 (optional, 1px)      |        |
 |        +--------------------------------------------+        |
 |        |                                            |        |
 |        |  CONTENT ZONE   y: 140..500                |   40   |
 |        |  (grids below)                             |        |
 |        |                                            |        |
 +--------+--------------------------------------------+--------+
          | page number  912..936 x 506..526           |
          +--------------------------------------------- 540
```

- **Margins**: 48px left/right, 40px top/bottom. Content area = 864×360.
- **Cover / section-divider pages** may ignore the grid; keep the focal block
  inside the center safe area (120..840 × 80..460) so nothing is cropped by
  projectors or screen-share chrome.
- **Page number** (if the design uses one): bottom-right, 24px box at
  (912, 506), 10-11px font, muted color.

## Column grids (inside the content zone)

| Grid | Column x-ranges (width 272 etc.) | Gutter | Typical use |
|---|---|---|---|
| 2-col | 48..468, 492..912 (420 each) | 24 | text + chart, two cards |
| 3-col | 48..320, 344..616, 640..912 (272 each) | 24 | three cards, KPI row |
| 4-col | 48..246, 270..468, 492..690, 714..912 (198 each) | 24 | four cards, KPI row |
| 6-col (span 2/3) | 48..320, 344..616, 640..912 same as 3-col | 24 | asymmetric emphasis |

Rules:
- Elements SNAP to grid columns; never eyeball x positions between them.
- Vertical rhythm between rows: 24px. First row starts at y=140.
- Full-width element: 48..912 (864 wide).

## Card component (roundRect)

```text
 +-- 20 padding --------------------------------+
 | [icon 36..40]  CARD TITLE (15-17px bold)     |  header row h≈44
 |-----------------------------------------------|
 | body text 12.5-14px, line spacing 1.35        |  content
 | max ~5 lines or ~110 chars per block          |
 +-----------------------------------------------+
```

- Corner radius 8-12 (one value per deck); card gap 24 (matches gutter).
- Icon in header: 36-40px, top-left, `fill: $primary` or per-category color.
- Height derives from content: header 44 + lines × (fontSize × 1.35) + 2×20.

## Icon sizing standard

| Placement | Size (bounds) | Notes |
|---|---|---|
| Inline with a sentence | 20-24 | vertically centered on the text line |
| Card header | 32-40 | one per card, one color family |
| KPI / metric block | 40-48 | beside the big number |
| Section divider / cover | 48-64 | sparing, 1-2 per page max |
| List bullet replacement | 20 | aligned to first text line |

Icons are vector shapes (`reference/icons.md`): pick ONE category family per
deck and keep every icon the same size class on the same page.

## Type scale (微软雅黑, hierarchy via size/weight/color only)

| Role | Size | Weight | Notes |
|---|---|---|---|
| Page title | 28-32 | bold | one per page, title zone |
| Section/divider title | 20-24 | bold | cover pages may go 40-56 |
| Card title | 15-17 | bold | |
| Body | 12.5-14 | regular | line spacing 1.3-1.45 |
| Caption / footnote / axis labels | 10-11 | regular | muted color |
| Big number (KPI) | 40-56 | bold | with 11px unit suffix |

- Minimum font size anywhere: 10px. Smaller is unreadable when projected.
- Paragraph spacing 8-12 within a block, 16-24 between blocks.

## Chart standard sizes

| Placement | bounds (x, y, w, h) | Notes |
|---|---|---|
| Half-width | (48, 150, 420, 300) or (492, 150, 420, 300) | side text carries the interpretation |
| Full-width | (48, 150, 864, 320) | one chart = one message |
| Compact inline | (card x+20, y+56, card w-40, 160-200) | inside a 3/4-col card |

- Chart title 14-16px; axis labels 10-11px; at most 6-8 x labels visible
  (thin out labels rather than shrinking the font).
- One chart per page unless comparing two views of the same subject.

## Density guardrails

- Body page: **3-7 top-level blocks** (cards/columns/chart+text groups).
- One text block ≤ ~110 characters; if longer, split or move to a table.
- Keep ≥ 25% of the content zone visually empty (whitespace is a feature).
- 60%+ of the content zone should carry meaningful text/figures/tables.

## Alignment & contrast

- Left-align body text on the grid; center only covers/dividers/big numbers.
- Numbers in tables: right-aligned; headers: left-aligned with the text.
- Text↔background contrast ≥ 4.5:1 (WCAG AA); large text (≥24px) ≥ 3:1.
  Check pairs: text vs page background AND text vs the card fill behind it.
