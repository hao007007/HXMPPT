# Co.PPT Navy Strategy · Consulting STYLE DESIGN SYSTEM

> 来源:小红书账号「Co.PPT」(小红书号 95870342942)发布的麦肯锡风 Navy Blue 商业战略模板系列笔记(《不用力过猛,但高级感拉满的PPT》《这才是排版底层逻辑》《尝试用麦肯锡风格做复杂页面》等,样本图存于 CoPPT skill 的 `reference/style-samples/`)。

## PART A — Category Baseline (Universal Minimum Standard)

Professional, information-dense consulting presentations benchmarked against the style of leading strategy consulting firms (McKinsey/BCG/Bain), with a premium editorial aesthetic.

Content and Layout:
1. Rich data visualization: fill slides with precise charts (single-series and two-tone columns, benchmark bar charts, timelines, line-over-column combos) and structured tables with complete row-and-column headers.
2. Structured frameworks: swimlane process maps, chevron phase strips, "strategy house/pillar" diagrams, 2×2 matrices — built with fine crisp vector lines, not stacked color blocks.
3. High information density: 2–3 content modules per slide separated by whitespace and hairline rules, resembling real consulting deliverables rather than cover-like slides.

Visual Style:
1. Aesthetic: clean white slides, authoritative navy anchors, generous but purposeful whitespace inside light panels.
2. Typography: bold heavy titles; chart labels and numerals in the same sans family (export pipeline locks all fonts to 微软雅黑, express hierarchy with size/weight/color only).
3. Color palette: white background; deep navy as the single dominant hue; one light steel-blue tint for secondary series and panels; grayscale for neutrals; red strictly as annotation accent.
4. Graphics: thin borders, dashed annotation frames, square corners (no rounded cards unless the source uses a speech-bubble callout).

Structure and Discipline:
1. Every content-slide title is a complete assertion (action title), followed by a one-line gray subtitle stating scope/assumption, sitting on a thin bottom rule.
2. Parallel evidence appears in 2–3 labeled modules ("Concept | Data", "Key assumptions | Chart | Implication"), each module with its own bold navy module heading.
3. Chart annotation discipline: values labeled directly on marks; deltas shown as boxed callouts ("+21%") connected with elbow/dashed arrows; assumptions and caveats go in dashed-border boxes; sources sit at the bottom and may be emphasized with a hand-drawn red oval.
4. Numbers always carry units and time ranges; benchmarks compare "us vs competitors" with our bar highlighted in the accent color.
5. Open with a cover using the signature header; close with a synthesis/next-steps slide reusing the same header system.

**Title Read-Through Test**: reading only the action titles in sequence must tell the complete story.

### Global Prohibitions (AI Default Patterns · Mandatory)

1. Do not use rounded-corner cards, gradients, glows, or glassmorphism — this system is square-cornered, flat, print-grade.
2. Do not introduce extra hues (purple/green/orange charts). The only sanctioned accent outside the navy family is annotation red #C00000.
3. Do not leave a content region empty; every module box must carry real content.
4. Do not rely on legends when a label can sit directly on the mark.
5. Do not center body text; left-align nearly everything (module headings, chart titles may center as in source).

## PART B — Signature System (Distinctive Template Signature; This Section Overrides PART A in Case of Conflict)

One-line style signature: 深藏青麦肯锡式行动标题 + 白底浅蓝面板 + 虚线标注框与椭圆红色批注,巨大浅灰水印词压在页首背景,整体是"可打印的咨询报告"质感。

【Color Palette】
Area discipline: navy only for titles/deep bars/table headers/step blocks; mid blue only for emphasis bars/highlight cells/tags AND all growth/emphasis numerals ("+7.8%", "创新高" — mid blue bold, never red text); light steel only for secondary series/tints and KPI dashed-box borders; panel blue only as module background wash; red only for the page's single hand-drawn annotation (circled source note or one critical callout oval) — one red element per slide, never as a text color.
- Background `#FFFFFF` (slide); canvas behind poster-style exports `#F2F2F2`
- Primary navy `#1F3864` (titles, deep bars, table header fill, step chips, watermark text at low alpha)
- Mid blue `#2E5F9E` (emphasis series, selected bar, "Strategy" corner tag fill, diagram step fill)
- Light steel `#8FAADC` (secondary series, comparison bars, light diagram fills)
- Panel wash `#EDF2F9` (module background panels, assumption boxes fill)
- Body text `#333333`; secondary gray `#7F7F7F` (subtitles, axis labels, footnotes); hairline `#D9D9D9`
- Annotation red `#C00000` (the page's single red element: hand-drawn oval around the source note or one critical callout; never used as a text or fill color)
- Table banding: header row navy fill + white bold text; body rows alternate white / `#F2F6FB`
≤2 chromatic families per slide (navy family + red accents); never use red as a fill area.

【Layout Skeleton】
16:9, 960×540 pt. Every content slide uses the same signature header, top→bottom:
1. **Watermark**: one giant word (the deck theme, e.g. "STRATEGY") anchored top-right and intentionally cropped by the top/right edges, behind all content. Implement as text with an alpha HEX8 color (e.g. `#1F386424`, ~14% navy) — do NOT rely on the element `opacity` field, which the QA preview ignores; the PPTX renders the alpha correctly.
2. **Corner tag**: implement as TWO stacked elements at identical bounds — a square-cornered `rect` shape filled mid blue (≈56–80 × 16 pt, widen with text length) plus a text element overlaid on top (white 9 pt bold, centered, `wrap: false`) naming the module ("Strategy"/"2026 中期业绩"), floating at the title's top-right, slightly above the title baseline. Never fake the chip with the text's `backgroundColor` field — the QA previewer does not render text background color and the label vanishes; only the rect + white-text overlay survives both preview and export.
3. **Action title**: bold navy, 22–26 pt, one or two lines, left margin 48 pt, width ≈ 70% (never under the watermark's brightest zone conflict — title z-order above watermark).
4. **Subtitle**: gray 10–11 pt single line under the title, followed by a 0.75 pt hairline rule across the content width; a short 24 pt navy tick sits at the rule's left end.
5. **Byline**: " @CO.PPT" gray 8 pt at top-right (replace with the user's brand or omit when user requests).
6. **Content zone** (y ≈ 120→480): 2–3 modules separated by 16–24 pt gutters; columns are collinear with the page margins — left column starts at x = 48, right column ends at x = 912 (same 48 pt margin origin as the header rule above). Each module = bold navy module heading (13 pt) + a full-column-width navy rule directly beneath it (rect shape, 1.5 pt high, y ≈ heading bottom + 1 pt — every module gets this line) + content.
7. **Footer**: source/footnote line bottom-left in gray italic 8 pt (optionally wrapped by a red hand-drawn ellipse); page number bottom-right.

【Typography】
All text 微软雅黑 (pipeline lock). Hierarchy: action title 24 pt bold; module heading 13 pt bold; body 10 pt; chart labels 8–9 pt; KPI numerals 20–28 pt bold navy; subtitle/footnote 9–10 pt regular gray. Emphasis inside body via bold navy or red underline, never via color fills.

【Chart Language】
Chart-wide rules (loop-validated): `legend: {show: false}` whenever a label can sit directly on the mark — never explain bars through a legend; label values straight on bar/column tops via `dataLabels: {show: true, content: value, numberFormat: "0.0", fontSize: 8, color: "$navy"}`; frame every chart block with `border: {style: solid, width: 0.75, color: "$hairline"}` for the print-grade feel; delta/insight annotations are a white-fill rect with a 1 pt dashed navy border, tied to the target bar by a dashed leader line (1 pt navy, arrow at the bar end).
- **Benchmark column chart** (signature): gray/navy competitor bars with our bar highlighted (see bar-fill boundary below), % axis left, "+21%" delta callout built per the chart-wide rules above.
- **Bar-fill boundary (technical)**: bar-type series accept ONE fill color — per-bar fill arrays are honored only by pie/sunburst/sankey. To spotlight "our bar": split into two series over the same categories with `null` placeholders in the opposite slots, or keep all bars navy and mark ours with the dashed callout box + leader line.
- **Two-tone paired columns**: navy + light steel pairs (Conservative vs actual), red oval annotating the key pair, dashed trend arc across groups.
- **Horizontal bar ranking**: long navy bars for top factors, short light bars below, values at bar ends, dashed leader to a dashed-border insight box on the right.
- **Timeline/Gantt**: light gray row bands, phase blocks in navy/mid blue/light steel with small white step labels, milestone gates beneath; right rail = checkmark summary box.
- **Chevron process**: outlined square-cornered chevrons with navy fill for the active step; numbered circles (navy outline) for stages.
- **Strategy house/pillars**: navy pediment + five labeled columns, dashed "Purpose and vision" ghost box above, bullet definitions on the right.
- **KPI dashes**: 2–4 dashed-border boxes in a row/grid, huge navy numeral (20–28 pt bold) + mid blue growth/emphasis word + small gray caption each. One unified box recipe per page: white fill + 1 pt dashed steel border (`border: {style: dash, width: 1, color: "$steel"}`) — never mix panel-wash fills or navy dashes into KPI boxes; supplementary fact/assumption boxes may keep panel wash + gray dash, but KPI boxes never vary.
- Tables: navy header row, thin row rules, banded fills; key column emphasized with bold navy text.

【Signature Components】
- **Dashed annotation frames**: assumptions, caveats, and insight boxes always use 1 pt dashed navy/gray borders on panel wash fill — the most recognizable Co.PPT tell.
- **Red hand-drawn emphasis**: source notes or critical numbers circled with a 1.5 pt red ellipse outline (slightly oversized to feel hand-drawn) — this ellipse is the page's ONLY red element; growth/emphasis numbers never join it in red (they run mid blue bold).
- **Quote bubbles**: light steel fill, torn-paper/speech-bubble silhouette, navy quotation text (use rectangle + triangle tail approximation).
- **Stepped side rail**: left vertical labels ("Option A & B"/"Option C") as gray chips aligned to their module rows.
- **Avatar/role chips**: navy square icon chip + bold navy name + hairline-framed chart panel (used for group-by-role comparisons).
- **"So-what" band**: full-width light gray strip at the bottom of dense slides with one navy bold takeaway sentence, mirroring the source's red-oval takeaway.

【Prohibited】
No rounded cards, shadows, gradients, icon-decorated KPI tiles, or emoji. Red budget: exactly ONE red element per slide — the hand-drawn ellipse annotation; never set any text in red, growth/emphasis numerals are mid blue bold. Never implement the corner tag or any chip as a text `backgroundColor` (QA preview drops text background color — build rect shape + white text overlay). Never color a bar chart per bar with a fill array (works only for pie/sunburst/sankey). Never replace the action title with a topic label ("Overview", "Introduction" are forbidden as titles). Never drop the hairline rule under the subtitle or the 1.5 pt navy rule under a module heading — both are part of the signature.

【Slide Types and Layouts】
- **Concept|Data slide**｜strategy expansion/plan argument｜left module 45% (concept + KPI dashes + ▶ potential line) + right module 55% (module heading + benchmark chart)｜1 chart + 3 KPI boxes.
- **Evidence slide**｜root-cause/factor analysis｜left bar ranking 55% + right quote stack 40% (3–5 speech bubbles)｜dashed insight box bridging both.
- **Process/responsibility matrix**｜end-to-end process + ownership｜left chevron steps 20% + 3–4 responsibility columns, cost column emphasized in bold navy｜6–8 steps.
- **Phased roadmap**｜3 phases × workstreams｜column headers with icons + phase blocks + bottom bullet rows｜3 columns × 3–4 rows.
- **Framework slide**｜strategy house / 2×2 / prioritization｜graphic 55–65% + right definitions 35–45%.
- **Before/after KPI slide**｜levers & savings｜left paired columns + right lever table with dashed savings boxes and total chip.

【Density Baseline】
Content slides carry 2–3 modules; charts have 5–12 marks with direct labels; tables 3–6 rows; quote stacks 3–5 bubbles; every slide passes the action-title read-through test. Whitespace concentrates in gutters and the header rule zone, not inside modules.
