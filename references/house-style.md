# SIBC House Style

Distilled from five past SIBC decks, all kept in `references/decks/` (see its README): the Morgan
Stanley Crocs/Wolverine deck ("Crocadialed") and four Goldman Sachs Strategic Advisory decks
(BellRing "Deck_vFF", VSE, and two Warby Parker decks). **Crocadialed and Deck_vFF are the house
favorites; when in doubt, copy what they do.** Images of every slide are in
`references/decks/slides/<deck>/sNN.jpg` for side-by-side checks, and `references/company-overview-patterns.md`
is a measured study of the company overview slide.

## Contents
1. What the template controls vs. what never changes
2. Slide anatomy (measurements)
3. Writing rules
4. Numbers
5. Charts
6. Tables, boxes and callouts
7. Color use
8. Speaker notes
9. Standard storyline
10. Known templates
11. When the guide and the finished slides disagree
12. Density: fill the slide

## 1. What the template controls vs. what never changes

Every SIBC project uses the partner firm's template, so the look changes from project to
project. The structure does not.

The **template** decides: font family (Arial for Morgan Stanley, Garamond for Goldman),
exact title and takeaway sizes, colors, logos, header and footer furniture, the date tag
("SPRING 2026"), whether charts show a y-axis, and whether sources are italic.

Templates usually carry their own formatting guide in a text box parked just off the edge of
the slide master, sometimes with numbered color swatches. `inspect_template.py` prints it.
That guide wins over this file for anything it covers.

The **house style** (this file) never changes: the slide anatomy, the writing rules, the chart
rules, the number conventions and the storyline.

## 2. Slide anatomy

All SIBC decks so far are **4:3 (10" x 7.5")**. Positions below are for 4:3.

| Element | Where | Style |
|---|---|---|
| Slide title ("slide name") | top left, about y 0.3 to 0.6 | 20 to 22pt bold, black |
| Takeaway line | directly under the title | one sentence, 10 to 12pt bold, never italic |
| Section header | top of each content block | 12pt bold noun phrase, thin 1pt black rule directly under it spanning the block |
| Body text | under headers | 10pt (8 to 10 allowed in dense areas), key phrase bolded |
| Sources | bottom left, next to the school logo, about y 7.1 | "Sources: A, B, C", 8pt (6 to 8) |
| Page number | bottom right | template placeholder |

Grid: side margins match the title's left edge (0.25" Morgan Stanley, 0.16" Goldman).
Content runs from about y 1.35 to 6.85. Two columns are the default (each 4.63" wide with a
0.24" gap at 0.25" margins). Three columns or a wide-left/narrow-right split (for example
68/32 for a chart plus comments) are also common. Content blocks stack inside a column, each
starting with a section header. Leave about 0.1" between a block's content and the next header.

Header text is inset about 0.1" so it lines up with the title text above; the rule starts at
the block's left edge.

**Every column runs from the takeaway down to the footer.** SIBC slides have almost no empty
space: the lowest content on a typical past slide ends within 0.1" of the footer. See section
12 for the numbers and how to get there.

## 3. Writing rules

- **Titles are short labels**, not sentences: "CROX Company Overview", "WWW Comps. Summary",
  "Football Field", "Pro Forma Impact". Put the ticker or company short name first when the
  slide is about one company.
- **The takeaway is the so-what** in one full sentence that **runs most of the way across the
  page** (the builder widens the takeaway line to the full content width and warns when a
  takeaway fills less than about three quarters of it): roughly 110 to 150 characters in the
  Morgan Stanley template, a little more in Garamond templates. One line, two at most: "Crocs has
  a structured approach with debt and has shown a heightened ability to generate free cash flow
  to fund buybacks". A reader who only reads titles and takeaways should get the whole story.
  You can pass a list of versions (`content_slide(title, [long, shorter, ...])`) and the builder
  uses the longest that fits on one line in that template.
- **Section headers are noun phrases with units in parentheses**: "Revenue ($bn)",
  "Revenue by Region ($bn)", "Key Financials", "Leverage Analysis". Units go here, never in a
  chart title.
- **Bullets**: 3 to 5 per block, each one or two lines. Bold the key phrase or number in
  every bullet ("One of the **largest footwear retailers** in the U.S."). No period at the end.
  Be specific: numbers, years, names.
- **Company Snapshot rotates between icon rows and bullets** across the company overviews in a
  deck (the first overview uses icons, the next bullets, and so on), so consecutive overviews don't
  look identical. With icons, keep each row to one line.
- **Icon lists instead of bullets** on some blocks: Company Snapshot, Key Industry Trends,
  Strategic Rationale, "Why this deal". A white icon in a primary-color circle (0.34"), text
  beside it, 3 to 5 rows, each row one idea with its key phrase in bold (`icons=` in
  `stack()`, or `icon_list()`). Keep plain bullets for dense text blocks, bios and comments.
  Don't use icons on every block of a slide; one icon block per slide is the norm.
- **Executive summary**: every row's bullets must stay within the height of its label box.
  `summary_rows()` measures the text, tightens spacing and then drops to 9pt before it ever
  lets text spill; if it still warns, cut words.
- Use default bullets from the template. Sub-bullets are rare. **Bullet spacing follows the
  template**: 6pt after each bullet in Morgan Stanley decks, 0pt in the Goldman decks (learned
  into the profile as `bullet_space_after`).
- **Company overview exception**: its takeaway line *identifies* the company rather than arguing
  ("Crocs, Inc. (NASDAQ: CROX) is a leading footwear brand based in Broomfield, CO. with a
  portfolio of brands…"), sometimes with a second sentence giving the project angle. All 9 company
  overviews in the reference decks do this.
- Plain words. Avoid filler like "robust", "leverage synergies", "best-in-class" unless it is a
  quote.

## 4. Numbers

- Years: historicals end in **A**, forecasts in **E** (2024A, 2026E). LTM and NTM are fine.
- Negatives in parentheses: (0.1), ($12.3), (4.5%). Never a minus sign in tables or labels.
- Multiples: one decimal and an x (5.7x, 12.0x).
- Percentages: one decimal in tables and labels (21.0%), none in big callouts if cleaner.
- Thousands separators always ($1,299).
- Units live in the header: ($mm), ($bn), ($ per share).
- Morgan Stanley template: zeros show as "- -", and dollar amounts drop decimals where the
  unit allows it ($499mm, not $499.2mm), except billions ($6.4bn).
- Goldman templates: 1 decimal point on figures and data labels.
- Timelines and stock charts end at the current month.

## 5. Charts

**Excel first.** Every chart's data goes into Excel before it goes into PowerPoint. In past
decks the team pasted charts linked to workbooks in their own Downloads folders, which breaks
the moment anyone else edits the deck. The builder instead makes native PowerPoint charts with
the data embedded (right-click, Edit Data opens it in Excel) and also writes an Excel
**chart book** with one sheet per chart. Never paste a chart as an image unless PowerPoint has
no native form for it.

Exact chart spec, taken from the chart XML of the Morgan Stanley Crocs deck (the best charts
SIBC has made) and checked against the Goldman decks. The builder applies all of it by default.

**All charts**
- No chart title inside the chart. The section header above it is the title, with units.
- No gridlines, no chart border, no plot fill. Text in the deck font, black.
- Label size: 9pt in Morgan Stanley decks, 10pt in Goldman decks (the template's chart size).
- Legend only for 2+ series, at the bottom, same size as the labels, no border.

**Bar and column charts**
- Solid fill, no outline on bars.
- Data label above each bar, regular weight, black.
- No value axis (both firms' finished bar charts hide it, even where a written guide asks for
  one). Category axis: thin 0.75pt black line, no tick marks.
- Gap width 120 with a -27 overlap for paired bars (a small gap inside each pair); 100 for
  a single series.
- **Revenue charts show 3 actual years and 3 estimate years** (e.g. 2023A–2025A, 2026E–2028E).
  Estimates come from consensus or the team model, never invented; a year without a source is left
  off the chart (not drawn as zero) and listed as a gap.
- **The margin line runs through every bar, estimates included.** Where no consensus margin exists,
  the estimate is derived (consensus operating income + D&A held flat) or held flat from the prior
  year. It's labeled an assumption in the run report for the team to confirm or replace with the model.
- Single series: estimate years (E) in a **solid, slightly different shade**: the template's
  `palette.estimate` (Crocadialed: navy actuals, blue 1D4FA3 estimates; Deck_vFF: red BF0B0E,
  bright red EF3F43), otherwise the bar color 35% lighter. v1 used 50% transparency.
- Paired **Street vs. Management**: navy 002060 and teal 3AC3A4 in Morgan Stanley decks (the
  template's primary and secondary elsewhere), estimates not faded. Above each bar, a
  **dashed rounded growth box** (1.5pt dash in the bar's color, bold 10pt black text) with
  the growth rate or margin; **CAGR labels** top left in each series' color, bold 10pt; a
  **dashed gray-blue line** (7E91AC, 1.5pt) between the last actual year and the first
  estimate. Use `growth=`, `cagr=`, `divider_after=`.
- Stacked: white labels centered in each segment; no label on segments under ~12% of the
  column (the builder hides them).
- Horizontal bars: same rules, labels at the bar end.

**Pie and doughnut charts**
- **Doughnuts (default): legend layout**, as on Crocadialed s6 and Deck_vFF s5. The legend sits
  on the left (colored square plus category), percentages are inside the slices in white bold
  (none on slivers under 5%), there's an optional total in the hole, and the circle is as tall as
  its block. The builder does this unless told otherwise (`pie_labels='outside'` on `d.chart()`,
  or `pie_labels` in the profile).
- **Pies (default): outside labels.** No legend. Each slice is labeled outside the circle: the category name in black on top
  and the value (or percent) underneath in **bold, in the same color as its slice**.
- Thin white lines between slices. Doughnut hole 55%, with an optional center label
  ("2025 Revenue:" / "**$4.0bn**"). The label must sit fully inside the hole, never touching
  the ring: the builder checks it against the hole's circle, steps down to 9pt then 8pt, and
  leaves it out (with a warning) if it still doesn't fit.
- **Make the circle as big as its section allows.** The builder rotates each pie to the start
  angle that leaves the most room, puts labels where there is space, and keeps every label
  about 0.1" clear of the circle. In a wide, short section, put 2 to 3 dotted callouts beside
  the pie (`chart_with_callouts`) rather than leaving side space empty.
- Order slices largest first so the small ones don't crowd each other.
- The chart and its labels are grouped, so they move together.

**Line charts**
- 2.25pt line, no markers, labels above key points. Stock charts: 1.75pt daily line with the
  price axis kept (see slide patterns).

**Bar plus line combos** (revenue and EBITDA margin; the reference chart the team signed off on)
- **Both axes show**: values on the left ("$16,000" style, round steps like $4,000), margin on
  the right in 10% steps ("60%"), zero shown as "-" on both. No gridlines, no axis lines.
- **No data labels** on bars or line; the axes carry the numbers. No legend (the section header
  names both series, e.g. "Revenue ($mm) and EBITDA Margin").
- Bars: actual years solid, estimate years lighter (same color at 50%), thinner bars (gap 150).
- **Margin line**: thick (3pt) gray, no markers, running **through the bars**. The right axis is
  scaled so each margin point sits inside its bar (at most 90% of the way up), except bars too
  short to hold it, which the line may pass over.
- **Two CAGR arrows above the bars**: one across the actual years (solid color, CAGR from the
  first to the last actual year) and one across the estimate years (lighter color, CAGR from the
  last actual year to the last estimate). Each arrow **starts at the center of the period's first
  bar and ends at the center of its last bar**, just above the bar tops, so it is angled with the
  growth. Its label ("9.7% CAGR", 10pt, arrow color) is **rotated to the same angle and sits right
  on top of the arrow**. The left axis gets only the headroom the arrows need, so there is little
  white space above the bars.
- Options: `cagr_arrows=False` to drop the arrows, `cagr_arrows=['9.7% CAGR', '6.5% CAGR']` to
  set the labels yourself, `line_color=` to change the gray.

Template-specific:
- Morgan Stanley: navy, teal, blue, gray palette; 9pt chart text.
- Goldman: the client's brand palette; 10pt chart text.

## 6. Tables, boxes and callouts

- **Tables**: header row filled with the primary color, white bold centered text; body rows in
  light gray bands; row labels left-aligned and bold; numbers right-aligned. A one-cell header
  over a two-column table spans both columns ("Long-Term Solvency").
- **Dotted boxes are for callouts and takeaways only**: the short note beside or under a chart
  that explains it. Never put a dotted box around bullet points, around a block of text, or
  around each metric; the frames and their padding waste space (Team Paris and Team Aray
  never box their bullets).
- **Key metrics / Key Financials** follow the template. **Morgan Stanley (Crocadialed): 2×2
  dashed stat boxes**, "AV: $6.4bn", "LTM AV/EBITDA: 5.7x", "Debt/Equity: 1.25x", "Unlevered FCF:
  $499.2mm" (`boxes=` in `stack()`, per_row=2). **Goldman:** a compact metrics table: two label/value pairs per row,
  light gray rows, label on the left in regular text, the value right-aligned in bold in the
  brand color (`metrics=` in `stack()`). Four to six metrics fit in about 0.55" to 0.8" of a
  half-width column. No boxes around metrics. (`stats=`, big numbers with small labels, is
  available for a single hero figure or two, not for a block of financials.)
- **Takeaway and callout boxes next to, under or beside a chart are always dotted boxes**, in
  the template's own dotted style (learned from its finished slides: black 1pt dash for
  Morgan Stanley, a 1pt long dash in the brand color for Goldman). 2 to 4 lines of 10pt text,
  centered, one key phrase in bold. Each box is **sized to its text**, not stretched to fill
  the section; the chart beside it takes the rest of the width. Use `takeaway=` in `stack()`
  or `chart_with_callouts()`.
- Stock chart annotations are the one exception: thin solid black boxes inside the chart,
  tied to their dates by a thin line in the line's color (as in the Crocs deck). All callouts
  are the same font size. Each sits **straight above or below its date** (or close to it) in the
  open space, so its line is short and nearly vertical. **A callout never covers the price line,
  another callout, or another callout's line, and no two lines cross.** In a crowded stretch the
  builder tries a narrower or wider box; if nothing works it leaves the event out and says so.
  Shorten that callout or drop a nearby one.
- Management and bio blocks are plain bullets under a section header (no frame).
- **Filled label boxes** (primary fill, white bold text): row labels on comparison slides and
  executive summaries ("Company Overview", "Valuation", "Recommendation").
- **Timeline styles**: four are available, chosen per timeline (`style=` on `d.timeline()`, or `style` in a
  `stack()` timeline block) or by the profile's `timeline_style` default:
  `line` (the v1 original, below), `arrow` (Crocadialed s6), `arrow_callouts` (Deck_vFF s8: a notched
  arrow with the dates in white italic and dashed "Title: text" boxes alternating above and below) and
  `milestones` (Team Aray s7: dots on an arrow line, each date beside its dot and a rounded dashed box
  with a bold title). The two callout styles need about 2.3" or more of height; give events a
  short `title`.
- **Timelines, Morgan Stanley style** (Crocadialed s6, `timeline_style: "arrow"` in the profile):
  a filled arrow band in the primary color with the dates in white, each event's text centered
  under its date, and logos under the text. More compact than the line style, so it leaves no
  empty band above the dates.
- **Timelines, Goldman style** (`timeline_style: "line"`, the default): a thin horizontal line in the primary color with short vertical end caps, a
  filled dot for each event spaced evenly along it, and a short tick through each dot toward
  its text and its logo. Text alternates below and above the line: the date in italics and a
  bold one-line description (who did what, with the deal size). Each event's logo sits on the
  opposite side of the same dot, so text and logos alternate along each side. Without logos,
  every event puts its date above the dot and its description below, so both sides of the
  line are used and the timeline is only as tall as its text. Use `timeline=` in `stack()`.

## 7. Color use

- **Primary** (the template's darkest brand color: navy 0F213F for Morgan Stanley, red BF0B0E
  for BellRing, navy 23336B for VSE, navy 002060 for Warby Parker): table headers, filled
  labels, divider boxes, main series.
- **Secondary** (teal 3AC3A4 for Morgan Stanley, lighter red/blue for Goldman): second series,
  lines, highlights.
- Estimates use a tint of the actuals' color.
- Text is black. White only on filled shapes.
- Green and red only for good and bad (up and down), never decoration.
- Pull colors from the template (swatches or the colors its slides already use). Never invent
  a palette.

## 8. Speaker notes

Morgan Stanley's guide asks for speaker notes on the most important parts of each slide. Write
2 to 4 sentences per content slide: the point of the slide and the one number to remember.
Do it for every template; it helps the presenters.

## 9. Standard storyline

Most SIBC strategic advisory decks follow this order:

1. Title slide (project, school and council, date)
2. Team introduction (photo, name, class year, major, hometown, hall)
3. Table of contents or executive summary
4. Company overview (snapshot, key financials, revenue mix, management, timeline)
5. Segment or brand overview, business model, evolution, annotated stock chart
6. Industry overview and trends
7. Strategic considerations or reasons to pursue alternatives
8. Valuation: football field, DCF, comps, precedents, operating cases (Street vs Management)
9. Strategic alternatives (M&A, minority stake, LBO, equity or debt raise), each with a
   "why" and "why not"
10. Final recommendation and pro forma impact, integration or 5 year plan
11. Thank you
12. Appendix: financial statements, full DCF, WACC, comps and precedent tables, sensitivity
    matrices, backup slides

Section dividers ("II. Industry and Company Overviews") separate the main parts. The Goldman
decks use a repeated agenda slide with the current section highlighted instead.

## 10. Known templates

| Template | Font | Title / takeaway | Sources | Palette | Charts |
|---|---|---|---|---|---|
| Morgan Stanley (Crocs, Spring 2026) | Arial; takeaway in Arial Narrow bold, blue-gray | 22pt bold black / 12pt bold | 8pt, regular | navy 0F213F, teal 3AC3A4, blue 1D4FA3, gray A9B0B1 | no y-axis, labels above bars |
| Goldman (BellRing) | Garamond | 20pt bold / 10pt bold | 8pt | red BF0B0E, EF3F43, slate 496272, orange F68D60 | no y-axis on bars (guide says 6 numbers, finished charts hide it), 10pt black |
| Goldman (VSE) | Garamond | 20pt bold / 10pt bold | 8pt | navy 23336B, blue 215FA9, sky 5EABC5, gray 63787C | y-axis shown on its few bar charts, 10pt black |
| Goldman (Warby Parker) | Garamond | bold title / 12pt bold | 8pt | navy 002060, blue 08A3E4, 00B0F0 | no written guide |

Garamond previews: run `scripts/setup_fonts.py` once per session. It installs the bundled
EB Garamond (open-source) and maps "Garamond" to it, so previews wrap text like PowerPoint.
The builder measures Garamond text with the same font. Without it the preview falls back to a
much wider serif and text looks like it overflows when it doesn't.

## 11. When the guide and the finished slides disagree

Known cases: the Morgan Stanley guide says the takeaway is 10pt, but the finished Crocs slides
use 12pt; the Goldman guide says sources are italic, but the finished VSE slides are not; the
Goldman guide asks for 6 y-axis numbers, but 23 of 29 finished BellRing bar charts hide the
axis.

Default: **match the template's finished slides**, since that is what the team actually
shipped and what reviewers saw. If the template has no finished slides, follow the written
guide. Mention any conflict once in the final message so the user can overrule it.

## 12. Density: fill the slide

**v1.1 measurement (2026-09-25).** The builder's text heights are now calibrated against PowerPoint
(96 real SIBC bullets rendered in both templates: line pitch 1.20× size, 6pt paragraph gap, fonts
within 0.5%). v1's stacked safety margins left about 0.2" unused under every text block. Content
now also starts where the template's finished slides start it (Crocadialed 1.28", Deck_vFF 0.98"),
instead of a fixed 1.35". Score density with `whitespace.py --profile <profile.json>` so each
template is measured on its own content area. Company overviews should reach about 55% (the
favorites score 55–57%).

The single biggest tell of a non-SIBC slide is white space. Measured on 156 past content
slides (0.1" grid of the area between the takeaway and the footer):

| Slide kind | Typical ink coverage | Largest empty area (1" x 1" or bigger) | Empty band at bottom |
|---|---|---|---|
| Grid slides (overview, financials, summary, comparisons) | median 56%, lower quartile 48% | median about 1 sq in | none |
| Full-slide charts (stock chart, football field) | median 38% | median about 3 sq in | none |

Targets the skill holds itself to (`whitespace.py`): grid slides at least **50%** with no empty
area over **2.5 sq in**; full-slide charts at least **33%** with none over **4 sq in**; no more
than **0.2"** empty above the footer on either.

How past decks get there:
- **Blocks are sized to their content, and charts and tables stretch to fill what is left.**
  Build columns with `d.stack()`: text blocks take exactly the height their text needs, charts
  take the rest, and every column ends at the footer.
- **Write enough.** Budgets at 10pt in a half-width column (4.6"): a Snapshot block holds 4 to
  5 bullets of 1 to 2 lines each; each bullet carries a number or a name in bold. An executive
  summary row holds 3 to 5 bullets. A full-width takeaway box holds 1 to 2 lines.
- **Put something in every gap.** When a block ends short, add substance, never padding: a
  row of key numbers, a dotted callout next to the chart that explains the key number, a
  one-line dotted takeaway under a chart, a short commentary line, a timeline.
- **Don't spend space on frames.** No boxes around metrics or bullets, callouts sized to their
  text, timelines and tables only as tall as their content. Freed space goes to the charts.
- **Never let text run into the next block.** The builder measures text a little
  conservatively and leaves a small gap after every bullet block, since PowerPoint can set
  text a hair wider than the preview.
- **Charts carry annotations.** Doughnuts get 1 to 2 dotted callouts beside them
  (`chart_with_callouts`), bar charts get a dotted takeaway box underneath (`takeaway=`),
  combos get CAGR callouts if space allows.
- **Stock charts**: daily closes over 3 to 5 years, 7 to 9 callouts of 2 to 4 lines at 10pt
  spread into the open space, a 4 to 5 row Trading Statistics table in the **top right**
  (the price axis gets extra headroom so the line runs under it), and the chart from just
  under the title down to the footer.
- **Football fields**: Street and Management rows for each method, a description on every row,
  labeled current and target price lines, and a legend or comments column (`football_field`).
- **Tight spacing**: 0.1" between a block's content and the next header, 0.05" between a header
  rule and its content, 6pt after each bullet. Never center a small block in a big empty area.
- Don't shrink text below the scale to fit more in. If a slide is overfull, cut words or split
  it into two slides; if it's underfull, add substance.
