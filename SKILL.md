---
name: ib-agent
description: IB Agent. Build investment banking decks and the Excel financial models behind them. Makes pitch book and advisory slides (company overview, football field, stock chart, trading comps, precedents, DCF, sum-of-the-parts, sources and uses, pro forma ownership, sensitivity tables, recommendation) inside whatever firm template the user gives, in a measured house style, and builds 3-statement, DCF, comps and deal models with live formulas in bank formatting. Use it whenever someone asks for IB slides, a pitch book, a strategic advisory deck, a valuation or merger slide, or a financial model, and always for Notre Dame SIBC projects ("SIBC format", "SIBC style"), even if they don't say "skill" or "template". Also use it to restyle or check an existing deck or model.
---

# IB Agent

Builds investment banking decks and the Excel financial models behind them, the way a strong
analyst would. Models have live formulas, bank color coding and checks that tie out (see
"Financial models" below). Slides follow the same anatomy, writing, number and chart rules every
time, dressed in whichever firm template the project uses, and valuation slides read their numbers
straight from the model.

**Style profiles.** The rules come in profiles. Pick one before building:
- **SIBC** (`references/styles/sibc.md`): Notre Dame SIBC strategic advisory decks inside a
  partner firm's template (Goldman Sachs, Morgan Stanley). Measured from five real SIBC decks in
  `references/decks/`. The house favorites are **Crocadialed** (Morgan Stanley, Crocs/Wolverine)
  and **Deck_vFF** (Goldman, BellRing); when unsure, do what they do. Use this profile for any
  SIBC project.
- **Generic IB** (`references/styles/generic-ib.md`): a clean bulge-bracket look for when the
  user has no template and no SIBC project.

Read these before building (they are short):
- `references/house-style.md`: the shared rules. Always read.
- `references/styles/<profile>.md`: the style profile you picked (SIBC or generic IB).
- `references/slide-patterns.md`: layouts and builder recipes for the common slide types.
- `references/company-overview-patterns.md`: measured study of 9 real company overview slides.
- `references/decks/README.md`: the reference decks and which slide is which type. Every slide is
  in `references/decks/slides/<deck>/sNN.jpg`; open the matching reference slide before building
  a slide type.
- `/mnt/skills/public/pptx/SKILL.md`: general PowerPoint mechanics and QA commands.

Scripts (in `scripts/`):
- `inspect_template.py`: reads a template, prints its hidden formatting guide, palette and
  layouts, writes a draft `profile.json`.
- `ib_build.py`: the builder library (`Deck` class). Builds slides inside the template.
  (`sibc_build.py` is a shim so old build scripts keep working.)
- `check_deck.py`: house-style checker for any deck.
- `whitespace.py`: measures white space on rendered slides against past SIBC decks.
- `setup_fonts.py`: run once per session so Garamond (Goldman) decks preview accurately.
- `make_generic_template.py`: rebuilds the generic IB template in `assets/templates/`.
- `icons.js`: renders icons for icon lists (called by the builder).

## Workflow

### 1. Get the project template first

Every project has its own template (every SIBC project does), and it carries the logos, fonts,
colors, header and footer, and usually its own formatting guide. Before building anything, make sure you have it.

- If a .pptx or .potx is attached, check whether it is the template (or a past deck from the
  same project, which works just as well). Ask if unclear.
- If nothing is attached, ask which project this is for and ask them to upload that project's
  template or a past deck from it. Don't start building without it. If they truly have none,
  offer to build with the generic IB profile (`references/styles/generic-ib.md`) and say plainly
  it won't have the firm's branding.

### 2. Read the template

First, once per session: `python <skill>/scripts/setup_fonts.py` (needed for Garamond templates,
harmless otherwise).

```bash
python <skill>/scripts/inspect_template.py template.pptx --out profile.json
```

Then open `profile.json` and fix it against what the script printed:
- **Embedded formatting guide**: most SIBC partner templates hide one off the edge of the slide
  master. Apply it: font, sizes, chart y-axis rule (`chart.y_axis`), number formats,
  italic sources (`source_italic`), speaker notes (`notes_required: true`).
- **Palette**: `primary` is the darkest brand color, `secondary` the main accent. Order
  `series` the way the template's charts use colors. Prefer colors the template's own slides
  use over the swatches. `pair` is the two clearly different colors used for two-series
  charts like Street vs. Management (navy and teal for Morgan Stanley; the inspector picks a
  contrasting pair for other templates). Always take chart colors from the palette, never
  hard-code another template's colors.
- **Roles**: confirm which placeholder idx holds the title, takeaway and sources. If the
  content layout has no takeaway placeholder, `takeaway_box` places a text box instead.
- **`role_style`**: how the team styled title, takeaway and sources on finished slides
  (learned automatically). Leave empty entries empty so the template's look carries through.
- **`date_tag`**: set it (for example "SPRING 2026") if the template has a date tag
  placeholder, so every slide matches. The inspector fills it from the template when it can.
- **`dashed_box`**: the dotted box style (dash type, width, color) learned from the template's
  finished slides; every callout and takeaway box uses it.
- **`sources_pos`**: where the team put the Sources line on finished slides, so it clears the
  school logo. Learned automatically; set it by hand for a blank template if the line overlaps
  the logo in the test render.
- **`margins.top` / `margins.bottom`**: where content starts and ends on the template's finished
  slides (Crocadialed 1.28", Deck_vFF 0.98"). Learned automatically; a wrong top leaves a band of
  white space under every takeaway.
- **`bullet_space_after`**: points after each bullet on finished slides (Morgan Stanley 6, Goldman 0).
  Learned automatically.
- **`timeline_style`**: `"arrow"` for the Crocadialed filled arrow band, `"line"` (default) for the
  Goldman line with dots. Set it by hand to match the template's own timelines.
- Ready-made profiles for the two favorite templates are in `references/decks/profiles/`. If the
  project uses one of those templates, start from that profile.
- When the written guide and the template's finished slides disagree, match the finished
  slides and mention the conflict once at the end (see house-style.md section 11 and `styles/sibc.md`).

Then build one test slide and put it side by side with a finished slide from the template
(render both). Fix the profile until they look like siblings. This check catches most
problems early.

### 3. Plan the story

For a full deck or a section (more than about 4 slides), draft the outline first as a short
list of titles plus takeaways and confirm it with the user. Use the standard storyline in
house-style.md section 9 (the storyline in your style profile file) unless they want something else. For one to three slides, just
build.

A good takeaway states the so-what in one sentence. If the titles and takeaways alone don't
tell the story, fix them before building.

### 4. Get the numbers right

Never invent financial data. Use numbers the user gives you, their model, or public sources
(filings, market data via web search) and name them in the Sources line. If a number is
missing, put "XX" in its place (the checker flags it) and list every gap in the final message.
Format every number per house-style.md section 4.

### 5. Build

Write a build script that imports the library:

```python
import sys; sys.path.insert(0, '<skill>/scripts')
from ib_build import Deck
d = Deck('template.pptx', 'profile.json')          # keep_slides=(1, 2) keeps template slides
s = d.content_slide('Title', 'One-sentence takeaway', sources=['Bloomberg', 'Company Filings'],
                    notes='Point of the slide and the number to remember.')
(x1, w1), (x2, w2) = d.cols(2)
y = d.header(s, 'Company Snapshot', x1, d.top, w1)
d.bullets(s, ['One of the **largest footwear retailers** in the U.S.'], x1, y, w1, 1.5)
d.save('Project_Deck.pptx', chartbook='Project_Deck_Charts.xlsx')
```

**Fill the slide.** Banker slides, and SIBC slides most of all, have almost no white space (house-style.md section 12). Build
every column with `d.stack()` so text blocks size to their text and charts and tables stretch to
the footer, and write to the content budgets in section 12. When `stack()` or `summary_rows()`
warns about a gap, add substance (a bullet, a callout, a stat box, a takeaway box). Don't
spread things out, and don't shrink fonts.

Main calls (all positions in inches): `stack`, `content_slide`, `divider`, `header`, `bullets`, `text`,
`box` (dashed / outline / fill), `arrow`, `table`, `chart` (bar, hbar, line, doughnut, pie;
`line_series=` for bar plus line combos; `stacked`, `hidden_series`, `point_labels`),
`waterfall`, `football_field`, `stock_chart`, `timeline`, `chart_with_callouts`, `summary_rows`,
`cols`, `icon_list`, `metrics_table`, `stat_row`. In `stack()`, `takeaway='...'` makes the dotted takeaway box
that goes under or beside a chart, `icons=[...]` an icon list in place of bullets,
`metrics=[...]` the Key Financials table (two label/value pairs per row), `stats=[...]` big
hero numbers, and `timeline=[...]` a timeline sized to its text. Dotted boxes are only for callouts and takeaways, never around bullets or metrics. See slide-patterns.md for full recipes.

Rules the builder can't enforce, so you must:
- **Excel first**: every chart goes through `d.chart()` or a chart helper so its data lands in
  the chart book and inside the chart. Never paste a chart image, never build a chart from
  shapes.
- Mark years A or E in chart categories. Revenue charts show **3 actual + 3 estimate years**,
  with estimates from consensus or the model (never invented); leave off a year you can't source
  and list it.
- Company Snapshot blocks **rotate between icons (`icons=`) and bullets** across the overviews in a deck.
- Chart formatting follows house-style.md section 5 exactly (the builder does it): pies and
  doughnuts labeled outside in slice colors with no legend, bars with 9 to 10pt labels above
  and no value axis, estimates at 50% transparency, Street vs. Management pairs with growth
  boxes, CAGR labels and an actual/estimate divider, and revenue + margin combos (`line_series=`)
  with both axes, a gray margin line through the bars and two CAGR arrows (actual and estimate).
- Bold one key phrase per bullet with `**...**`.
- Speaker notes on every content slide.
- Use real images the user supplies for logos and headshots. Don't draw logos.
- Keep text inside its boxes. If it doesn't fit, cut words before shrinking below 8pt (7pt
  only in dense appendix tables).

### 6. Check

```bash
python /mnt/skills/public/pptx/scripts/office/validate.py out.pptx
python <skill>/scripts/check_deck.py out.pptx --profile profile.json
python /mnt/skills/public/pptx/scripts/office/soffice.py --headless --convert-to pdf out.pptx
pdftoppm -jpeg -r 110 out.pdf slide
```

Then measure density. Pass `--chart` the slide numbers of slides that are mostly charts:
stock charts, football fields, and full-width chart pairs like Street vs. Management.
These run lighter by nature.

```bash
pdftoppm -jpeg -r 50 out.pdf dens
python <skill>/scripts/whitespace.py dens-*.jpg --chart 3,5 --profile profile.json
```

`--profile` scores each template on its own content area. Compare against the matching reference
slide in `references/decks/slides/`: a company overview should be as full as Crocadialed s6 or
Deck_vFF s5 (about 55%).

Fix everything the checker flags that you caused. Rework any slide the meter says wastes
space (an empty area or empty bottom band) by adding substance where it points; a "light"
note alone just means look again. Then look at every rendered slide for
overflow, overlaps, uneven gaps and callouts that don't point at the right thing. Known
preview quirks that are not real problems are listed at the end of slide-patterns.md.

### 7. Deliver

Copy the deck and the chart book to `/mnt/user-data/outputs/` and present both files. In a few
sentences: what's in the deck, any guide conflicts you resolved, and any "XX" data gaps or
missing images. Nothing else.

## Editing or checking an existing deck

Run `inspect_template.py` on the deck itself (it doubles as its own template), then
`check_deck.py` with that profile. Report issues grouped by type, then fix what the user wants
fixed by editing the slide XML as the pptx skill describes, keeping the deck's own styling.
Charts linked to someone's local Excel file (the checker flags them) can be rebuilt with
`d.chart()` so the data travels with the deck.

## Financial models

The same skill builds and checks Excel models. Before any model work, read
`references/models/README.md` and `references/models/architecture.md`, then the file for the part
you are building (`operating-model.md`, `valuation.md`, `deals.md`) and `lessons.md`. Three real
SIBC models are in `models/examples/` (TSMC standalone, Crocs + Wolverine merger, DraftKings JV).

Build a model from a YAML (or JSON) spec. Examples: `models/specs/acme.yaml` (standalone: 3 statements,
DCF, comps, precedents, LBO, sum of the parts, football field) and `models/specs/acme_widg_merger.yaml` (adds
a target, synergies, accretion / dilution, sources and uses, pro forma ownership).

```bash
python <skill>/scripts/model_build.py spec.yaml -o Model.xlsx --recalc   # builds, recalculates, lists errors
python <skill>/scripts/recalc.py Model.xlsx                              # recalculate any workbook headless
python <skill>/scripts/check_model.py Model.xlsx --recalc                # color code, hard-codes, checks, typos
```

Run `check_model.py` on every model before handing it over, including models the user gives you to
review, and fix what it flags.

Model to slides: `scripts/model_slides.py` builds the football field, DCF summary, sensitivity tables,
trading comps and accretion / dilution slides straight from a model, so a slide never disagrees with the
model (`ModelData('Model.xlsx')`, then `football_field_slide(d, m)`, `dcf_slide(d, m)`, `sensitivity_slide(d, m)`,
`comps_slide(d, m)`, `accretion_slide(d, m)`). Write your own `takeaway=` when you have a sharper so-what.

Copy an example spec and replace every number with sourced data; never invent historicals. Put the
source of each assumption in its `note` (it lands in the notes column).

Rules that never bend:
- Live Excel formulas, never pasted results. Blue inputs, black same-sheet formulas, green links
  to other sheets.
- Every forecast driver uses the 4-row case block wired to the case selector on `Master`.
- Balance check and cash check in every forecast year, summed into one "Model checks" cell.
- Recalculate the file headless (LibreOffice) and confirm zero formula errors before handing it over.
