# Style profile: SIBC

Notre Dame SIBC (Student International Business Council) strategic advisory decks, built inside
the partner firm's project template. Measured from five real SIBC decks in `references/decks/`:
the Morgan Stanley Crocs/Wolverine deck ("Crocadialed") and four Goldman Sachs Strategic Advisory
decks (BellRing "Deck_vFF", VSE, and two Warby Parker decks). **Crocadialed and Deck_vFF are the
house favorites; when in doubt, copy what they do.**

Use with `references/house-style.md` (the shared rules). This file holds what is specific to
SIBC and its partner templates. Ready-made profiles: `references/decks/profiles/`.

## Templates

Every SIBC project uses the partner firm's template. Font family is Arial for Morgan Stanley and
Garamond for Goldman; the date tag reads like "SPRING 2026". All SIBC decks so far are
**4:3 (10" x 7.5")**. Side margins match the title's left edge (0.25" Morgan Stanley, 0.16"
Goldman). Content starts at 1.28" (Crocadialed) or 0.98" (Deck_vFF).

## Known templates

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


## Numbers by template

- Morgan Stanley template: zeros show as "- -", and dollar amounts drop decimals where the
  unit allows it ($499mm, not $499.2mm), except billions ($6.4bn).
- Goldman templates: 1 decimal point on figures and data labels.

## Charts by template

- Morgan Stanley: navy, teal, blue, gray palette; 9pt chart text.
- Goldman: the client's brand palette; 10pt chart text.


## Standard storyline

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

## Known guide conflicts

Known cases: the Morgan Stanley guide says the takeaway is 10pt, but the finished Crocs slides
use 12pt; the Goldman guide says sources are italic, but the finished VSE slides are not; the
Goldman guide asks for 6 y-axis numbers, but 23 of 29 finished BellRing bar charts hide the
axis.

Default: **match the template's finished slides**, since that is what the team actually
shipped and what reviewers saw. If the template has no finished slides, follow the written
guide. Mention any conflict once in the final message so the user can overrule it.

