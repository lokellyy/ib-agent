# Company Overview — patterns from the five SIBC reference decks

Study of **9 company overview slides** across all five reference decks (`decks/README.md`),
done 2026-09-25 from PowerPoint renders plus measurements from the slide XML. Exemplars are in
`decks/examples/company_overview/`. **Crocadialed and Deck_vFF are the favorites**: where the
decks disagree, their choice wins.

| # | Slide | Template | Subject | Blocks |
|---|---|---|---|---|
| 1 | Crocadialed s6 ★ | Morgan Stanley | CROX (client) | Snapshot · Key Financials · Revenue by Region ‖ Revenue ($bn) · CEO · Acquisitions Timeline |
| 2 | Crocadialed s11 ★ | Morgan Stanley | WWW (target) | Snapshot · Key Financials · Geographic Revenue Breakdown ‖ Total Revenue & EBITDA Margin · Key Brands |
| 3 | Deck_vFF s5 ★ | Goldman | BRBR (client) | Company Description · Performance & Valuation Metrics · Sales Channels & Primary Customers ‖ Financial Performance · Strategic Opportunities · Company Timeline |
| 4 | Paris s8 | Goldman | WRBY (client) | Company Description · Brand Offerings · Management Team ‖ Revenue Breakdown (+ channel pie) · Strategic Horizon |
| 5 | Paris s23 | Goldman | EssilorLuxottica (buyer) | Company Description · Revenue Breakdown ‖ Capital Structure Summary · Strategic Horizon |
| 6 | Riley s8 | Goldman | WRBY (client) | Company Headshot · Management Team · Selected Financials ‖ Product & Revenue Breakdown · SWOT |
| 7 | Riley s24 | Goldman | EssilorLuxottica (buyer) | Industry Leader · Vertically Integrated Business Model ‖ Management Team · Brick-and-Mortar Presence |
| 8 | Aray s24 | Goldman | Magnetic Group (target) | Company Description · Aligned Management ‖ Revenue Growth · Segment Revenue Split |
| 9 | Aray s6 | Goldman | VSE (client) | Previous Leadership ‖ The Cuomo Change · Shifting Strategies (an "evolution" variant) |

## 1. Rules that hold across the set

Frequencies are out of 9 unless stated.

**Anatomy**
- **Two columns, 4–6 blocks** (9/9). Each block starts with a 12pt bold section header with a thin
  rule under it, spanning the column. Two or three blocks stack per column. It's never one wide
  block, and never three columns.
- **Title** = "<Company> Company Overview" or "<Company> Overview" (8/9). The Morgan Stanley deck
  uses the ticker for the client ("CROX Company Overview") and the full name for the target
  ("Wolverine Worldwide Company Overview"). Goldman decks use the name.
- **The takeaway line is an identity sentence, not a thesis** (9/9). Sentence 1 says who the company
  is: legal name, exchange and ticker, what it does, where it's based, and what it's known for.
  - *"Crocs, Inc. (NASDAQ: CROX) is a leading footwear brand based in Broomfield, CO. with a
    portfolio of brands across the footwear industry"*
  - *"BellRing Brands is a leading provider of protein-focused nutrition products, including
    shakes, powders, and bars sold under a variety of brands."*

  An optional second sentence adds the angle that matters to the project (5/9): WWW "now
  reimagined as a lean, high-margin 'Active & Work' powerhouse"; WRBY "expected to be profitable
  starting in 2025"; Magnetic "CEO's … dedication … aligns with VSE's mission". Length: 1 line
  (4/9) or 2 lines (5/9).
- **Sources** bottom left, 8pt, naming providers rather than documents: "Bloomberg, Company
  Filings, IBIS World", "Capital IQ, Company Materials". Italic in Goldman templates (5/5), roman in
  Morgan Stanley (2/2). No deck lists filing forms.

**Content blocks** (what appears, and how often)

| Block | Frequency | Position | Typical form |
|---|---|---|---|
| **Description / Snapshot bullets** | 9/9 | top-left, always first | 3–4 bullets (range 3–5), median 10–19 words, max ~21. A bold phrase in most bullets; **0 of 65 bullets end in a period**. Covers what it sells and its brands, footprint (stores, countries, HQ), channels, and a recent strategic action (divestitures, buybacks, debt paydown, stores planned) |
| **Revenue chart** | 7/9 | top-right (6/7) | Bars by year, A and E, with a margin line in 4/7. Estimates in a different shade (7/7 that have E years). **CAGR arrow with label in 5/7**. Header names units: "Revenue ($bn)", "Total Revenue ($bn) and EBITDA Margin (%)", "Financial Performance ($bn)" |
| **Revenue mix** | 7/9 | bottom-left or beside the revenue chart | Doughnut or pie by region, channel, product or segment; a map in WWW. Center total label on doughnuts ("2025 Revenue: $4.0"). Paired with 1–2 callouts in 4/7 |
| **Management** | 6/9 | usually right column, middle | **Headshot photo** (6/6), name with title in bold or italic, 2–4 bullets: tenure, prior roles, years of experience, ownership |
| **Key financials / valuation metrics** | 5/9 | left column, middle | Morgan Stanley: **2×2 dashed stat boxes** "AV: $6.4bn · LTM AV/EBITDA: 5.7x · Debt/Equity: 1.25x · Unlevered FCF: $499.2mm" (2/2). Goldman: a borderless two-column list, "Valuation (NTM): EV/EBITDA, EV/EBIT, P/E" and "Operations (LTM): 4-yr revenue CAGR, gross margin, EBITDA margin", **plus a dashed callout** (2/2). Capital-structure waterfall in 1 |
| **History / strategy block** | 8/9 | bottom-right | Acquisitions timeline with logos, key brands table (logo, year, acquisition price, description), strategic priorities, recent M&A logos, SWOT, or KPI stats with initiatives |
| **Dashed callout** | 6/9 | beside a chart or metrics | 1–3 lines explaining the chart ("BRBR has seen steady revenue increase due to its position in a growing industry") |
| **Images** (logos, headshots, product or store photos) | 8/9 | throughout | 2–12 per slide. Real images only |

**Density.** Measured with `scripts/whitespace.py` on the PowerPoint renders:

| Slide | Fill | Largest empty area | Bottom gap |
|---|---|---|---|
| Crocadialed s6 ★ / s11 ★ | 55% / 57% | 0 / 0 | 0 / 0 |
| Deck_vFF s5 ★ | 55% | 0 | 0 |
| Paris s8 / s23 | 59% / 48% | 0 / 0 | 0 / 0.2" |
| Riley s8 / s24 | 53% / 59% | 1.65 / 1.5 sq in | 0.2" / 0 |
| Aray s24 / s6 | 50% / 48% | 1.0 / 1.54 sq in | 0.1" / 0.7" |
| **Median** | **55%** | | |

The favorites fill 55–57% with no empty 1"×1" area. That's the bar for this module; the generic
50% grid target is the floor.

## 2. Canonical Company Overview (what the builder should aim for)

Morgan Stanley (Crocadialed) arrangement:

```
┌ Title: CROX Company Overview ───────────────────────────────────────────────────┐
│ Crocs, Inc. (NASDAQ: CROX) is a … based in … with …          (identity sentence)│
├──────────────────────────────────────┬──────────────────────────────────────────┤
│ Company Snapshot                     │ Revenue ($bn) [and EBITDA Margin]        │
│ • 4 bullets, bold key phrase         │ bars A/E (E shaded) + margin line,       │
│                                      │ CAGR arrow or labels                     │
├ Key Financials ──────────────────────┼ <CEO name>, CEO ─────────────────────────┤
│ [AV: $x] [LTM AV/EBITDA: x]  dashed  │ [headshot] • 3–4 bullets: tenure,         │
│ [Debt/Equity: x] [FCF: $x]   2×2     │            experience, record, ownership │
├ Revenue by Region/Brand ($bn) ───────┼ Acquisitions Timeline / Key Brands ──────┤
│ doughnut w/ center total  │ 2 callouts│ dated events with logos                  │
└──────────────────────────────────────┴──────────────────────────────────────────┘
 Sources: Bloomberg, Company Filings, …
```

Goldman (Deck_vFF) differences: Garamond; "Company Description" header; the revenue chart often
stacks by segment with **two CAGR arrows** (actual and estimate); "Performance & Valuation
Metrics" as a two-column metrics list plus a dashed callout rather than boxes; the channel
doughnut paired with top customers (logos); italic sources.

## 3. Where the references contradict current house rules

These are **conflicts to resolve**, not edits made. `house-style.md` is unchanged.

| # | Current rule (house-style.md / builder / checker) | What the references do | Proposal |
|---|---|---|---|
| C1 | §6: "No boxes around metrics"; the `metrics=` table is the Key Financials default | Crocadialed (favorite) uses **2×2 dashed stat boxes** on both overviews; Goldman decks use a borderless list plus a dashed callout | Make Key Financials template-specific: Morgan Stanley → dashed stat boxes; Goldman → metrics list + callout |
| C2 | §6: "Never put a dotted box around bullet points"; `check_deck.py` flags it | Crocadialed s6 draws the CEO bullets inside a dashed box (1/9) | Keep the rule as the default; treat the CEO box as an allowed Morgan Stanley variant, not a requirement |
| C3 | §3: the takeaway is the so-what claim | Company overview takeaways are **identity sentences** (9/9), with an optional angle sentence | Module-specific rule: Company Overview takeaway = identity (+ optional angle). Other modules keep the so-what rule |
| C4 | §5: pies/doughnuts have **no legend**, labels outside in slice colors | Crocadialed s6 and Deck_vFF s5 doughnuts use a **legend + inside % labels + center total**; Paris uses inside labels | Allow the legend variant for mix doughnuts; decide which is the default (the builder's `_pie` only does outside labels today) |
| C5 | Pipeline Sources line "Company Filings (10-K, Proxy Statement, 10-Q)" | Decks name providers only: "Company Filings" | Drop the form list on the slide (done); keep form-level citations in the run report |
| C6 | §5 combo: no data labels, CAGR arrows | Crocadialed s6 combo has data labels, legend, both axes, no arrow; Goldman combos have CAGR arrows | Both are valid; the builder's reference combo stays the default, and a "labels + legend" variant is optional |
| C7 | slide-patterns §1 says "Key Financials (2x2 dashed stat boxes)" while house-style §6 says metrics table | Real decks side with slide-patterns for Morgan Stanley | Same resolution as C1 |

## 4. Implications for the pipeline (Company Overview slice)

1. Takeaway = identity sentence built from ledger facts (legal name, exchange, ticker, HQ, what it
   sells), plus an optional angle clause.
2. Key Financials: `style: "boxes"` (Morgan Stanley, 2×2 dashed, "Label: value") or `"table"`.
   The metric set follows the decks: AV, LTM AV/EBITDA, Debt/Equity, FCF.
3. Management block with a **headshot slot**. When no image is supplied, draw a gray "[Headshot]"
   placeholder and list it as a gap (slide-patterns §1 rule). Never fetch or draw faces.
4. The revenue chart should carry E years when consensus is available. Estimates need a
   market-data or consensus source; until one is connected they're omitted, not invented.
5. Density target for this module: ≥55% fill, no empty area ≥1 sq in.
6. Logos (acquisition timeline, key brands, customers) need user-supplied image files. The
   module should list which logos would improve the slide.
7. Sources line: "Company Filings" plus named providers.
