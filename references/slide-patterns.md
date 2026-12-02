# Slide Patterns

The slide types that recur across banker decks (measured on SIBC decks), with layouts measured from the Crocs deck
(10" x 7.5", 0.25" margins, content from y 1.35 to 6.85) and the builder calls that make
them. Scale positions if the template's margins differ; `d.cols()`, `d.left`, `d.top` and
`d.width` already follow the profile.

Vary the patterns across a deck. Do not put every section on bullets plus one chart.

## Contents
1. Company overview (2x3 grid)
2. Annotated stock chart
3. Financial health
4. Executive summary
5. Comparison / competitive positioning table
6. Industry trends
7. Football field
8. Street vs. Management case
9. Valuation backup tables (DCF, WACC, comps, precedents)
10. Section divider, title, team and thank-you slides
11. Preview quirks
12. Deal and valuation slides (v1.2): sensitivity tables, sources and uses, pro forma ownership,
    precedent transactions, sum of the parts, and slides built straight from a model

## 0. Pie and doughnut charts

Doughnuts default to the **legend layout** from Crocadialed s6 and Deck_vFF s5: legend on the left,
percentages inside the slices, total in the hole, circle as tall as the block. Pies default to
outside labels (name in black, value in bold in the slice color). Pass `pie_labels='outside'` or
`'legend'` to `d.chart()` to override. With outside labels, give the chart at least about 2.2" x 1.8".

In a wide section, pair the pie with dotted callouts so it can be tall and the side space is
used:

```python
d.stack(s, x2, w2, [dict(header='Market Share (2025)', min_h=2.9, flex=2,
    draw=lambda sl, x, y, w, h: d.chart_with_callouts(sl, x, y, w, h,
        dict(kind='pie', categories=[...], series={'Share': [...]}, name='Share', number_format='0%'),
        ['On holds **14% share** ...', 'HOKA and On now match **Brooks and ASICS combined**'], split=0.7)), ...])
```

```python
d.chart(s, 'pie', ['Short-term stays', 'Experiences', 'Long-term stays'],
        {'Revenue': [1800, 1400, 210]}, x, y, w, h, name='Revenue by Segment', number_format='$#,##0')
d.chart(s, 'doughnut', ['U.S.', 'China', 'West Europe', 'Other'], {'Share': [0.60, 0.10, 0.10, 0.20]},
        x, y, w, h, name='Revenue by Region', center_text='2025 Revenue:\n**$4.0bn**')
```

`pie_show='percent'` shows shares instead of values; `'both'` shows "$1,800 (53%)". If the
ring is too small for the center text, the builder leaves it out and says so.

## 0a. Icon lists

```python
d.stack(s, x1, w1, [dict(header='Company Snapshot', icons=[
    ('location', 'Founded in **2010 in Zurich**; known for its **CloudTec** cushioning'),
    ('globe', 'Sells in **~60 countries** through **~9,500 wholesale doors**'),
    ('growth', '**DTC is ~40% of sales**, lifting gross margin to **60.6%**'),
    ('tennis', 'Roger Federer is a **co-owner and product partner**')]), ...])
```

Short names are in `ICONS` in ib_build.py (globe, store, growth, money, users, handshake,
building, bank, truck, target, idea, shield, leaf, cart, factory, plane, calendar, trophy,
percent, scale, rocket, map, location, leader, mobile, running, box, gears, tag, pie, risk,
check, ...). Any react-icons name such as 'FaPlane' also works. Icons render with node
(react-icons, preinstalled); if node is missing the circles still draw, without the glyph.

## 0b. Timelines

Crocs-style and Goldman-style decks both use the same timeline: thin line with end caps, a dot
per event, short ticks, and text alternating below and above with logos on the opposite side.

```python
d.timeline(s, x, y, w, 2.0, [
    dict(date='May 2018', text='Flutter controlling acquisition of FanDuel', logo='fanduel.png'),
    dict(date='Oct. 2020', text='Flutter acquires The Stars Group ($7bn)', logo='stars.png'),
    ...])
```

Give a full-width timeline with logos about 1.8" to 2.2" of height, and a half-width one
without logos about 1.25". Logos must be real image files the user provides; without them
the text alone alternates above and below. Keep descriptions to 2 lines.

## 0c. Takeaway boxes next to charts

Any takeaway or callout beside or under a chart is a dotted box:

```python
d.stack(s, x, w, [dict(header='Share Buyback History ($bn)', chart=dict(...)),
                  dict(takeaway='Crocs has been buying back shares to use high **free cash flow**')])
```

## 1. Company overview (2x3 grid)

Two columns, three stacked blocks each. Crocs slide 6 is the reference.

- Takeaway: an **identity sentence** ("<Legal name> (<EXCH>: <TICKER>) is a … based in … with …"),
  not a thesis. See `company-overview-patterns.md`.
- Left: **Company Snapshot** (4 icon rows or 4 bullets, rotating across overviews in a deck), **Key Financials** (2x2 dashed stat boxes in Morgan
  Stanley templates, `boxes=[...]`; metrics table in Goldman templates), **Revenue by Region ($bn)**
  (legend-style doughnut plus 1 to 2 callouts to the right)
- Right: **Revenue ($bn)** (bar plus margin line combo, **3A + 3E** with estimates in the template's
  estimate shade), **CEO name, CEO** (headshot about 1.2"
  wide plus bullets), **Acquisitions Timeline** (arrow band with years plus logos in Morgan
  Stanley templates)

```python
s = d.content_slide('CROX Company Overview', '<one sentence so-what>', sources=[...], notes='...')
(x1, w1), (x2, w2) = d.cols(2)
d.stack(s, x1, w1, [
    dict(header='Company Snapshot', bullets=[4 to 5 bullets, 1 to 2 lines each, key phrase in **bold**]),
    dict(header='Key Financials', boxes=['AV: $6.4bn', 'LTM AV/EBITDA: 5.7x', 'Debt/Equity: 1.25x',
                                         'Unlevered FCF: $499mm'], per_row=2),   # Goldman: metrics=[(label, value), ...]
    dict(header='Revenue by Region ($bn)', draw=lambda sl, x, y, w, h: d.chart_with_callouts(sl, x, y, w, h,
         dict(kind='doughnut', categories=[...], series={'Share': [...]}, name='Revenue by Region'),
         ['U.S. brings in **over half** of revenue', 'China is the **fastest-growing** region'], split=0.58)),
])
d.stack(s, x2, w2, [
    dict(header='Revenue ($bn) and EBITDA Margin', chart=dict(kind='bar', categories=years,
         series={'Revenue': rev, 'EBITDA Margin': margin}, name='Revenue and Margin', number_format='0.0',
         line_series=['EBITDA Margin'])),
    dict(header='Andrew Rees, CEO', bullets=[3 bullets: tenure, track record, ownership]),
    dict(header='Acquisitions Timeline', timeline=[('2006', 'Acquires **Jibbitz** charms'),
         ('2007', 'Buys **Ocean Minded**'), ('2022', 'Buys **HEYDUDE** for $2.5bn')]),
])
```

`stack()` prints a warning if a column is overfull or leaves a gap. Act on it: cut words, or
add a bullet, callout or stat box.

Headshots and logos: use images the user provides (`s.shapes.add_picture`). Never draw a
fake logo. If an image is missing, leave a light gray placeholder box labeled "[Logo]" and
list it in the final message.

## 2. Annotated stock chart

Daily closes over 3 to 5 years, 7 to 9 callouts, a Trading Statistics table, and the chart
filling everything from just under the title to the footer. The Crocs deck skips the takeaway
on this slide; Goldman decks keep it.

```python
import datetime as dt
s = d.content_slide('CROX Annotated Stock Chart', None, sources=['Capital IQ', 'Bloomberg'], notes='...')
d.stock_chart(s, dates, closes, d.left, d.top - 0.25, d.width, d.bottom - d.top + 0.25,
              events=[(dt.date(2021, 11, 1), 'Crocs **all-time high** driven by at-home footwear demand'),
                      (dt.date(2022, 1, 1), 'Crocs announces **acquisition of HEYDUDE**, funded heavily by debt'), ...],
              stats=[('Current Price (4/10/2026)', '$99.77'), ('52 Week High', '$122.84'),
                     ('52 Week Low', '$73.20'), ('YTD Performance', '(8.5%)')])
```

`dates` are `datetime.date` values (a real date axis, labels every 6 months). Callouts place
themselves in open space near their dates, clear of the line, each other, the table and other
callouts' lines. Write each as one bolded key phrase plus the cause or effect. If one can't
find a spot the builder says so: shorten it or drop the weakest event. A callout never
covers the price line, and the Trading Statistics table always sits top right, so keep the
top-right stretch of the line lighter on events.

## 3. Financial health

Build the top half as two `stack()` columns ending at about y 4.5, then the bottom half as two
more (tables or a full-width FCF chart) from there to the footer.

Left column: **Capital Structure ($bn)** (waterfall from market cap to aggregate value) and
**Leverage Ratio** (line of debt/EBITDA). Right column: **Share Buyback History ($bn)** (bars,
estimates tinted) plus a dashed takeaway box, then **Leverage Analysis** and **Liquidity
Analysis** side by side as 3-row tables with a one-cell header. Bottom, full width:
**Levered vs. Unlevered Free Cash Flow** (clustered or stacked bars, legend at bottom).

```python
d.waterfall(s, [('Market Cap', 4.0), ('Total Debt', 1.6), ('Cash', -0.1), ('Aggregate Value', 5.5)],
            x1, y, w1, 1.8, name='Capital Structure')   # first and last bars are totals
d.table(s, ['Long-Term Solvency', ''], [['Total Debt / EBITDA', '1.4x'], ...], x2, y, w2, col_widths=[3, 1])
```

## 4. Executive summary

Filled label boxes on the left with 3 to 5 bullets each, rows sized to their text and stretched
together to the footer. Typical rows: Company Overview, Industry Overview, Valuation, Strategic
Rationale, Recommendation.

```python
d.summary_rows(s, [('Company Overview', [3 to 5 bullets]), ('Valuation', [...]), ...])
```

If it prints "padding spread across rows", the rows are too thin: add a bullet to the
shortest rows until the warning goes away.

## 5. Comparison / competitive positioning table

Rows are criteria (Strategy, Source of Parts, Price, Quality, Inventory Stability), columns
are companies with logos in the header row. Row labels are filled boxes; cells are short
phrases with the key word bold. Highlight the subject company's column with the secondary
color or a dashed outline. Build with `d.table()` (set `first_col_bold=True`) or with a grid of
`d.box()` calls when cells need logos or icons.

## 6. Industry trends

Left: 3 numbered trends (numbered circle in the primary color, bold one-line headline,
2-line explanation). Right: **Category preferences ($bn or %)** as horizontal bars with a
legend. Bottom full width: an era timeline (arrow bar with 3 dates, a filled label per era,
short text below). Headline for each trend is a claim ("Footwear trends are cyclical, not
permanent").

## 7. Football field / valuation summary

Fill the whole content area. One row per method and case, a description on every row, dashed
current and target price lines with labels, and a legend (two cases) or comments column.

```python
rows = [dict(method='Comparable Companies', case='Street', low=17.4, high=22.2,
             note='AV/EBITDA 9.4x-11.6x NTM EBITDA of $198.9', comment='Peers: DECK, SKX, CAL'),
        dict(method='Comparable Companies', case='Management', low=17.9, high=24.0,
             note='AV/EBITDA 9.4x-11.6x NTM EBITDA of $209.1'),
        ...,
        dict(method='52 Week High/Low', low=9.6, high=32.8, note='4/10/2025 to 4/10/2026')]
d.football_field(s, rows, d.left, d.top - 0.12, d.width, d.bottom - d.top + 0.12,
                 current=16.32, target=21.22, band=True)   # band=False for the Goldman header style
```

Rows with no case (precedents, LBO, 52-week) draw in gray. Morgan Stanley uses the gray title
band (Valuation Methodology | Implied Share Price | Legend); Goldman uses section headers
(Methodology | Valuation Range | Comments).

## 8. Street vs. Management case

Crocs slide 23 is the reference. Two full-width paired bar charts stacked on one slide
(revenue, then EBITDA), each with growth boxes over every estimate year, CAGR labels top left,
and a dashed line after the last actual year. Score it as a chart slide in `whitespace.py`.

```python
yrs = ['2025A', '2026E', '2027E', '2028E', '2029E', '2030E']
def ops(sl, x, y, w, h, series, growth, cagr):
    d.chart(sl, 'bar', yrs, series, x, y, w, h, name='Revenue Cases', number_format='#,##0',
            colors=['002060', '3AC3A4'], growth=growth, cagr=cagr, divider_after=0)
d.stack(s, d.left, d.width, [
    dict(header='Revenue Projections - FY2026 - FY2030 ($mm)', draw=lambda sl, x, y, w, h: ops(sl, x, y, w, h,
         {'Street': [...], 'Management': [...]},
         {'Street': [None, '4.0%', ...], 'Management': [None, '4.4%', ...]},
         {'Street': 'CAGR: 3.1%', 'Management': 'CAGR: 3.4%'})),
    dict(header='EBITDA Projections - FY2026 - FY2030 ($mm)', draw=...),
])
```

Keep CAGR text short ("CAGR: 3.4%"); the builder warns if it runs into the first growth box.
The written comparison (Overview, Revenue, Gross Margin, SG&A, EBITDA Margin, Taxes rows with
Street and Management columns) goes on its own slide before this one.

## 9. Valuation backup tables

DCF, WACC, comps and precedents live mostly in the appendix. Pattern: a narrow left column of
**Key Assumptions** bullets (valuation date, tax rate, WACC range, terminal multiple or PGR,
final projection year) and a wide right table at 7 to 8pt. Bold the key output rows (Implied
Share Price, Premium / Discount to Current). Keep the table's row height at 0.18 to 0.2".
If a table has more than about 25 rows, split it across two slides rather than shrinking text
below 7pt. Paste real model outputs; never invent them.

## 10. Divider, title, team and thank-you slides

Use the template's own layouts: `d.divider('II. Industry and Company Overviews')`. For the
title slide, team slide and thank-you slide, prefer keeping the template's existing versions
(`Deck(..., keep_slides=(1, 2))`) and editing their text, because they carry photos and
logos. Team boxes list: Name, Class of 20XX; Major; Hall; Hometown.

## 11. Preview quirks

The preview renderer (LibreOffice) differs from PowerPoint in a few known ways. Don't "fix"
these:
- Stock chart date labels all show in the preview; PowerPoint shows every Nth
  (`tickLblSkip`).
- Garamond is replaced by a wider serif, so Goldman text looks tighter than it will be.
- The Arial Narrow takeaway can wrap slightly earlier in the preview.

## 12. Deal and valuation slides (v1.2)

These use the same table, chart and dotted-box rules as everything else. When the numbers come from a
model built by `model_build.py`, use the `model_slides.py` functions so every figure traces to a cell.

```python
d.sensitivity_table(s, [0.095, 0.10, 0.105], [0.02, 0.025, 0.03], grid, x, y, w,
                    row_fmt='0.0%', col_fmt='0.0%', fmt='$#,##0.00')    # base case (center) shaded and bold
d.sources_uses(s, [('Cash on Hand', 840), ('New Debt', 1268), ('Stock Issued', 1110)],
               [('Purchase of Equity', 3170), ('Fees', 47)], x, y, w)   # totals line up, % of total column
d.ownership(s, [('Acquirer Shareholders', 255.1), ('Target Shareholders', 24.7)], x, y, w, h)
h, note = d.precedents_table(s, deals, x, y, w)     # mean / median over closed deals; terminated marked *
d.sotp_bridge(s, [('Equipment', 5880), ('Services', 5910)], x, y, w, h, net_debt=-258)
```

From a model (`ModelData('Model.xlsx')`): `football_field_slide`, `dcf_slide` (assumptions, UFCF table, EV
bridge), `sensitivity_slide` (price and upside grids), `comps_slide`, `precedents_slide`, `sotp_slide`,
`accretion_slide` and `sources_uses_slide` (with pro forma ownership). Each writes a default takeaway that
states the numbers; pass `takeaway=` with the real so-what for the deck.

Layout notes:
- Sensitivity grids: price grid on top, upside / (downside) grid under it, one method per column.
- Sources and uses always balance; the builder warns if they don't.
- Precedents: note terminated deals in the dotted box or the footnote, and keep them out of the stats.
