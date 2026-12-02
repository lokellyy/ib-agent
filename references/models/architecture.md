# Model architecture

Every example model uses the same skeleton. Build new models the same way.

## Tab order

```
Cover                      team names, =TODAY()
Master                     company, ticker, valuation date, price, diluted shares, case selector
<TKR>_Statements >>        divider tab (empty)
<TKR>_IS
<TKR>_BS
<TKR>_CF
<TKR>_M&D >>               divider tab ("models & drivers")
<TKR>_Assumptions
<TKR>_Revenue
<TKR>_NWC
<TKR>_PPE
<TKR>_Equity
<TKR>_Debt (or _Debt_Schedule)
Valuation >>               divider tab
<TKR>_Comps
<TKR>_Precedents
<TKR>_WACC
<TKR>_DCF
<TKR>_LBO                  (if relevant)
<TKR>_DEV                  (discounted equity value, optional)
<TKR>_FF                   football field
<TKR>_Valuation_Matrix     (optional)
Merger >> / JV_Deal >>     deal section, only for deal models
```

- Every sheet name starts with the ticker. A two-company deal model repeats the full block for each company (`CROX_...`, then `WWW_...`).
- Divider tabs end in `>>` and hold nothing (or one line of deal terms in the JV case).

## Sheet anatomy

Same top rows on every operating and valuation sheet:

| Row | Content |
|---|---|
| 2 | Company name |
| 3 | Sheet title with units, e.g. `Income Statement ($ millions)` |
| 4 | `Active Case` with `=Master!$C$10` (shows Street / Bull / Bear) |
| 6 | `For the Fiscal Year Ended`, first year typed, then `=EDATE(C6,12)` across |
| 8+ | Body |

- Column B holds labels. Column C is the first year.
- **Years:** 5 historical years (C:G), then the forecast. Crocs and DraftKings forecast about 5 years; TSMC runs its DCF out to 2040 for a long growth runway. 5 actual + 5 forecast is the default.
- Totals and subtotals are bold with a top border. Every main line has a `% Growth` and/or `% Margin` row under it.
- IS signs: costs are negative, so totals are plain `SUM`s.

## Case switch (Street / Bull / Bear)

`Master` holds the selector:

```
B10 = 1 (typed, blue)        C10 = =OFFSET(C10,$B$10,0)   -> returns "Street"
B11 Street = 1
B12 Bull   = 2
B13 Bear   = 3
```

Every forecast driver is a 4-row block:

```
% Margin   (live row)  H15 = =OFFSET(H15,$D$4,0)   or =OFFSET(H15,Master!$B$10,0)
Base / Street          H16 = 0.335   (blue input)
Bull                   H17 = 0.330
Bear                   H18 = 0.337
```

The live row offsets down by the case number, so changing one cell on `Master` reruns the whole model. Historical columns of the live row are calculated (e.g. `=C14/C$10`); projected columns use the OFFSET.

Deal models have a second selector for the deal case (DraftKings `JV Case Legend`, Crocs `Financing Case`).

## Color code

| Color | Meaning | Hex |
|---|---|---|
| Blue | Hard-coded input (historicals, assumptions) | `FF0000FF` |
| Black | Formula on the same sheet | theme text |
| Green | Formula that links to another sheet | `FF00B050` |

Measured across the three models: blue is almost always a number, green is almost always a cross-sheet formula. Keep this exact.

## How the sheets connect

```
Master (case) ──> every sheet row 4

Revenue ──> IS revenue
Assumptions (% of revenue drivers) ──> IS costs, tax
NWC (days) ──> BS working capital lines, CF change in NWC
PPE (capex % revenue, D&A % beginning PP&E) ──> BS PP&E, CF capex and D&A, IS D&A in EBITDA
Equity (SBC % revenue, payout % NI) ──> BS APIC and retained earnings, CF dividends
Debt (tranches, cash sweep) ──> BS debt, IS net interest, CF borrowings, BS cash check
CF ending cash ──> BS cash
```

Schedules pull historicals from the statements (`=TSM_BS!C11`) and push forecasts back (`=TSM_NWC!H9`). Forecast statements are never typed.

## Checks

- Balance check under the BS: `=ROUND(H25-H53,1)` must equal 0 in every year.
- Debt schedule cash check: `=ROUND(I30-TSM_CF!H40,1)` must equal 0.
- Circularity toggle on the debt sheet (`Circ = 1`). Interest uses `IF($C$7=1, AVERAGE(beginning, ending), beginning)`. Turn iterative calculation on in Excel. Setting the toggle to 0 breaks the loop if the model blows up.

## Units and labels

- `$ in millions, unless otherwise noted` in the title. Shares in millions. Prices in dollars.
- Fiscal year ends as real dates (`12/31/2026`), shown as `2026A` / `2026E`.
- Source and logic notes go in a comment column to the right (DraftKings does this well: "Q3 call: FY2027 guidance $650-750mm").
