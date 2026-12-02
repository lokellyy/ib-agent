# Valuation

## WACC (`_WACC`)

```
Market risk premium          6.0%   (blue)
Beta                         3-year or 2-year weekly
Risk-free rate               4.0%   (10-year Treasury)
Sensitivity adjustment       optional +/- bump
Cost of equity               = Rf + Beta x MRP + adj
Pre-tax cost of debt         (or implied from the debt schedule)
Tax rate                     21%
After-tax cost of debt       = (1 - t) x Kd
Total debt                   = debt schedule
Total equity                 = Master price x diluted shares
WACC                         = D/(D+E) x Kd(1-t) + E/(D+E) x Ke
```

## Trading comps (`_Comps`)

Two tables:

1. **Valuation:** company, ticker, price, shares, market cap, net debt, EV, then EV/Revenue, EV/EBITDA, P/E for LTM and 1 to 2 forward years.
2. **Operating:** revenue, growth, EBITDA, margin for the same years.

Stats rows: Low, 25th percentile, Mean, Median, 75th percentile, High. DraftKings groups peers by business (online betting, casino operators, prediction markets) and adds a weighted multiple with `SUMPRODUCT(multiples, weights)/SUM(weights)`. Use groups when the company has distinct segments.

Implied price = multiple x company metric, minus net debt, divided by diluted shares.

## Precedent transactions (`_Precedents`)

Columns: close date, target, acquirer, sector, deal value, EV, EV/LTM revenue, EV/LTM EBITDA. Note terminated deals (Crocs marks Capri / Tapestry "Terminated 11/14/2024"). Stats: Low, Q1 (`QUARTILE.INC(...,1)`), Mean, Median, Q3, High. Bridge: multiple x LTM EBITDA - debt + cash = equity value / diluted shares = implied price, then upside vs current.

## DCF (`_DCF`)

Control panel: tax rate, terminal multiple, perpetual growth rate, diluted shares, debt, cash, WACC (all linked).

```
Revenue, % growth
(-) COGS, (-) Opex, (+) D&A  -> EBITDA, % margin
(-) D&A                      -> EBIT, % margin
(-) Taxes                    -> NOPAT
(+) D&A
(-) CapEx
(-) Change in NWC
= Unlevered FCF, % margin, % growth
Discount period              =YEARFRAC(TODAY(), year end, 3)   (stub-period aware)
Discount factor              =1/(1+WACC)^period
PV of UFCF
```

Terminal value, both ways:

- **Gordon growth:** TV = UFCF_final x (1 + g) / (WACC - g). Show implied exit multiple.
- **Exit multiple:** TV = EBITDA_final x multiple. Show implied perpetual growth.

TSMC also uses a two-step growth (a middle period at a step-down growth rate before the perpetuity) for a company with a long high-growth runway.

Bridge: sum of PV of UFCF + PV of TV = EV, - debt + cash = equity value, / shares = implied price, upside vs current. Show the % of value from the terminal value.

Blend: `Gordon weight x upside + exit weight x upside` (TSMC: 60/40).

Sensitivity: Excel data tables (`TABLE()`), WACC on one axis in 25 bp steps, PGR or exit multiple on the other, output = upside / (downside). One table per method.

## Discounted equity value (`_DEV`)

Future share price from a forward multiple, discounted back at cost of equity:

```
EBITDA-based:   forward EBITDA x multiple + net cash = equity value / shares = future price
Earnings-based: forward EPS x P/E = future price
Present price = future price / (1 + Ke)^years
```

Run it for each case (Street, Bull, Management).

## LBO (`_LBO`)

```
Purchase:  unaffected price x (1 + premium) = offer price x diluted shares = equity purchase price
           + debt - cash = aggregate value, + fees (2%) = AV post-fees
           entry multiple = AV / EBITDA
Sources:   revolver, 1st lien TL (x EBITDA), 2nd lien TL (x EBITDA), excess cash, sponsor equity (plug)
Uses:      purchase equity, refinance debt, minimum cash, fees
Operating model: revenue to net income from the company IS, interest from the LBO debt
Levered FCF = NI + D&A - CapEx - change in NWC
Debt waterfall: cash available -> mandatory amort -> revolver -> 1st lien sweep (%) -> 2nd lien sweep (%) -> excess cash
Each tranche: BOP, drawdown, amort, sweep, EOP; interest = AVERAGE(BOP,EOP) x (SOFR + spread bps/10000)
Exit: EBITDA x exit multiple = AV, - debt + cash = sponsor equity
Returns: IRR and MOIC by exit year; sensitivity on entry premium vs exit multiple
```

For a pitch, the LBO usually solves for the price a sponsor could pay at a 20 to 25% IRR. That price becomes the "LBO" bar on the football field.

## Football field (`_FF`)

Rows (low / high implied share price): 52-week high/low, analyst targets, trading comps, precedents, LBO, DCF perpetuity, DCF exit multiple, DEV. Each row links to its source sheet. Bars = low as an invisible series + (high - low). Add the current price line and a blended price with upside.

## Valuation matrix (`_Valuation_Matrix`)

Offer price steps across the top or down the side; for each: premium to current, 30-day, 90-day and 52-week high; implied AV / revenue and AV / EBITDA for 2 years. Used for "what does this price mean" slides.

## Sum of the parts (`_SOTP`)

Value each business separately and add: core EV (EBITDA x multiple, low / mid / high), + the company's share of the new business (deal price or DCF), - net debt, / diluted shares = price, premium to current. Show "value per share for every $1bn of segment value" as a quick sensitivity.
