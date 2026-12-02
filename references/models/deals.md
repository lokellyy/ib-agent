# Deal models

## Merger model (Crocadialed: Crocs acquires Wolverine)

Build a full operating model for both companies first. Then:

### Synergies (`WWW_Synergies`)

```
Target revenue, COGS, SG&A             (linked)
Revenue synergy %   (case block)       x target revenue
COGS synergy %      (case block)       x target COGS
SG&A synergy %      (case block)       x target SG&A
Total run-rate synergies
Ramp by year (25% -> 50% -> 100%)
Phased synergies
One-time costs to achieve: severance (~20% of synergies), retention (~10%), training, facility closures, restructuring
Annualized cost to achieve (spread over ~3 years)
```

Keep revenue synergies at or near zero in the base case. Bankers and boards discount them.

### Accretion / dilution (`WWW_Merger`)

```
Offer: current target price x (1 + premium) = offer price x target FDSO = equity purchase price
       + target debt - target cash = purchase AV; implied forward AV / EBITDA
Financing mix (% cash / % debt / % stock): from the Master financing case
Shares issued = stock consideration / acquirer share price

Acquirer net income
+ Target net income
+ After-tax synergies
- Cost to achieve
- Foregone interest on cash used  (= cash used x return on cash)
- Interest on new debt            (from paydown sheet)
= Pro forma net income
/ (acquirer FDSO + new shares) = pro forma EPS
vs acquirer standalone EPS -> accretion / (dilution) $ and %
Pro forma leverage = pro forma debt / combined EBITDA, vs standalone
```

Show premiums to 30-day, 90-day, 1-year average and LTM high next to the offer price.

### Paydown (`WWW_Paydown`)

Combined EBITDA + synergies - D&A - interest (existing, foregone, new) - taxes = net income; + D&A - CapEx - NWC = levered FCF; then a schedule for the new term loan (SOFR + spread) with discretionary paydown from excess cash.

### ROIC (`ROIC`)

Synergized EBIT x (1 - t) = NOPAT. Invested capital = existing debt + new debt + existing equity + stock issued + non-operating cash. ROIC vs WACC: the deal creates value only if ROIC beats WACC within a few years.

### Acquisition value matrix

Rows = offer price steps, columns = financing mixes (e.g. 25% equity / 15% cash / 60% debt). Cells = implied AV / EBITDA and accretion or dilution. This is the slide that picks the price.

## JV / new business model (DraftKings Predictions JV)

```
JV_Deal >>        deal terms: guided revenue range, deal multiple, pre-money, partners and ownership,
                  post-money = pre-money / (1 - partner ownership), cash raised
JV_Assumptions    every driver with case blocks and a source note per row
JV_BottomUp       customer cohort build -> full IS -> EBITDA -> capex -> FCF
JV_DCF_BottomUp   DCF on that FCF
JV_TopDown        market size x share x revenue per $ -> same IS lines
JV_DCF_TopDown    DCF on that FCF
JV_Comps          peers for the new business
DKNG_SOTP         core business + parent's stake in the JV
```

Two independent builds that land close to each other (DraftKings: top-down vs bottom-up within 1%) are the strongest evidence a new-business forecast is reasonable. Use `IF(OR(prior<=0, current<0), "NM", current/prior-1)` for growth and margins when early numbers are negative.
