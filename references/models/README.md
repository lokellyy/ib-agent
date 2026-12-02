# Model references

What the agent has learned from three real SIBC student models. Read this before building or editing any financial model. Read the file for the part you are building.

| File | What it covers |
|---|---|
| `architecture.md` | Tab order, sheet anatomy, case switch, color code, how sheets link, checks. **Always read.** |
| `operating-model.md` | The three statements and the schedules behind them: Assumptions, Revenue, NWC, PP&E, Equity, Debt |
| `valuation.md` | Comps, precedents, WACC, DCF, DEV, LBO, football field, valuation matrix, SOTP |
| `deals.md` | Merger model (synergies, accretion/dilution, paydown, ROIC) and JV / new-business models |
| `lessons.md` | Mistakes found in the examples and the rules that fix them |

## The example models

The workbooks live in `models/examples/`.

| File | Company | Deal / question | Tabs | Best example of |
|---|---|---|---|---|
| `TSMC_vFF.xlsx` | Taiwan Semiconductor (TSM) | Standalone buy case | 17 | Cleanest operating model. PxQ revenue build by node, full debt schedule with refinancing, 2-method DCF with sensitivity tables |
| `Project_Crocadialed.xlsx` | Crocs (CROX) + Wolverine (WWW) | Crocs acquires Wolverine | 55 | Two full company models, LBO, DEV, merger model, synergies, financing mix matrix, ROIC |
| `Team_Alyssa_Model_V59.xlsx` | DraftKings (DKNG) | Predictions joint venture | 28 | Segment revenue with written case notes, LBO, precedents, JV deal terms, bottom-up vs top-down build, SOTP |

All three share one template, so a model built from these notes will look like an SIBC model.

## Which example to copy

- Standalone stock pitch: TSMC
- Acquisition / merger: Crocadialed
- New business line, JV, or spin: DraftKings (JV tabs + SOTP)
- LBO: Crocadialed `CROX_LBO` (cleanest), DraftKings `LBO`
