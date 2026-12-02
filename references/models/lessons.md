# Lessons from the example models

Things the examples got wrong or could do better. A generated model should avoid all of these.

## Formula logic

1. **Label matches formula.** TSMC's CF row 8 says "Earnings Before Tax" but links to net income, then adds back tax and subtracts taxes paid. Start the CF at net income and label it net income.
2. **Tax on pre-tax income, not revenue.** TSMC forecasts tax as % of revenue. Use effective tax rate x EBT so taxes move with interest and margins.
3. **Inventory and payables days use COGS.** TSMC used revenue for every day count.
4. **No hard-codes inside formulas.** Examples: `=-F22*(0.21)` (Crocs paydown), `=SUM(F39:F41)*0.2` for severance, `(DCF!C9-0.01)` and `(DCF!C8-2)` in the DraftKings football field, `=-0.0638...` typed as a formula in TSMC PP&E. Put each number in a blue input cell and reference it.
5. **Use EDATE for dates.** Crocs LBO and merger tabs use `=G30+365`, which drifts a day in leap years (one header already shows 12/30/2028). Use `=EDATE(G30,12)`.
6. **One source for each input.** Share price and shares outstanding live on `Master` only. Tax rate lives in one place (WACC or DCF control panel).
7. **Wire every case selector.** Every projected driver's live row must use the OFFSET pattern. A number typed in the live row silently ignores the case switch.
8. **Pull comps from data, not memory.** Trading multiples are typed (fine), but put the as-of date and source (FactSet / Bloomberg / CapIQ) on the sheet.

## Structure

9. **Keep `Master` small.** Crocs' `Master` grew to 1,500 rows of cached price history. Put price history on its own `Price_Data` sheet.
10. **Title every sheet correctly.** TSMC `PPE` is titled "Net Working Capital Schedule".
11. **Spelling in labels** shows up on slides: "Lont-Term Debt", "Cupon Rate", "Opening Blanace", "Lein", "Aquisition", "Syndergies", "Statments". Run a spell check on column B before sending.
12. **Checks visible.** Balance check and cash check on every forecast year, conditional format red when not zero, and a single "Model checks" cell on `Master` that sums them.
13. **Notes column.** DraftKings' right-hand notes ("Q3 call: ...") make the model easy to defend. Do it everywhere.

## Valuation

14. **Show terminal value share** of EV, implied exit multiple (for Gordon) and implied growth (for exit multiple). Flag if TV is over ~75% of EV.
15. **Mid-year convention** is optional but say which you use.
16. **Football field ranges should come from sensitivities**, not hand-typed offsets.
