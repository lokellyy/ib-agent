# Operating model: statements and schedules

Formulas below use TSMC cell references (year columns C:G actual, H onward forecast) to show the pattern.

## Income statement (`_IS`)

```
Total Revenue                 =TSM_Revenue!H8
  % Growth                    =H8/G8-1
Cost of Goods Sold            =-TSM_Assumptions!H14
Gross Profit                  =SUM(H12,H8)        % Margin, % Growth
SG&A                          =-TSM_Assumptions!H20
R&D                           =-TSM_Assumptions!H26
Other Operating, Net          =-TSM_Assumptions!H32
Total Operating Expenses      =SUM(H19:H21)
Operating Income (EBIT)       =H22+H14            % Margin, % Growth
Net Interest Expense          =TSM_Debt!I113
Income from Affiliates / FX / Other   from Assumptions
Earnings Before Taxes         =H24+SUM(H29:H32)
Provision for Income Tax      =-TSM_Assumptions!H56
Minority Interest
Net Income                    =SUM(H34,H38:H39)
EBITDA block                  EBIT + D&A (=-TSM_PPE!H11)
```

Costs come from Assumptions as positive numbers and are flipped negative on the IS.

## Assumptions (`_Assumptions`)

One block per IS line: the historical value pulled from the IS, its ratio to revenue, and the case block.

```
Cost of Goods Sold     C14 = =-TSM_IS!C12        H14 = =H15*H$10
  % Margin             C15 = =C14/C$10           H15 = =OFFSET(H15, case, 0)
  Base                 H16 = 0.335
  Bull                 H17 = 0.330
  Bear                 H18 = 0.337
```

Drivers used in the examples: COGS, SG&A, R&D, other opex as % of revenue; tax as % of revenue (TSMC) or % of EBT (better, see lessons); affiliate income % of revenue.

## Revenue (`_Revenue`)

Three styles, pick by company:

1. **Price x quantity by product** (TSMC, by chip node). For each node: Shipments (prior x (1 + growth)), ASP (prior x (1 + growth)), Revenue = ASP x Shipments / 1000, % of total. Growth for both has its own case block. Ends with a reconciliation: total units, blended ASP, total revenue, and a split by end market (HPC, smartphone, IoT) as % of revenue.
2. **Segment growth** (DraftKings: Sportsbook, iGaming, Other). Revenue = prior x (1 + growth), case block per segment. Each case row carries a one-line written rationale ("Bull: more states legalize iCasino..."). Copy that habit.
3. **Customer cohort** (DraftKings JV bottom-up): beginning customers + new - churn = ending; average customers x volume per customer = volume; volume x take rate = gross revenue; less promotions = net revenue.

Always cross-check a new build against guidance or consensus (DraftKings JV ties top-down to the $700mm guidance midpoint and shows the gap to bottom-up).

## Net working capital (`_NWC`)

```
Current assets: AR, Inventory, Other         (pulled from BS)
Current liabilities: AP, Accrued, Taxes, Other
Net Working Capital                          = assets - liabilities
Change in NWC                                = prior NWC - current NWC   (cash impact sign)

Drivers (each with case block):
AR days          = AR / Revenue * 365
Inventory days   = Inventory / COGS * 365      (TSMC used revenue; COGS is correct)
AP days          = AP / COGS * 365
Accrued days     = Accrued / Revenue * 365
Forecast balance = days / 365 * Revenue (or COGS)
```

## PP&E (`_PPE`)

```
Beginning Net PP&E          = prior ending
+ CapEx                     = Capex % revenue x revenue      (case block)
- D&A                       = D&A % beginning PP&E x beginning PP&E   (case block)
+ Other
Ending Net PP&E             -> BS
```

## Equity (`_Equity`)

```
APIC:              beginning + SBC (% of revenue, case block) + adjustments = ending -> BS
Retained earnings: beginning + net income - dividends (payout % of NI, case block) = ending -> BS
```

Add a buyback line here when the company repurchases stock (none of the examples model one).

## Debt (`_Debt` / `_Debt_Schedule`)

Top block, the cash waterfall:

```
Net Income + D&A - CapEx - Change in NWC + other = Free Cash Flow
Beginning cash
+ Levered FCF (after dividends, other financing)
+ Debt issuance
- Minimum cash balance
= Cash available for debt paydown
- Mandatory amortization
= Cash available for discretionary paydown
- Discretionary paydown (sweep)
+ Minimum cash, + non-cash interest
= Ending cash        -> check against CF ending cash
```

One block per tranche (TSMC has 5: domestic bonds, US bonds, bank loans, new refi bonds, new senior notes):

```
Inputs (col E): maturity, cash sweep Yes/No, coupon, amortization type, fixed/floating, refinancing flag, opening balance, facility fee (bps), financing fees
Beginning balance
(+) Issuance / drawdown
(-) Mandatory amortization
(-) Optional paydown         =IF(sweep="Yes", -MIN(MAX(0, cash available), balance), 0)
Ending balance
Cash interest                =coupon * IF(circ=1, AVERAGE(beg, end), beg)
Facility fee, fee amortization
Total interest expense
```

Summary block: interest income on cash, total interest expense, net interest (-> IS), total debt, current portion and long-term debt (-> BS), net issuance (-> CF), implied cost of debt.

Floating debt: rate = SOFR curve row + spread in bps.

## Cash flow statement (`_CF`)

```
Net income
D&A                       =-TSM_PPE!H11
SBC                       =TSM_Equity!H29
Change in NWC             =TSM_NWC!H25
Cash from operations
CapEx                     =-TSM_PPE!H10
Other investing
Cash from investing
Dividends                 =TSM_Equity!H18
Net borrowings            =TSM_Debt!I122
Other financing
Cash from financing
Beginning cash, FX, net change, ending cash   -> BS cash
```
