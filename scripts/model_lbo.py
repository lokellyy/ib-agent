"""LBO and sum-of-the-parts sheets for model_build.py (references/models/valuation.md)."""
from model_build import Sheet, SpecError, last_only

STEPS = (-2, -1, 0, 1, 2)


def build_lbo(m, co, L, tab):
    S = m.add_sheet(Sheet(m, 'LBO', 'Leveraged Buyout Analysis ($ in millions, except per share)', company=co, tab=tab))
    v = lambda k, label, val, fmt='num', **kw: S.add(k, label, cells={'C': val}, value_col='C', fmt=fmt, **kw)
    tr = L.get('tranches') or [dict(name='Term Loan B', multiple=4.0, rate=0.075, amortization=0.01, sweep=1),
                                dict(name='Senior Notes', multiple=1.5, rate=0.085, amortization=0, sweep=0)]
    S.section('Purchase Price')
    v('px0', 'Unaffected Share Price ($)', '={Master:price$}', fmt='usd')
    v('prem', 'Offer Premium', L.get('premium', 0.30), fmt='pct', input_fill=True)
    v('offer', 'Offer Price per Share ($)', '={px0$}*(1+{prem$})', fmt='usd', bold=True)
    v('shares', 'Diluted Shares Outstanding (mm)', '={Master:shares$}')
    v('eqp', 'Equity Purchase Price', '={offer$}*{shares$}', total=True)
    v('old_debt', '(+) Existing Debt Refinanced', '={BS:debt@LA}')
    v('old_cash', '(-) Existing Cash', '={BS:cash@LA}')
    v('ev', 'Purchase Enterprise Value', '={eqp$}+{old_debt$}-{old_cash$}', total=True)
    v('ltm', 'LTM EBITDA', '={IS:ebitda@LA}')
    v('entry_x', 'Entry Multiple (EV / LTM EBITDA)', '={ev$}/{ltm$}', fmt='mult')
    v('fee_pct', 'Transaction Fees (% of EV)', L.get('fees', 0.02), fmt='pct')
    v('fees', 'Transaction Fees', '={fee_pct$}*{ev$}')
    v('min_cash', 'Minimum Cash Left on Balance Sheet', L.get('min_cash', 200))
    S.blank()
    S.section('Sources and Uses')
    for i, t in enumerate(tr):
        p = f'd{i + 1}'
        v(f'{p}_x', f'{t["name"]} (x LTM EBITDA)', t['multiple'], fmt='mult')
        v(f'{p}_amt', f'{t["name"]}', f'={{{p}_x$}}*{{ltm$}}')
        v(f'{p}_rate', f'{t["name"]} Interest Rate', t['rate'], fmt='pct', note=t.get('note'))
        v(f'{p}_am', f'{t["name"]} Amortization (% of original per year)', t.get('amortization', 0), fmt='pct')
        v(f'{p}_sw', f'{t["name"]} Cash Sweep (1 = yes)', int(t.get('sweep', 0)), fmt='flag')
    debt_sum = '+'.join(f'{{d{i + 1}_amt$}}' for i in range(len(tr)))
    v('new_debt', 'Total New Debt', '=' + debt_sum, total=True)
    v('cash_used', 'Existing Cash Used', '={old_cash$}-{min_cash$}')
    v('sponsor', 'Sponsor Equity (plug)', '={uses$}-{new_debt$}-{cash_used$}', bold=True)
    v('sources', 'Total Sources', '={new_debt$}+{cash_used$}+{sponsor$}', total=True)
    v('uses', 'Total Uses (equity purchase + refinance debt + fees)', '={eqp$}+{old_debt$}+{fees$}', total=True)
    v('su_check', 'Sources less Uses', '=ROUND({sources$}-{uses$},1)', check=True, bold=True)
    v('equity_pct', 'Sponsor Equity % of Total Sources', '={sponsor$}/{sources$}', fmt='pct')
    S.blank()

    S.section('Operating Model and Levered Free Cash Flow')
    S.add('ebitda', 'EBITDA', hist='={IS:ebitda}', fcst='={IS:ebitda}')
    S.add('da', '(-) Depreciation and Amortization', fcst='=-{IS:da}')
    S.add('ebit', 'EBIT', fcst='={ebitda}+{da}', total=True)
    S.add('int', '(-) Interest Expense', fcst='=-(' + '+'.join(f'{{d{i + 1}_int}}' for i in range(len(tr))) + ')')
    S.add('ebt', 'Pre-tax Income', fcst='={ebit}+{int}', total=True)
    S.add('tax', '(-) Taxes', fcst='=-MAX(0,{ebt})*{WACC:tax$}')
    S.add('ni', 'Net Income', fcst='={ebt}+{tax}', total=True)
    S.add('da2', '(+) Depreciation and Amortization', fcst='=-{da}')
    S.add('capex', '(-) Capital Expenditures', fcst='=-{PPE:capex}')
    S.add('nwc', '(+/-) Change in Net Working Capital', fcst='={NWC:change}')
    S.add('lfcf', 'Levered Free Cash Flow', fcst='={ni}+{da2}+{capex}+{nwc}', total=True)
    S.blank()
    S.section('Debt Paydown')
    S.add('cash_beg', 'Beginning Cash', fcst='={cash_end@p}')
    S.add('mand', '(-) Mandatory Amortization', fcst='=' + '+'.join(f'{{d{i + 1}_mand}}' for i in range(len(tr))))
    S.add('avail', 'Cash Available for Sweep', fcst='={cash_beg}+{lfcf}+{mand}-{min_cash$}', total=True)
    left = 'avail'
    for i, t in enumerate(tr):
        p = f'd{i + 1}'
        S.add(f'{p}_beg', f'{t["name"]}: Beginning', fcst=f'={{{p}_end@p}}')
        S.add(f'{p}_mand', '(-) Mandatory Amortization', fcst=f'=-MIN({{{p}_beg}},{{{p}_am$}}*{{{p}_amt$}})')
        S.add(f'{p}_sweep', '(-) Cash Sweep', fcst=f'=IF({{{p}_sw$}}=1,-MIN(MAX(0,{{{left}}}),{{{p}_beg}}+{{{p}_mand}}),0)')
        S.add(f'{p}_end', f'{t["name"]}: Ending', hist=last_only(m, f'={{{p}_amt$}}'),
              fcst=f'={{{p}_beg}}+{{{p}_mand}}+{{{p}_sweep}}', total=True)
        S.add(f'{p}_int', 'Interest Expense',
              fcst=f'={{{p}_rate$}}*IF({{Debt:circ$}}=1,AVERAGE({{{p}_beg}},{{{p}_end}}),{{{p}_beg}})')
        S.add(f'{p}_left', 'Cash Left after This Tranche', fcst=f'={{{left}}}+{{{p}_sweep}}', italic=True)
        left = f'{p}_left'
    S.add('cash_end', 'Ending Cash', hist=last_only(m, '={min_cash$}'),
          fcst='={cash_beg}+{lfcf}+{mand}+' + '+'.join(f'{{d{i + 1}_sweep}}' for i in range(len(tr))), total=True)
    ends = '+'.join(f'{{d{i + 1}_end}}' for i in range(len(tr)))
    S.add('tot_debt', 'Total Debt', hist=last_only(m, '=' + ends), fcst='=' + ends, total=True)
    S.add('lev', 'Total Debt / EBITDA', hist=last_only(m, '={tot_debt}/{ebitda}'), fcst='={tot_debt}/{ebitda}', fmt='mult')
    S.blank()

    S.section('Returns (exit at the end of the forecast)')
    v('exit_x', 'Exit Multiple (EV / EBITDA)', L.get('exit_multiple', '={entry_x$}'), fmt='mult', input_fill=True,
      note='Defaults to the entry multiple')
    v('exit_ebitda', 'Exit-Year EBITDA', '={ebitda@LF}')
    v('exit_ev', 'Exit Enterprise Value', '={exit_ebitda$}*{exit_x$}')
    v('exit_debt', '(-) Debt at Exit', '={tot_debt@LF}')
    v('exit_cash', '(+) Cash at Exit', '={cash_end@LF}')
    v('exit_eq', 'Sponsor Exit Equity', '={exit_ev$}-{exit_debt$}+{exit_cash$}', total=True)
    v('years', 'Holding Period (years)', '=COUNT({ebitda@F1:LF})', fmt='days')
    S.add('cf', 'Sponsor Cash Flows', hist=last_only(m, '=-{sponsor$}'),
          fcst=f'=IF({{c}}$6={m.fcst_cols[-1]}$6,{{exit_eq$}},0)')
    v('moic', 'MOIC', '={exit_eq$}/{sponsor$}', fmt='mult', bold=True)
    v('irr', 'IRR', '=IRR({cf@LA:LF})', fmt='pct', bold=True)
    S.blank()
    S.section('Price a Sponsor Can Pay')
    v('irr_lo', 'Target IRR (low)', L.get('target_irr_low', 0.20), fmt='pct')
    v('irr_hi', 'Target IRR (high)', L.get('target_irr_high', 0.25), fmt='pct')
    for key, irr in (('px_lo_irr', 'irr_lo'), ('px_hi_irr', 'irr_hi')):
        need = f'{{exit_eq$}}/(1+{{{irr}$}})^{{years$}}'
        eqp = (f'({need}+{{new_debt$}}+{{cash_used$}}-{{old_debt$}}-{{fee_pct$}}*({{old_debt$}}-{{old_cash$}}))'
               f'/(1+{{fee_pct$}})')
        v(key, f'Implied Offer Price at {"low" if irr == "irr_lo" else "high"} target IRR ($)', f'={eqp}/{{shares$}}',
          fmt='usd', bold=True, note='Debt is sized on EBITDA, so exit equity does not depend on the price paid')
    S.blank()

    # IRR sensitivity: offer premium (down) vs exit multiple (across), closed form
    v('p_step', 'Premium Step', L.get('premium_step', 0.05), fmt='pct')
    v('x_step', 'Exit Multiple Step', L.get('multiple_step', 0.5), fmt='mult')
    S.add('s_title', 'IRR: Offer Premium (down) vs. Exit Multiple (across)', bold=True)
    cols = ['D', 'E', 'F', 'G', 'H']
    S.add('s_hdr', 'Premium', cells={c: _step('exit_x', 'x_step', k) for c, k in zip(cols, STEPS)}, fmt='mult', header=True)
    for i, k in enumerate(STEPS):
        cells = {'C': _step('prem', 'p_step', k)}
        for c in cols:
            eqp = '{px0$}*(1+$C{r})*{shares$}'
            spon = f'({eqp}+{{old_debt$}}+{{fee_pct$}}*({eqp}+{{old_debt$}}-{{old_cash$}})-{{new_debt$}}-{{cash_used$}})'
            exit_eq = f'({{exit_ebitda$}}*{{s_hdr@{c}}}-{{exit_debt$}}+{{exit_cash$}})'
            cells[c] = f'=({exit_eq}/{spon})^(1/{{years$}})-1'
        S.add(f's{i + 1}', None, cells=cells, fmt='pct')
    m.checks.append((S.name, 'su_check'))

    def fmt_after(ws, S=S):
        from model_build import FMT
        for i in range(5):
            ws[f'C{S.keys[f"s{i + 1}"].r}'].number_format = FMT['pct']
    S.after = [fmt_after]


def _step(center, step, k):
    if k == 0:
        return f'={{{center}$}}'
    sign = '+' if k > 0 else '-'
    mult = f'{abs(k)}*' if abs(k) != 1 else ''
    return f'={{{center}$}}{sign}{mult}{{{step}$}}'


def build_sotp(m, co, sp, tab):
    S = m.add_sheet(Sheet(m, 'SOTP', 'Sum of the Parts ($ in millions, except per share)', company=co, series=False, tab=tab))
    parts = sp.get('parts') or []
    if not parts:
        raise SpecError('sotp: give at least one part')
    S.add('hdr', 'Business', cells={'C': 'Metric', 'D': 'Value', 'E': 'Low (x)', 'F': 'Mid (x)', 'G': 'High (x)',
                                    'H': 'EV Low', 'I': 'EV Mid', 'J': 'EV High'}, header=True, fmt='gen')
    for i, p in enumerate(parts):
        lo, mid, hi = p['multiples']
        S.add(f'p{i + 1}', p['name'], cells={'C': p.get('metric', 'EBITDA NTM'), 'D': p['value'], 'E': lo, 'F': mid,
                                             'G': hi, 'H': '=$D{r}*E{r}', 'I': '=$D{r}*F{r}', 'J': '=$D{r}*G{r}'},
              note=p.get('note'))
    n = len(parts)
    S.add('ev', 'Total Enterprise Value', cells={c: f'=SUM({{p1@{c}}}:{{p{n}@{c}}})' for c in 'HIJ'}, total=True)
    S.add('nd', '(-) Net Debt', cells={c: '={BS:cash@LA}-{BS:debt@LA}' for c in 'HIJ'})
    S.add('eq', 'Equity Value', cells={c: f'={{ev@{c}}}+{{nd@{c}}}' for c in 'HIJ'}, total=True)
    S.add('sh', 'Diluted Shares Outstanding (mm)', cells={c: '={Master:shares$}' for c in 'HIJ'})
    S.add('px_raw', 'Implied Share Price ($)', cells={c: f'={{eq@{c}}}/{{sh@{c}}}' for c in 'HIJ'}, fmt='usd', bold=True)
    S.add('prem', 'Premium / (Discount) to Current', cells={c: f'={{px_raw@{c}}}/{{Master:price$}}-1' for c in 'HIJ'},
          fmt='pct')
    # the football field reads Low / Mid / High from columns C / D / E of this row
    S.add('px', 'Implied Share Price: Low / Mid / High ($)',
          cells={'C': '={px_raw@H}', 'D': '={px_raw@I}', 'E': '={px_raw@J}'}, fmt='usd')
    S.add('per_bn', 'Value per Share of Each $1bn of Segment Value ($)', cells={'C': '={unit$}/{Master:shares$}'},
          value_col='C', fmt='usd')
    S.add('unit', '$1bn in $ millions', cells={'C': 1000}, value_col='C', fmt='int')

    def fmt_after(ws, S=S):
        from model_build import FMT
        for i in range(n):
            for c in 'EFG':
                ws[f'{c}{S.keys[f"p{i + 1}"].r}'].number_format = FMT['mult']
    S.after = [fmt_after]
