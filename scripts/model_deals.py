"""Merger model sheets for model_build.py (references/models/deals.md): synergies, accretion / dilution,
sources and uses, pro forma ownership and leverage. The acquirer is the main company, the target the second."""
from model_build import Sheet, SpecError


def build(m, acq, tgt, spec):
    d = spec.get('deal') or {}
    tab = 'FF7030A0'
    A, T = acq.ticker, tgt.ticker
    m.add_sheet(Sheet(m, 'Merger >>', f'{acq.name} / {tgt.name}: Transaction', series=False, divider=True, tab=tab))
    add_financing_case(m, d)
    build_synergies(m, tgt, d.get('synergies', {}), tab)

    M = m.add_sheet(Sheet(m, 'Merger', 'Accretion / Dilution Analysis ($ in millions, except per share)', company=tgt, tab=tab))
    v = lambda k, label, val, fmt='num', **kw: M.add(k, label, cells={'C': val}, value_col='C', fmt=fmt, **kw)
    M.section('Offer')
    v('tgt_px', f'{T} Current Share Price ($)', spec['target']['share_price'], fmt='usd', input_fill=True,
      note=spec['target'].get('price_source'))
    v('tgt_sh', f'{T} Diluted Shares Outstanding (mm)', spec['target']['diluted_shares'], input_fill=True)
    v('tgt_hi', f'{T} 52-Week High ($)', spec['target'].get('week52_high', spec['target']['share_price']), fmt='usd')
    v('prem', 'Offer Premium to Current', d.get('premium', 0.30), fmt='pct', input_fill=True)
    v('offer', 'Offer Price per Share ($)', '={tgt_px$}*(1+{prem$})', fmt='usd', bold=True)
    v('prem_hi', 'Premium to 52-Week High', '={offer$}/{tgt_hi$}-1', fmt='pct')
    v('eqp', 'Equity Purchase Price', '={offer$}*{tgt_sh$}', total=True)
    v('t_debt', f'(+) {T} Debt Assumed', '={BS:debt@LA}')
    v('t_cash', f'(-) {T} Cash Acquired', '={BS:cash@LA}')
    v('ev', 'Purchase Enterprise Value', '={eqp$}+{t_debt$}-{t_cash$}', total=True)
    v('ev_ltm', 'EV / LTM EBITDA', '={ev$}/{IS:ebitda@LA}', fmt='mult')
    v('ev_ntm', 'EV / NTM EBITDA', '={ev$}/{IS:ebitda@F1}', fmt='mult')
    v('pe', 'Offer Price / NTM EPS', '={offer$}/{IS:eps@F1}', fmt='mult')
    M.blank()
    M.section('Financing (Master financing case)')
    v('mix_cash', '% Cash', '={Master:fin_cash$}', fmt='pct')
    v('mix_debt', '% New Debt', '={Master:fin_debt$}', fmt='pct')
    v('mix_stock', '% Stock', '={Master:fin_stock$}', fmt='pct')
    v('mix_check', 'Financing Mix Check (must be 0)', '=ROUND({mix_cash$}+{mix_debt$}+{mix_stock$}-{one$},4)', fmt='pct2',
      check=True, bold=True)
    v('one', '100% (reference)', 1, fmt='pct')
    v('fee_pct', 'Transaction Fees (% of EV, paid in cash)', d.get('fees', 0.015), fmt='pct')
    v('fees', 'Transaction Fees', '={fee_pct$}*{ev$}')
    v('kd_new', 'Interest Rate on New Debt', d.get('new_debt_rate', 0.065), fmt='pct')
    v('r_cash', 'Pre-tax Return on Cash (foregone)', d.get('cash_rate', 0.02), fmt='pct')
    v('tax', 'Tax Rate', f'={{{A}/WACC:tax$}}', fmt='pct')
    v('acq_px', f'{A} Share Price ($)', '={Master:price$}', fmt='usd')
    v('acq_sh', f'{A} Diluted Shares Outstanding (mm)', '={Master:shares$}')
    M.blank()
    M.section('Sources and Uses')
    v('src_cash', f'{A} Cash on Hand', '={mix_cash$}*{eqp$}+{fees$}')
    v('src_debt', 'New Debt', '={mix_debt$}*{eqp$}')
    v('src_stock', f'{A} Stock Issued', '={mix_stock$}*{eqp$}')
    v('src_total', 'Total Sources', '={src_cash$}+{src_debt$}+{src_stock$}', total=True)
    v('use_eq', f'Purchase of {T} Equity', '={eqp$}')
    v('use_fees', 'Transaction Fees', '={fees$}')
    v('use_total', 'Total Uses', '={use_eq$}+{use_fees$}', total=True)
    v('su_check', 'Sources less Uses', '=ROUND({src_total$}-{use_total$},1)', check=True, bold=True)
    v('cash_ok', f'{A} Cash Left after Deal', f'={{{A}/BS:cash@LA}}-{{src_cash$}}',
      note='Negative means the cash portion needs more debt')
    M.blank()
    M.section('Pro Forma Ownership at Close')
    v('new_sh', 'New Shares Issued (mm)', '={src_stock$}/{acq_px$}')
    v('pf_sh0', 'Pro Forma Diluted Shares (mm)', '={acq_sh$}+{new_sh$}', total=True)
    v('own_acq', f'{A} Shareholders', '={acq_sh$}/{pf_sh0$}', fmt='pct')
    v('own_tgt', f'{T} Shareholders', '={new_sh$}/{pf_sh0$}', fmt='pct')
    v('xr', 'Implied Exchange Ratio (if all stock)', '={offer$}/{acq_px$}', fmt='factor')
    M.blank()

    M.section('Accretion / Dilution')
    M.add('acq_ni', f'{A} Net Income', fcst=f'={{{A}/IS:ni}}')
    M.add('tgt_ni', f'{T} Net Income', fcst='={IS:ni}')
    M.add('syn', '(+) Synergies, After Tax', fcst='={Synergies:phased}*(1-{tax$})')
    M.add('cta', '(-) Costs to Achieve, After Tax', fcst='=-{Synergies:cta}*(1-{tax$})')
    M.add('forgone', '(-) Foregone Interest on Cash, After Tax', fcst='=-{src_cash$}*{r_cash$}*(1-{tax$})')
    M.add('new_int', '(-) Interest on New Debt, After Tax', fcst='=-{src_debt$}*{kd_new$}*(1-{tax$})',
          note='New debt held flat; no paydown assumed')
    M.add('pf_ni', 'Pro Forma Net Income', fcst='=SUM({acq_ni}:{new_int})', total=True)
    M.blank()
    M.add('acq_shares', f'{A} Diluted Shares (mm)', fcst=f'={{{A}/IS:shares}}')
    M.add('new_shares', '(+) New Shares Issued (mm)', fcst='={new_sh$}')
    M.add('pf_shares', 'Pro Forma Diluted Shares (mm)', fcst='={acq_shares}+{new_shares}', total=True)
    M.blank()
    M.add('sa_eps', f'{A} Standalone EPS ($)', fcst=f'={{{A}/IS:eps}}', fmt='usd')
    M.add('pf_eps', 'Pro Forma EPS ($)', fcst='={pf_ni}/{pf_shares}', fmt='usd', bold=True)
    M.add('acc', 'Accretion / (Dilution) ($)', fcst='={pf_eps}-{sa_eps}', fmt='usd')
    M.add('acc_pct', 'Accretion / (Dilution) (%)', fcst='={pf_eps}/{sa_eps}-1', fmt='pct', bold=True)
    M.add('acc_flag', 'Accretive?', fcst='=IF({acc}>=0,"Accretive","Dilutive")', fmt='gen')
    M.blank()
    M.section('Pro Forma Leverage')
    M.add('pf_debt', 'Pro Forma Total Debt', fcst=f'={{{A}/BS:debt}}+{{BS:debt}}+{{src_debt$}}')
    M.add('pf_ebitda', 'Pro Forma EBITDA (with synergies)', fcst=f'={{{A}/IS:ebitda}}+{{IS:ebitda}}+{{Synergies:phased}}')
    M.add('pf_lev', 'Pro Forma Debt / EBITDA', fcst='={pf_debt}/{pf_ebitda}', fmt='mult', bold=True)
    M.add('sa_lev', f'{A} Standalone Debt / EBITDA', fcst=f'={{{A}/BS:debt}}/{{{A}/IS:ebitda}}', fmt='mult')
    M.blank()
    M.section('Value Creation (ROIC vs. WACC)')
    M.add('pf_nopat', 'Target EBIT plus Synergies, After Tax', fcst='=({IS:ebit}+{Synergies:phased})*(1-{tax$})')
    M.add('roic', 'Return on Purchase Price (incl. fees)', fcst='={pf_nopat}/({ev$}+{fees$})', fmt='pct', bold=True)
    M.add('wacc', f'{A} WACC', fcst=f'={{{A}/WACC:wacc$}}', fmt='pct')
    M.add('spread', 'ROIC less WACC', fcst='={roic}-{wacc}', fmt='pct')
    m.checks += [(M.name, 'mix_check'), (M.name, 'su_check')]


def add_financing_case(m, d):
    MS = m.by_name['Master']
    mixes = d.get('financing_cases') or [
        dict(name='All Cash and Debt', cash=0.40, debt=0.60, stock=0.0),
        dict(name='Balanced', cash=0.25, debt=0.40, stock=0.35),
        dict(name='All Stock', cash=0.0, debt=0.0, stock=1.0)]
    if len(mixes) != 3:
        raise SpecError('deal.financing_cases: give exactly 3 cases')
    MS.blank()
    MS.add(None, 'Financing Case Legend', bold=True)
    MS.add('fin_case', 'Active Financing Case (1-3)', cells={'C': d.get('financing_case', 2)}, value_col='C', fmt='flag',
           input_fill=True)
    MS.add('fin_hdr', 'Case', cells={'C': '% Cash', 'D': '% Debt', 'E': '% Stock'}, header=True, fmt='gen')
    MS.add('fin_live', 'Active', cells={c: f'=OFFSET({c}{{r}},{{fin_case$}},0)' for c in 'CDE'}, fmt='pct', bold=True)
    for i, mx in enumerate(mixes):
        MS.add(f'fin_{i + 1}', f'{i + 1}. {mx["name"]}', cells={'C': mx['cash'], 'D': mx['debt'], 'E': mx['stock']},
               fmt='pct')
    MS.add('fin_cash', None, cells={'C': '={fin_live@C}'}, value_col='C', fmt='pct')
    MS.add('fin_debt', None, cells={'C': '={fin_live@D}'}, value_col='C', fmt='pct')
    MS.add('fin_stock', None, cells={'C': '={fin_live@E}'}, value_col='C', fmt='pct')
    MS.keys['fin_cash'].label = 'Active % Cash'
    MS.keys['fin_debt'].label = 'Active % Debt'
    MS.keys['fin_stock'].label = 'Active % Stock'


def build_synergies(m, tgt, s, tab):
    S = m.add_sheet(Sheet(m, 'Synergies', 'Synergies ($ in millions)', company=tgt, tab=tab))
    nf = m.nf
    pct = lambda name, default: tgt.case_of(s.get(name, default), f'synergies.{name}')
    S.add('revenue', 'Target Revenue', hist='={IS:revenue}', fcst='={IS:revenue}')
    S.add('cogs', 'Target Cost of Goods Sold', hist='=-{IS:cogs}', fcst='=-{IS:cogs}')
    S.add('sga', 'Target SG&A', hist='=-{IS:sga}', fcst='=-{IS:sga}')
    S.blank()
    S.add('cogs_syn', 'COGS Synergies', fcst='={cogs_pct}*{cogs}', bold=True)
    S.case_block('cogs_pct', '% of Target COGS', None, pct('cogs_pct', 0.02), notes=_notes(s, 'cogs_pct'))
    S.blank()
    S.add('sga_syn', 'SG&A Synergies', fcst='={sga_pct}*{sga}', bold=True)
    S.case_block('sga_pct', '% of Target SG&A', None, pct('sga_pct', 0.08), notes=_notes(s, 'sga_pct'))
    S.blank()
    S.add('rev_syn', 'Revenue Synergies (EBITDA contribution)', fcst='={rev_pct}*{revenue}*{flow$}', bold=True)
    S.case_block('rev_pct', '% of Target Revenue', None, pct('revenue_pct', 0.0), notes=_notes(s, 'revenue_pct'),
                 note='Kept at or near zero in the base case: boards discount revenue synergies')
    S.add('flow', 'Flow-through Margin on Revenue Synergies', cells={'C': s.get('flow_through', 0.30)}, value_col='C',
          fmt='pct')
    S.blank()
    S.add('runrate', 'Run-Rate Synergies', fcst='={cogs_syn}+{sga_syn}+{rev_syn}', total=True)
    ramp = s.get('ramp', [0.25, 0.50, 1.0, 1.0, 1.0])
    if len(ramp) != nf:
        raise SpecError(f'deal.synergies.ramp needs {nf} values')
    S.add('ramp', 'Phase-in (% of run-rate)', fcst=ramp, fmt='pct')
    S.add('phased', 'Phased Synergies (pre-tax)', fcst='={runrate}*{ramp}', total=True)
    S.blank()
    S.add('cta_x', 'Total Costs to Achieve (x final run-rate synergies)', cells={'C': s.get('cost_to_achieve', 1.0)},
          value_col='C', fmt='mult', note='Severance, retention, systems, facility closures')
    cta_split = s.get('cta_timing', [0.5, 0.35, 0.15] + [0.0] * (nf - 3))
    S.add('cta_t', 'Costs to Achieve Timing (% of total)', fcst=cta_split[:nf], fmt='pct')
    S.add('cta', 'Costs to Achieve (pre-tax, one-time)', fcst='={cta_x$}*{runrate@LF}*{cta_t}', total=True)
    S.add('cta_tie', 'Timing Check (must be 0)', cells={'C': '=ROUND(SUM({cta_t@F1:LF})-{one$},4)'}, value_col='C',
          fmt='pct2', check=True)
    S.add('one', '100% (reference)', cells={'C': 1}, value_col='C', fmt='pct')
    m.checks.append((S.name, 'cta_tie'))


def _notes(s, name):
    v = s.get(name)
    return v.get('notes') if isinstance(v, dict) else None
