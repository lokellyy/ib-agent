"""Valuation sheets for model_build.py: WACC, DCF, trading comps, precedents, LBO, SOTP, football field.
Layout and formulas follow references/models/valuation.md and lessons.md."""
import datetime as dt

from openpyxl.chart import BarChart, Reference

from model_build import Sheet, SpecError, _date, _q

STEPS = (-2, -1, 0, 1, 2)


def _panel(m, co, key, title, tab):
    return m.add_sheet(Sheet(m, key, title, company=co, series=False, tab=tab))


def _series(m, co, key, title, tab):
    return m.add_sheet(Sheet(m, key, title, company=co, tab=tab))


def step_formula(center, step, k):
    if k == 0:
        return f'={{{center}$}}'
    return f'={{{center}$}}{"+" if k > 0 else "-"}{abs(k) if abs(k) != 1 else ""}{"*" if abs(k) != 1 else ""}{{{step}$}}'


def build(m, co, spec, tab='FF375623'):
    m.add_sheet(Sheet(m, 'Valuation >>', 'Valuation', series=False, divider=True, tab=tab))
    build_wacc(m, co, spec.get('wacc', {}), tab)
    build_dcf(m, co, spec.get('dcf', {}), tab)
    if spec.get('comps'):
        build_comps(m, co, spec['comps'], tab)
    if spec.get('precedents'):
        build_precedents(m, co, spec['precedents'], tab)
    if spec.get('lbo'):
        build_lbo(m, co, spec['lbo'], tab)
    if spec.get('sotp'):
        build_sotp(m, co, spec['sotp'], tab)
    build_ff(m, co, spec, tab)


# ---------------------------------------------------------------- WACC
def build_wacc(m, co, w, tab):
    W = _panel(m, co, 'WACC', 'Weighted Average Cost of Capital', tab)
    v = lambda k, label, val, fmt='pct', **kw: W.add(k, label, cells={'C': val}, value_col='C', fmt=fmt, **kw)
    W.section('Cost of Equity')
    v('rf', 'Risk-Free Rate (10-year Treasury)', w.get('risk_free', 0.042), note=w.get('rf_source'))
    v('mrp', 'Market Risk Premium', w.get('market_risk_premium', 0.06))
    v('beta', 'Levered Beta', w.get('beta', 1.0), fmt='days', note=w.get('beta_source'))
    v('size', 'Size / Specific Risk Premium', w.get('size_premium', 0.0))
    v('ke', 'Cost of Equity', '={rf$}+{beta$}*{mrp$}+{size$}', bold=True)
    W.blank()
    W.section('Cost of Debt')
    v('kd', 'Pre-tax Cost of Debt', w.get('pre_tax_cost_of_debt', 0.05), note=w.get('kd_source'))
    v('tax', 'Marginal Tax Rate', w.get('tax_rate', 0.21), note='The one tax rate used by the DCF and LBO')
    v('kd_at', 'After-tax Cost of Debt', '={kd$}*(1-{tax$})', bold=True)
    W.blank()
    W.section('Capital Structure (market values)')
    v('debt', 'Total Debt', '={BS:debt@LA}', fmt='num')
    v('equity', 'Equity Value', '={Master:price$}*{Master:shares$}', fmt='num')
    v('cap', 'Total Capitalization', '={debt$}+{equity$}', fmt='num', total=True)
    v('wd', 'Debt / Total Capitalization', '={debt$}/{cap$}')
    v('we', 'Equity / Total Capitalization', '={equity$}/{cap$}')
    W.blank()
    v('wacc', 'WACC', '={wd$}*{kd_at$}+{we$}*{ke$}', bold=True, total=True)


# ---------------------------------------------------------------- DCF
def build_dcf(m, co, d, tab):
    D = _series(m, co, 'DCF', 'Discounted Cash Flow Analysis ($ in millions, except per share)', tab)
    lf = m.fcst_cols[-1]
    v = lambda k, label, val, fmt='num', **kw: D.add(k, label, cells={'C': val}, value_col='C', fmt=fmt, **kw)
    D.section('Control Panel')
    v('val_date', 'Valuation Date', '={Master:val_date$}', fmt='date')
    v('wacc', 'WACC', '={WACC:wacc$}', fmt='pct')
    v('tax', 'Tax Rate', '={WACC:tax$}', fmt='pct')
    v('pgr', 'Perpetual Growth Rate', d.get('perpetual_growth', 0.025), fmt='pct', input_fill=True)
    v('exit', 'Exit Multiple (EV / EBITDA)', d.get('exit_multiple', 10.0), fmt='mult', input_fill=True)
    v('mid', 'Mid-Year Convention (1 = on)', int(d.get('mid_year', 1)), fmt='flag',
      note='1 discounts each year from its middle; 0 from its end')
    v('gw', 'Weight on Perpetuity Growth Method', d.get('gordon_weight', 0.5), fmt='pct')
    v('tv_warn', 'Terminal Value Warning Level (% of EV)', d.get('tv_warning', 0.75), fmt='pct')
    v('debt', 'Total Debt', '={BS:debt@LA}')
    v('cash', 'Cash and Equivalents', '={BS:cash@LA}')
    v('shares', 'Diluted Shares Outstanding (mm)', '={Master:shares$}')
    v('price', 'Current Share Price ($)', '={Master:price$}', fmt='usd')
    D.blank()
    D.section('Unlevered Free Cash Flow')
    D.add('revenue', 'Total Revenue', hist='={IS:revenue}', fcst='={IS:revenue}')
    D.add('revenue_g', '% Growth', fcst='={revenue}/{revenue@p}-1', fmt='pct', italic=True)
    D.add('ebitda', 'EBITDA', hist='={IS:ebitda}', fcst='={IS:ebitda}')
    D.add('ebitda_m', '% Margin', hist='={ebitda}/{revenue}', fcst='={ebitda}/{revenue}', fmt='pct', italic=True)
    D.add('da', '(-) Depreciation and Amortization', fcst='=-{IS:da}')
    D.add('ebit', 'EBIT', fcst='={ebitda}+{da}', total=True)
    D.add('taxes', '(-) Taxes on EBIT', fcst='=-{ebit}*{tax$}')
    D.add('nopat', 'NOPAT', fcst='={ebit}+{taxes}', total=True)
    D.add('da2', '(+) Depreciation and Amortization', fcst='=-{da}')
    D.add('capex', '(-) Capital Expenditures', fcst='=-{PPE:capex}')
    D.add('nwc', '(+/-) Change in Net Working Capital', fcst='={NWC:change}')
    D.add('ufcf', 'Unlevered Free Cash Flow', fcst='={nopat}+{da2}+{capex}+{nwc}', total=True)
    D.add('ufcf_m', '% Margin', fcst='={ufcf}/{revenue}', fmt='pct', italic=True)
    D.blank()
    D.add('frac', 'Share of Year after Valuation Date', fcst='=IF({c}$6<={val_date$},0,MIN(1,YEARFRAC({val_date$},{c}$6)))',
          fmt='pct', note='Stub period: only cash flow after the valuation date counts')
    D.add('ufcf_p', 'Unlevered FCF in Period', fcst='={ufcf}*{frac}')
    D.add('period', 'Discount Period (years)', fcst='=IF({frac}=0,0,YEARFRAC({val_date$},{c}$6)-{mid$}*{frac}/2)', fmt='days')
    D.add('df', 'Discount Factor', fcst='=1/(1+{wacc$})^{period}', fmt='factor')
    D.add('pv', 'Present Value of Unlevered FCF', fcst='={ufcf_p}*{df}', total=True)
    D.blank()
    D.add('tv_period', 'Terminal Value Discount Period (years)', cells={'C': f'=YEARFRAC({{val_date$}},{lf}$6)'},
          value_col='C', fmt='days')
    D.add('ebitda_last', 'Final-Year EBITDA', cells={'C': '={ebitda@LF}'}, value_col='C')
    D.add('ufcf_last', 'Final-Year Unlevered FCF', cells={'C': '={ufcf@LF}'}, value_col='C')
    D.add('sum_pv', 'Sum of PV of Unlevered FCF', cells={'C': '=SUM({pv@F1:LF})'}, value_col='C', bold=True)
    D.blank()
    # two methods side by side: column C perpetuity growth, column D exit multiple
    D.add('hdr', 'Valuation', cells={'C': 'Perpetuity', 'D': 'Exit Multiple'}, header=True, fmt='gen')
    D.add('tv', 'Terminal Value', cells={'C': '={ufcf_last$}*(1+{pgr$})/({wacc$}-{pgr$})',
                                         'D': '={ebitda_last$}*{exit$}'})
    D.add('pv_tv', 'PV of Terminal Value', cells={'C': '={tv@C}/(1+{wacc$})^{tv_period$}',
                                                  'D': '={tv@D}/(1+{wacc$})^{tv_period$}'})
    D.add('ev', 'Enterprise Value', cells={'C': '={sum_pv$}+{pv_tv@C}', 'D': '={sum_pv$}+{pv_tv@D}'}, total=True)
    D.add('net_debt', '(-) Debt, (+) Cash', cells={'C': '={cash$}-{debt$}', 'D': '={cash$}-{debt$}'})
    D.add('eq', 'Equity Value', cells={'C': '={ev@C}+{net_debt@C}', 'D': '={ev@D}+{net_debt@D}'}, total=True)
    D.add('px', 'Implied Share Price ($)', cells={'C': '={eq@C}/{shares$}', 'D': '={eq@D}/{shares$}'}, fmt='usd', bold=True)
    D.add('up', 'Upside / (Downside) to Current', cells={'C': '={px@C}/{price$}-1', 'D': '={px@D}/{price$}-1'}, fmt='pct')
    D.add('tv_share', 'Terminal Value % of EV', cells={'C': '={pv_tv@C}/{ev@C}', 'D': '={pv_tv@D}/{ev@D}'}, fmt='pct')
    D.add('tv_flag', 'Terminal Value Check', cells={'C': '=IF({tv_share@C}>{tv_warn$},"Over warning level","OK")',
                                                    'D': '=IF({tv_share@D}>{tv_warn$},"Over warning level","OK")'}, fmt='gen')
    D.add('implied_x', 'Implied Exit Multiple (perpetuity method)', cells={'C': '={tv@C}/{ebitda_last$}'}, value_col='C',
          fmt='mult')
    D.add('implied_g', 'Implied Perpetual Growth (exit method)',
          cells={'D': '=({tv@D}*{wacc$}-{ufcf_last$})/({tv@D}+{ufcf_last$})'}, value_col='D', fmt='pct')
    D.blank()
    D.add('blend', 'Blended Implied Share Price ($)', cells={'C': '={gw$}*{px@C}+(1-{gw$})*{px@D}'}, value_col='C',
          fmt='usd', bold=True, total=True, note='Weights set in the control panel')
    D.add('blend_up', 'Blended Upside / (Downside)', cells={'C': '={blend$}/{price$}-1'}, value_col='C', fmt='pct', bold=True)
    D.blank()

    # sensitivity tables: closed-form, so every cell is a live formula (no Excel data tables)
    pv_part = 'SUMPRODUCT({ufcf_p@F1:LF}/(1+$C{r})^{period@F1:LF})'
    tail = '-{debt$}+{cash$})/{shares$}'
    v('w_step', 'WACC Step', d.get('wacc_step', 0.0025), fmt='pct2')
    v('g_step', 'Perpetual Growth Step', d.get('growth_step', 0.0025), fmt='pct2')
    v('x_step', 'Exit Multiple Step', d.get('multiple_step', 0.5), fmt='mult')
    D.blank()
    cols = ['D', 'E', 'F', 'G', 'H']
    for name, center, step, fmt, tv in (
            ('sg', 'pgr', 'g_step', 'pct', '{ufcf_last$}*(1+{hdr_g})/($C{r}-{hdr_g})'),
            ('sx', 'exit', 'x_step', 'mult', '{ebitda_last$}*{hdr_x}')):
        hdr_key = 'hdr_g' if name == 'sg' else 'hdr_x'
        D.add(f'{name}_title', 'Implied Share Price: WACC (down) vs. ' +
              ('Perpetual Growth Rate (across)' if name == 'sg' else 'Exit Multiple (across)'), bold=True)
        D.add(hdr_key, 'WACC', cells={c: step_formula(center, step, k) for c, k in zip(cols, STEPS)},
              fmt='pct2' if fmt == 'pct' else fmt, header=True)
        for i, k in enumerate(STEPS):
            tvf = tv.replace('{hdr_g}', '{hdr_g@%s}' % '{c}').replace('{hdr_x}', '{hdr_x@%s}' % '{c}')
            cells = {'C': step_formula('wacc', 'w_step', k)}
            for c in cols:
                f = tvf.replace('{c}', c)
                cells[c] = f'=({pv_part}+{f}/(1+$C{{r}})^{{tv_period$}}{tail}'
            D.add(f'{name}{i + 1}', None, cells=cells, fmt='usd')
        D.blank()
    D.after = [lambda ws, D=D: _wacc_col_fmt(ws, D)]


def _wacc_col_fmt(ws, D):
    from model_build import FMT
    for i in range(1, 6):
        for name in ('sg', 'sx'):
            ws[f'C{D.keys[f"{name}{i}"].r}'].number_format = FMT['pct2']


# ---------------------------------------------------------------- comps
COMP_COLS = dict(name='B', ticker='C', price='D', shares='E', mcap='F', net_debt='G', ev='H', rev_l='I', rev_n='J',
                 ebitda_l='K', ebitda_n='L', eps_n='M', evr_l='N', evr_n='O', eve_l='P', eve_n='Q', pe_n='R')
STATS = [('Low', 'MIN({rng})'), ('25th Percentile', 'QUARTILE({rng},1)'), ('Mean', 'AVERAGE({rng})'),
         ('Median', 'MEDIAN({rng})'), ('75th Percentile', 'QUARTILE({rng},3)'), ('High', 'MAX({rng})')]


def build_comps(m, co, c, tab):
    C = _panel(m, co, 'Comps', 'Trading Comparables ($ in millions, except per share)', tab)
    peers = c['peers']
    if len(peers) < 3:
        raise SpecError('comps: give at least 3 peers')
    C.add('asof', 'As of', cells={'C': _date(c.get('as_of', dt.date.today()))}, value_col='C', fmt='date',
          note=f'Source: {c.get("source", "state the data source")}')
    C.blank()
    hdr = dict(name='Company', ticker='Ticker', price='Price ($)', shares='Diluted Shares', mcap='Market Cap',
               net_debt='Net Debt', ev='Enterprise Value', rev_l='Revenue LTM', rev_n='Revenue NTM', ebitda_l='EBITDA LTM',
               ebitda_n='EBITDA NTM', eps_n='EPS NTM', evr_l='EV / Rev LTM', evr_n='EV / Rev NTM', eve_l='EV / EBITDA LTM',
               eve_n='EV / EBITDA NTM', pe_n='P / E NTM')
    C.add('hdr', None, cells={COMP_COLS[k]: v for k, v in hdr.items() if k != 'name'}, header=True, fmt='gen')
    C.keys['hdr'].label = 'Company'
    L = COMP_COLS
    for i, p in enumerate(peers):
        cells = {
            L['ticker']: p['ticker'], L['price']: p['price'], L['shares']: p['shares'],
            L['mcap']: f'={L["price"]}{{r}}*{L["shares"]}{{r}}', L['net_debt']: p['net_debt'],
            L['ev']: f'={L["mcap"]}{{r}}+{L["net_debt"]}{{r}}', L['rev_l']: p['revenue'][0], L['rev_n']: p['revenue'][1],
            L['ebitda_l']: p['ebitda'][0], L['ebitda_n']: p['ebitda'][1], L['eps_n']: p['eps'],
            L['evr_l']: f'={L["ev"]}{{r}}/{L["rev_l"]}{{r}}', L['evr_n']: f'={L["ev"]}{{r}}/{L["rev_n"]}{{r}}',
            L['eve_l']: f'={L["ev"]}{{r}}/{L["ebitda_l"]}{{r}}', L['eve_n']: f'={L["ev"]}{{r}}/{L["ebitda_n"]}{{r}}',
            L['pe_n']: f'={L["price"]}{{r}}/{L["eps_n"]}{{r}}',
        }
        C.add(f'p{i + 1}', p['name'], cells=cells, fmt='num')
    n = len(peers)
    mult_cols = [L[k] for k in ('evr_l', 'evr_n', 'eve_l', 'eve_n', 'pe_n')]
    C.blank()
    for j, (label, f) in enumerate(STATS):
        cells = {col: '=' + f.format(rng=f'{{p1@{col}}}:{{p{n}@{col}}}') for col in mult_cols}
        C.add(f's{j}', label, cells=cells, fmt='mult', bold=label == 'Median')
    C.blank()
    C.section('Implied Share Price')
    C.add('net_debt', 'Net Debt (latest balance sheet)', cells={'C': '={BS:debt@LA}-{BS:cash@LA}'}, value_col='C')
    C.add('shares', 'Diluted Shares Outstanding (mm)', cells={'C': '={Master:shares$}'}, value_col='C')
    C.add('ihdr', 'Multiple', cells={'C': 'Metric', 'D': '25th', 'E': 'Median', 'F': '75th', 'G': 'Price @ 25th',
                                     'H': 'Price @ Median', 'I': 'Price @ 75th'}, header=True, fmt='gen')
    rows = [('i_eve_l', 'EV / EBITDA LTM', '={IS:ebitda@LA}', L['eve_l'], True),
            ('i_eve_n', 'EV / EBITDA NTM', '={IS:ebitda@F1}', L['eve_n'], True),
            ('i_pe_n', 'P / E NTM', '={IS:eps@F1}', L['pe_n'], False)]
    for key, label, metric, col, is_ev in rows:
        cells = {'C': metric, 'D': f'={{s1@{col}}}', 'E': f'={{s3@{col}}}', 'F': f'={{s4@{col}}}'}
        for src, dst in zip('DEF', 'GHI'):
            cells[dst] = (f'=({src}{{r}}*$C{{r}}-{{net_debt$}})/{{shares$}}' if is_ev else f'={src}{{r}}*$C{{r}}')
        C.add(key, label, cells=cells, fmt='num')

    def fmt_after(ws, C=C):
        from model_build import FMT
        for key, *_ in rows:
            r = C.keys[key].r
            for col in 'DEF':
                ws[f'{col}{r}'].number_format = FMT['mult']
            for col in 'GHI':
                ws[f'{col}{r}'].number_format = FMT['usd']
        r = C.keys['i_pe_n'].r
        ws[f'C{r}'].number_format = FMT['usd']
        for i in range(n):
            r = C.keys[f'p{i + 1}'].r
            ws[f'{L["price"]}{r}'].number_format = FMT['usd']
            ws[f'{L["eps_n"]}{r}'].number_format = FMT['usd']
            for col in mult_cols:
                ws[f'{col}{r}'].number_format = FMT['mult']
    C.after = [fmt_after]


# ---------------------------------------------------------------- precedents
def build_precedents(m, co, p, tab):
    P = _panel(m, co, 'Precedents', 'Precedent Transactions ($ in millions)', tab)
    deals = p['deals']
    P.add('src', 'Source', cells={'C': p.get('source', 'state the data source')}, value_col='C', fmt='text')
    P.blank()
    P.add('hdr', 'Close Date', cells={'C': 'Target', 'D': 'Acquirer', 'E': 'Enterprise Value', 'F': 'LTM Revenue',
                                      'G': 'LTM EBITDA', 'H': 'EV / LTM Rev', 'I': 'EV / LTM EBITDA', 'J': 'Status'},
          header=True, fmt='gen')
    for i, d in enumerate(deals):
        P.add(f'd{i + 1}', None, cells={'B': _date(d['date']), 'C': d['target'], 'D': d['acquirer'], 'E': d['ev'],
                                        'F': d['revenue'], 'G': d['ebitda'], 'H': '=E{r}/F{r}', 'I': '=E{r}/G{r}',
                                        'J': d.get('status', 'Closed')}, fmt='num')
    n = len(deals)
    P.blank()
    for j, (label, f) in enumerate(STATS):
        P.add(f's{j}', label, cells={c: '=' + f.format(rng=f'{{d1@{c}}}:{{d{n}@{c}}}') for c in 'HI'}, fmt='mult',
              bold=label == 'Median')
    P.blank()
    P.section('Implied Share Price (EV / LTM EBITDA)')
    P.add('ltm', 'LTM EBITDA', cells={'C': '={IS:ebitda@LA}'}, value_col='C')
    P.add('net_debt', 'Net Debt', cells={'C': '={BS:debt@LA}-{BS:cash@LA}'}, value_col='C')
    P.add('shares', 'Diluted Shares Outstanding (mm)', cells={'C': '={Master:shares$}'}, value_col='C')
    P.add('ihdr', 'Statistic', cells={'C': 'Multiple', 'D': 'Enterprise Value', 'E': 'Equity Value', 'F': 'Price ($)',
                                      'G': 'Premium to Current'}, header=True, fmt='gen')
    for key, label, s in (('i_q1', '25th Percentile', 's1'), ('i_med', 'Median', 's3'), ('i_q3', '75th Percentile', 's4')):
        P.add(key, label, cells={'C': f'={{{s}@I}}', 'D': '=C{r}*{ltm$}', 'E': '=D{r}-{net_debt$}', 'F': '=E{r}/{shares$}',
                                 'G': '=F{r}/{Master:price$}-1'}, fmt='num')

    def fmt_after(ws, P=P):
        from model_build import FMT
        for i in range(n):
            ws[f'B{P.keys[f"d{i + 1}"].r}'].number_format = FMT['date']
            for c in 'HI':
                ws[f'{c}{P.keys[f"d{i + 1}"].r}'].number_format = FMT['mult']
        for k in ('i_q1', 'i_med', 'i_q3'):
            r = P.keys[k].r
            ws[f'C{r}'].number_format = FMT['mult']
            ws[f'F{r}'].number_format = FMT['usd']
            ws[f'G{r}'].number_format = FMT['pct']
    P.after = [fmt_after]


# ---------------------------------------------------------------- LBO and SOTP live in model_lbo.py
def build_lbo(m, co, spec, tab):
    import model_lbo
    model_lbo.build_lbo(m, co, spec, tab)


def build_sotp(m, co, spec, tab):
    import model_lbo
    model_lbo.build_sotp(m, co, spec, tab)


# ---------------------------------------------------------------- football field
def build_ff(m, co, spec, tab):
    F = _panel(m, co, 'FF', 'Football Field: Implied Share Price ($)', tab)
    F.add('hdr', 'Methodology', cells={'C': 'Low', 'D': 'High', 'E': 'Spread', 'F': 'Current Price', 'G': 'Basis'},
          header=True, fmt='gen')
    rows = [('ff_52', '52-Week Trading Range', '={Master:lo52$}', '={Master:hi52$}', 'Master inputs')]
    if spec.get('comps'):
        rows += [('ff_ce', 'Trading Comps: EV / NTM EBITDA', '={Comps:i_eve_n@G}', '={Comps:i_eve_n@I}', '25th to 75th percentile'),
                 ('ff_cp', 'Trading Comps: P / E NTM', '={Comps:i_pe_n@G}', '={Comps:i_pe_n@I}', '25th to 75th percentile')]
    if spec.get('precedents'):
        rows.append(('ff_pt', 'Precedent Transactions', '={Precedents:i_q1@F}', '={Precedents:i_q3@F}', '25th to 75th percentile'))
    rows += [('ff_dg', 'DCF: Perpetuity Growth', '=MIN({DCF:sg2@E:G},{DCF:sg3@E:G},{DCF:sg4@E:G})',
              '=MAX({DCF:sg2@E:G},{DCF:sg3@E:G},{DCF:sg4@E:G})', 'WACC and growth +/- one step (sensitivity table)'),
             ('ff_dx', 'DCF: Exit Multiple', '=MIN({DCF:sx2@E:G},{DCF:sx3@E:G},{DCF:sx4@E:G})',
              '=MAX({DCF:sx2@E:G},{DCF:sx3@E:G},{DCF:sx4@E:G})', 'WACC and multiple +/- one step (sensitivity table)')]
    if spec.get('lbo'):
        rows.append(('ff_lbo', 'LBO (sponsor IRR range)', '={LBO:px_hi_irr$}', '={LBO:px_lo_irr$}', 'Price a sponsor can pay'))
    if spec.get('sotp'):
        rows.append(('ff_sotp', 'Sum of the Parts', '={SOTP:px@C}', '={SOTP:px@E}', 'Low to high segment multiples'))
    for key, label, lo, hi, basis in rows:
        F.add(key, label, cells={'C': lo, 'D': hi, 'E': '=D{r}-C{r}', 'F': '={Master:price$}', 'G': basis}, fmt='usd')
    F.rows_for_chart = [k for k, *_ in rows]

    def chart(ws, F=F):
        first, last = F.keys[F.rows_for_chart[0]].r, F.keys[F.rows_for_chart[-1]].r
        ch = BarChart()
        ch.type = 'bar'
        ch.grouping = 'stacked'
        ch.overlap = 100
        ch.title = None
        ch.legend = None
        data = Reference(ws, min_col=3, max_col=3, min_row=first, max_row=last)
        spread = Reference(ws, min_col=5, max_col=5, min_row=first, max_row=last)
        cats = Reference(ws, min_col=2, min_row=first, max_row=last)
        ch.add_data(data, titles_from_data=False)
        ch.add_data(spread, titles_from_data=False)
        ch.set_categories(cats)
        ch.series[0].graphicalProperties.noFill = True
        ch.series[0].graphicalProperties.line.noFill = True
        ch.series[1].graphicalProperties.solidFill = '0B2D5B'
        ch.y_axis.reverse_order = False
        ch.x_axis.scaling.orientation = 'maxMin'
        ch.height, ch.width = 7, 16
        ws.add_chart(ch, f'B{last + 3}')
    F.after = [chart]
