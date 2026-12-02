"""Slides that read their numbers straight from a model built by model_build.py.

    from ib_build import Deck
    from model_slides import ModelData, football_field_slide, dcf_slide, comps_slide, \\
        accretion_slide, sensitivity_slide
    m = ModelData('ACME_Model.xlsx')            # recalculates with LibreOffice if the file has no values
    d = Deck(template, profile)
    football_field_slide(d, m)
    dcf_slide(d, m)
    d.save('Valuation.pptx', chartbook='Valuation_Charts.xlsx')

Every number on these slides comes from a cell in the model, found by its row label, so a slide
never disagrees with the model. Pass takeaway= to write your own so-what; the default states the
numbers. Sources default to the model file name.
"""
import datetime as dt
import os

import openpyxl

from ib_build import fmt_value

USD = '$#,##0.00'
USD1 = '$#,##0.0'
NUM = '#,##0.0'
PCT = '0.0%'
MULT = '0.0x'


class ModelData:
    """Read values from a recalculated model by sheet suffix and row label."""

    def __init__(self, path, recalc_if_needed=True):
        self.path = path
        self.wb = openpyxl.load_workbook(path, data_only=True)
        if recalc_if_needed and self._no_values():
            import recalc
            self.wb = openpyxl.load_workbook(recalc.recalc(path), data_only=True)
        if self._no_values():
            raise ValueError(f'{path} has no calculated values; recalculate it (scripts/recalc.py)')
        self.ticker = next((n[:-3] for n in self.wb.sheetnames if n.endswith('_IS')), None)
        self.name = os.path.basename(path)

    def _no_values(self):
        ws = self.wb['Master'] if 'Master' in self.wb.sheetnames else self.wb.worksheets[0]
        return all(c.value is None for row in ws.iter_rows(min_row=5, max_row=9, min_col=3, max_col=3) for c in row)

    def sheet(self, suffix, ticker=None):
        if suffix in self.wb.sheetnames:
            return self.wb[suffix]
        tk = ticker or self.ticker
        name = f'{tk}_{suffix}'
        if name in self.wb.sheetnames:
            return self.wb[name]
        hits = [n for n in self.wb.sheetnames if n.endswith('_' + suffix)]
        if not hits:
            raise KeyError(f'no sheet ending in _{suffix} in {self.name}')
        return self.wb[hits[0]]

    def _find(self, ws, label, after=None):
        start = 1
        if after:
            start = self._find(ws, after).row + 1
        for row in ws.iter_rows(min_row=start):
            v = row[1].value if len(row) > 1 else None
            if isinstance(v, str) and v.strip() == label:
                return row[1]
        raise KeyError(f'row "{label}" not found on {ws.title}')

    def row(self, suffix, label, forecast_only=False, ticker=None, after=None):
        ws = self.sheet(suffix, ticker)
        r = self._find(ws, label, after).row
        cols = self.forecast_cols(ws) if forecast_only else self.year_cols(ws)
        return [ws.cell(r, c).value for c in cols]

    def value(self, suffix, label, col='C', ticker=None, after=None):
        ws = self.sheet(suffix, ticker)
        r = self._find(ws, label, after).row
        return ws[f'{col}{r}'].value

    def year_cols(self, ws):
        return [c.column for c in ws[6][2:] if isinstance(c.value, (dt.date, dt.datetime))]

    def forecast_cols(self, ws):
        return [c.column for c in ws[6][2:] if isinstance(c.value, (dt.date, dt.datetime)) and _is_est(c.number_format)]

    def years(self, suffix='IS', forecast_only=False, ticker=None):
        ws = self.sheet(suffix, ticker)
        out = []
        for c in ws[6][2:]:
            if isinstance(c.value, (dt.date, dt.datetime)):
                est = _is_est(c.number_format)
                if forecast_only and not est:
                    continue
                out.append(f'{c.value.year}{"E" if est else "A"}')
        return out

    # Master
    @property
    def price(self):
        return self.value('Master', 'Current Share Price ($)')

    @property
    def case(self):
        return self.wb['Master']['C10'].value

    @property
    def company(self):
        return self.wb['Master']['B2'].value

    @property
    def valuation_date(self):
        v = self.value('Master', 'Valuation Date')
        return v.strftime('%-m/%-d/%Y') if hasattr(v, 'strftime') else str(v)


def _is_est(number_format):
    """Estimate years are formatted yyyy"E" (LibreOffice saves it as yyyy\\E)."""
    return number_format.replace('\\', '').replace('"', '').upper().endswith('E')


def _src(m, sources):
    return sources or [f'Team model ({m.name})']


def _notes(text, m):
    return f'{text} All figures come from {m.name} ({m.case} case).'


# ---------------------------------------------------------------- football field
def football_field_slide(d, m, title='Football Field', takeaway=None, sources=None, target=None, band=True):
    ws = m.sheet('FF')
    rows = []
    start = m._find(ws, 'Methodology').row + 1
    for r in range(start, ws.max_row + 1):
        label = ws.cell(r, 2).value
        lo, hi = ws.cell(r, 3).value, ws.cell(r, 4).value
        if not label or not isinstance(lo, (int, float)):
            break
        rows.append(dict(method=label, low=lo, high=hi, note=ws.cell(r, 7).value or ''))
    if target is None:
        target = m.value('DCF', 'Blended Implied Share Price ($)')
    lo_all, hi_all = min(r['low'] for r in rows), max(r['high'] for r in rows)
    takeaway = takeaway or (f'Valuation methods imply {fmt_value(lo_all, USD)} to {fmt_value(hi_all, USD)} per share '
                            f'against a current price of {fmt_value(m.price, USD)}; the blended DCF points to '
                            f'{fmt_value(target, USD)}')
    s = d.content_slide(title, takeaway, sources=_src(m, sources),
                        notes=_notes(f'Ranges come from the model sensitivities and peer quartiles. Current price '
                                     f'{fmt_value(m.price, USD)}, blended DCF {fmt_value(target, USD)}.', m))
    d.football_field(s, rows, d.left, d.cur_top, d.width, d.bottom - d.cur_top, current=m.price, target=target,
                     target_label='Blended DCF', band=band)
    return s


# ---------------------------------------------------------------- DCF summary
DCF_ROWS = [('Total Revenue', 'Revenue', NUM), ('% Growth', '% Growth', PCT), ('EBITDA', 'EBITDA', NUM),
            ('% Margin', '% Margin', PCT), ('(-) Taxes on EBIT', '(-) Taxes', NUM), ('NOPAT', 'NOPAT', NUM),
            ('(+) Depreciation and Amortization', '(+) D&A', NUM), ('(-) Capital Expenditures', '(-) CapEx', NUM),
            ('(+/-) Change in Net Working Capital', '(+/-) Change in NWC', NUM),
            ('Unlevered Free Cash Flow', 'Unlevered FCF', NUM), ('Present Value of Unlevered FCF', 'PV of Unlevered FCF', NUM)]


def dcf_slide(d, m, title=None, takeaway=None, sources=None):
    tk = m.ticker
    yrs = m.years('DCF', forecast_only=True)
    pg, ex = (m.value('DCF', 'Implied Share Price ($)', c) for c in 'CD')
    blend = m.value('DCF', 'Blended Implied Share Price ($)')
    up = m.value('DCF', 'Blended Upside / (Downside)')
    takeaway = takeaway or (f'The DCF implies {fmt_value(pg, USD)} (perpetuity growth) to {fmt_value(ex, USD)} (exit multiple) '
                            f'per share, a blended {fmt_value(blend, USD)} or {fmt_value(up, PCT)} versus today')
    s = d.content_slide(title or f'{tk} Discounted Cash Flow Analysis', takeaway, sources=_src(m, sources),
                        notes=_notes(f'Blended price {fmt_value(blend, USD)}; terminal value is '
                                     f'{fmt_value(m.value("DCF", "Terminal Value % of EV"), PCT)} of EV in the perpetuity method.', m))
    w1, x2 = 2.55, d.left + 2.55 + 0.2
    w2 = d.right - x2
    v = lambda label, fmt, col='C': fmt_value(m.value('DCF', label, col), fmt)
    assumptions = [
        f'Valuation date **{m.valuation_date}**',
        f'WACC of **{v("WACC", PCT)}**, tax rate **{v("Tax Rate", PCT)}**',
        f'Perpetual growth **{v("Perpetual Growth Rate", PCT)}**, exit multiple **{v("Exit Multiple (EV / EBITDA)", MULT)}**',
        f'Projections through **{yrs[-1]}**; {"mid-year" if m.value("DCF", "Mid-Year Convention (1 = on)") else "end-of-year"} discounting',
        f'Terminal value is **{v("Terminal Value % of EV", PCT)}** of EV (perpetuity)',
    ]
    d.stack(s, d.left, w1, [dict(header='Key Assumptions', bullets=assumptions),
                            dict(header='Implied Value', table=dict(
                                header=['', 'PGR', 'Exit'],
                                rows=[[lab, v(lab2, f, 'C'), v(lab2, f, 'D')] for lab, lab2, f in (
                                    ('EV ($mm)', 'Enterprise Value', NUM), ('Equity ($mm)', 'Equity Value', NUM),
                                    ('Price / Share', 'Implied Share Price ($)', USD),
                                    ('Upside', 'Upside / (Downside) to Current', PCT),
                                    ('TV % of EV', 'Terminal Value % of EV', PCT))] +
                                     [['Implied', v('Implied Exit Multiple (perpetuity method)', MULT),
                                       v('Implied Perpetual Growth (exit method)', PCT, 'D')]],
                                col_widths=[1.05, 0.75, 0.75]), flex=0),
                            dict(takeaway=f'Blended price of **{fmt_value(blend, USD)}** weights the two methods '
                                          f'{fmt_value(m.value("DCF", "Weight on Perpetuity Growth Method"), "0%")} / '
                                          f'{fmt_value(1 - m.value("DCF", "Weight on Perpetuity Growth Method"), "0%")}')])
    rows = []
    anchor = {'% Margin': 'EBITDA', 'Unlevered Free Cash Flow': '(+/-) Change in Net Working Capital'}
    for label, show, fmt in DCF_ROWS:
        vals = m.row('DCF', label, forecast_only=True, after=anchor.get(label, 'Control Panel'))
        rows.append([show] + [fmt_value(x, fmt) for x in vals])
    bridge = [('PV of FCF', m.value('DCF', 'Sum of PV of Unlevered FCF')), ('PV of TV', m.value('DCF', 'PV of Terminal Value')),
              ('Enterprise Value', m.value('DCF', 'Enterprise Value')), ('Net Cash', m.value('DCF', '(-) Debt, (+) Cash')),
              ('Equity Value', m.value('DCF', 'Equity Value'))]
    d.stack(s, x2, w2, [
        dict(header=f'Unlevered Free Cash Flow ($mm, {m.case} case)', table=dict(
            header=['($mm)'] + yrs, rows=rows, col_widths=[1.6] + [(w2 - 1.6) / len(yrs)] * len(yrs), row_h=0.22), flex=0),
        dict(header='Enterprise Value to Equity Value, Perpetuity Method ($mm)', min_h=1.4,
             draw=lambda sl, x, y, w, h: d.waterfall(sl, bridge, x, y, w, h, name='DCF Bridge', fmt='#,##0',
                                                     totals=[0, 2, 4]))])
    return s


# ---------------------------------------------------------------- comps
def comps_slide(d, m, title=None, takeaway=None, sources=None):
    ws = m.sheet('Comps')
    tk = m.ticker
    hdr_r = next(r for r in range(1, ws.max_row) if ws.cell(r, 3).value == 'Ticker')
    peers = []
    r = hdr_r + 1
    while ws.cell(r, 2).value:
        peers.append(r)
        r += 1
    cols = [('C', 'Ticker', None), ('F', 'Mkt Cap ($mm)', '#,##0'), ('H', 'EV ($mm)', '#,##0'),
            ('P', 'EV / EBITDA LTM', MULT), ('Q', 'EV / EBITDA NTM', MULT), ('R', 'P / E NTM', MULT)]
    rows = [[ws.cell(rr, 2).value] + [ws[f'{c}{rr}'].value if f is None else fmt_value(ws[f'{c}{rr}'].value, f)
                                      for c, _, f in cols] for rr in peers]
    for stat in ('25th Percentile', 'Median', '75th Percentile'):
        sr = m._find(ws, stat).row
        rows.append([f'**{stat}**', '', '', ''] + [fmt_value(ws[f'{c}{sr}'].value, MULT) for c in 'PQR'])
    med = m.value('Comps', 'EV / EBITDA NTM', 'E')
    px_lo, px_hi = m.value('Comps', 'EV / EBITDA NTM', 'G'), m.value('Comps', 'EV / EBITDA NTM', 'I')
    takeaway = takeaway or (f'Peers trade at a median {fmt_value(med, MULT)} NTM EBITDA, implying {fmt_value(px_lo, USD)} '
                            f'to {fmt_value(px_hi, USD)} per share for {tk} at the 25th to 75th percentile')
    asof = m.value('Comps', 'As of')
    asof = asof.strftime('%-m/%-d/%Y') if hasattr(asof, 'strftime') else asof
    s = d.content_slide(title or f'{tk} Trading Comparables', takeaway, sources=_src(m, sources),
                        notes=_notes(f'Market data as of {asof}. Median NTM EV / EBITDA {fmt_value(med, MULT)}.', m))
    implied = []
    for label in ('EV / EBITDA LTM', 'EV / EBITDA NTM', 'P / E NTM'):
        implied.append([label] + [fmt_value(m.value('Comps', label, c), MULT) for c in 'DEF'] +
                       [fmt_value(m.value('Comps', label, c), USD) for c in 'GHI'])
    nd = m.value('Comps', 'Net Debt (latest balance sheet)')
    own_ntm = (m.price * m.value('Comps', 'Diluted Shares Outstanding (mm)') + nd) / m.value('Comps', 'EV / EBITDA NTM', 'C')
    own_pe = m.price / m.value('Comps', 'P / E NTM', 'C')
    d.stack(s, d.left, d.width, [
        dict(header=f'Trading Comparables (as of {asof})', table=dict(
            header=['Company'] + [h for _, h, _ in cols], rows=rows, col_widths=[2.2] + [(d.width - 2.2) / 6] * 6), flex=1),
        dict(header=f'Implied {tk} Share Price', table=dict(
            header=['Multiple', '25th', 'Median', '75th', 'Price @ 25th', 'Price @ Median', 'Price @ 75th'],
            rows=implied, col_widths=[2.2] + [(d.width - 2.2) / 6] * 6), flex=0),
        dict(takeaway=f'{tk} trades at **{fmt_value(own_ntm, MULT)} NTM EBITDA** and **{fmt_value(own_pe, MULT)} NTM earnings** '
                      f'against peer medians of {fmt_value(med, MULT)} and '
                      f'{fmt_value(m.value("Comps", "P / E NTM", "E"), MULT)}')])
    return s


# ---------------------------------------------------------------- accretion / dilution
def accretion_slide(d, m, title='Pro Forma Impact', takeaway=None, sources=None):
    ws = m.sheet('Merger')
    tgt = ws.title.split('_')[0]
    acq = m.ticker if m.ticker != tgt else None
    yrs = m.years('Merger', forecast_only=True)
    sa = m.row('Merger', f'{acq} Standalone EPS ($)', forecast_only=True)
    pf = m.row('Merger', 'Pro Forma EPS ($)', forecast_only=True)
    acc = m.row('Merger', 'Accretion / (Dilution) (%)', forecast_only=True)
    first_acc = next((y for y, a in zip(yrs, acc) if a >= 0), None)
    offer = m.value('Merger', 'Offer Price per Share ($)')
    prem = m.value('Merger', 'Offer Premium to Current')
    takeaway = takeaway or (f'At {fmt_value(offer, USD)} per share ({fmt_value(prem, PCT)} premium) the deal is '
                            f'{fmt_value(acc[0], PCT)} to EPS in {yrs[0]} and ' +
                            (f'accretive from {first_acc}, reaching {fmt_value(acc[-1], PCT)} by {yrs[-1]}'
                             if first_acc else 'dilutive in every projected year'))
    s = d.content_slide(title, takeaway, sources=_src(m, sources),
                        notes=_notes(f'Financing: {fmt_value(m.value("Merger", "% Cash"), PCT)} cash, '
                                     f'{fmt_value(m.value("Merger", "% New Debt"), PCT)} debt, '
                                     f'{fmt_value(m.value("Merger", "% Stock"), PCT)} stock.', m))
    (x1, w1), (x2, w2) = d.cols(2)
    d.stack(s, x1, w1, [dict(header='Standalone vs. Pro Forma EPS ($)', chart=dict(
        kind='bar', categories=yrs, series={'Standalone': sa, 'Pro Forma': pf}, name='EPS', number_format='$0.00'))])
    rows = [['PF Net Income ($mm)'] + [fmt_value(x, NUM) for x in m.row('Merger', 'Pro Forma Net Income', True)],
            ['PF Shares (mm)'] + [fmt_value(x, NUM) for x in m.row('Merger', 'Pro Forma Diluted Shares (mm)', True, after='Pro Forma Net Income')],
            ['PF EPS'] + [fmt_value(x, USD) for x in pf],
            ['Standalone EPS'] + [fmt_value(x, USD) for x in sa],
            ['**Accretion / (Dilution)**'] + [fmt_value(x, PCT) for x in acc],
            ['PF Debt / EBITDA'] + [fmt_value(x, MULT) for x in m.row('Merger', 'Pro Forma Debt / EBITDA', True)]]
    su = [['Cash on Hand', fmt_value(m.value('Merger', f'{acq} Cash on Hand'), NUM)],
          ['New Debt', fmt_value(m.value('Merger', 'New Debt'), NUM)],
          ['Stock Issued', fmt_value(m.value('Merger', f'{acq} Stock Issued'), NUM)],
          ['**Total Sources**', fmt_value(m.value('Merger', 'Total Sources'), NUM)]]
    offer_rows = [['Offer Price', fmt_value(offer, USD)], ['Premium', fmt_value(prem, PCT)],
                  ['EV ($mm)', fmt_value(m.value('Merger', 'Purchase Enterprise Value'), NUM)],
                  ['EV / NTM EBITDA', fmt_value(m.value('Merger', 'EV / NTM EBITDA'), MULT)],
                  ['Price / NTM EPS', fmt_value(m.value('Merger', 'Offer Price / NTM EPS'), MULT)]]
    hw = (w2 - 0.2) / 2
    d.stack(s, x2, w2, [
        dict(header='Accretion / Dilution', table=dict(header=[''] + yrs, rows=rows,
                                                        col_widths=[1.6] + [(w2 - 1.6) / len(yrs)] * len(yrs)), flex=0),
        dict(header='Offer and Sources of Funds ($mm)', h=1.6, draw=lambda sl, x, y, w, h: (
            d.table(sl, ['Offer', ''], offer_rows, x, y, hw, col_widths=[hw - 0.95, 0.95], row_h=0.26),
            d.table(sl, ['Source', 'Amount'], su, x + hw + 0.2, y, hw, col_widths=[hw - 0.85, 0.85], row_h=0.26))),
        dict(takeaway=f'{acq} holders own **{fmt_value(m.value("Merger", f"{acq} Shareholders"), PCT)}** of the combined '
                      f'company; pro forma leverage peaks at **{fmt_value(max(m.row("Merger", "Pro Forma Debt / EBITDA", True)), MULT)}**')])
    return s


# ---------------------------------------------------------------- sensitivity tables
def _sens(m, title_prefix):
    ws = m.sheet('DCF')
    t = next(r for r in range(1, ws.max_row + 1) if str(ws.cell(r, 2).value or '').startswith(title_prefix))
    hdr = [ws.cell(t + 1, c).value for c in range(4, 9)]
    body = [[ws.cell(r, 3).value] + [ws.cell(r, c).value for c in range(4, 9)] for r in range(t + 2, t + 7)]
    return hdr, body


def sensitivity_slide(d, m, title='DCF Sensitivity Analysis', takeaway=None, sources=None):
    tk = m.ticker
    hg, bg = _sens(m, 'Implied Share Price: WACC (down) vs. Perpetual')
    hx, bx = _sens(m, 'Implied Share Price: WACC (down) vs. Exit')
    vals = [v for row in bg + bx for v in row[1:]]
    takeaway = takeaway or (f'Across reasonable WACC, growth and exit multiple assumptions the DCF implies '
                            f'{fmt_value(min(vals), USD)} to {fmt_value(max(vals), USD)} per share versus '
                            f'{fmt_value(m.price, USD)} today')
    s = d.content_slide(title, takeaway, sources=_src(m, sources),
                        notes=_notes('Center cells match the base DCF; each step is one WACC or growth / multiple increment.', m))
    (x1, w1), (x2, w2) = d.cols(2)
    for (x, w), hdr, body, head, fmt in (((x1, w1), hg, bg, 'Perpetuity Growth Method: WACC vs. PGR ($)', '0.00%'),
                                         ((x2, w2), hx, bx, 'Exit Multiple Method: WACC vs. EV / EBITDA ($)', MULT)):
        rv, grid = [r[0] for r in body], [r[1:] for r in body]
        ups = [[v / m.price - 1 for v in line] for line in grid]
        cf = '0.00%' if fmt == '0.00%' else MULT
        d.stack(s, x, w, [dict(header=head, h=0.3 * 6, draw=lambda sl, x_, y_, w_, h_, rv=rv, hdr=hdr, grid=grid, cf=cf:
                               d.sensitivity_table(sl, rv, hdr, grid, x_, y_, w_, row_fmt='0.00%', col_fmt=cf, row_h=0.3)),
                          dict(header='Upside / (Downside) to Current Price', h=0.3 * 6,
                               draw=lambda sl, x_, y_, w_, h_, rv=rv, hdr=hdr, ups=ups, cf=cf:
                               d.sensitivity_table(sl, rv, hdr, ups, x_, y_, w_, row_fmt='0.00%', col_fmt=cf, fmt=PCT,
                                                   row_h=0.3)),
                          dict(takeaway=f'Base case: **{fmt_value(body[2][3], USD)}** per share at '
                                        f'{fmt_value(body[2][0], "0.00%")} WACC')])
    return s


def valuation_section(d, m, merger=None):
    """The model-driven valuation slides in storyline order."""
    out = [football_field_slide(d, m), dcf_slide(d, m), sensitivity_slide(d, m)]
    if 'Comps' in ' '.join(m.wb.sheetnames):
        out.append(comps_slide(d, m))
    if merger is not None or any(n.endswith('_Merger') for n in m.wb.sheetnames):
        out.append(accretion_slide(d, merger or m))
    return out


# ---------------------------------------------------------------- precedents, SOTP, sources and uses (v1.2)
def precedents_slide(d, m, title='Precedent Transactions', takeaway=None, sources=None):
    ws = m.sheet('Precedents')
    hdr = m._find(ws, 'Close Date').row
    deals = []
    r = hdr + 1
    while isinstance(ws.cell(r, 5).value, (int, float)):
        deals.append(dict(date=ws.cell(r, 2).value, target=ws.cell(r, 3).value, acquirer=ws.cell(r, 4).value,
                          ev=ws.cell(r, 5).value, ev_revenue=ws.cell(r, 8).value, ev_ebitda=ws.cell(r, 9).value,
                          status=ws.cell(r, 10).value))
        r += 1
    q1, med, q3 = (m.value('Precedents', lab, 'I') for lab in ('25th Percentile', 'Median', '75th Percentile'))
    terminated = any('terminat' in str(x_['status']).lower() for x_ in deals)
    p1, p3 = m.value('Precedents', '25th Percentile', 'F', after='Statistic'), m.value('Precedents', '75th Percentile', 'F',
                                                                                         after='Statistic')
    takeaway = takeaway or (f'Recent deals cleared at a median {fmt_value(med, MULT)} LTM EBITDA; applied to {m.ticker} '
                            f'the 25th to 75th percentile implies {fmt_value(p1, USD)} to {fmt_value(p3, USD)} per share')
    s = d.content_slide(title, takeaway, sources=_src(m, sources),
                        notes=_notes(f'Median EV / LTM EBITDA {fmt_value(med, MULT)} across closed deals.', m))
    holder = {}

    def table(sl, x, y, w, h):
        holder['h'], holder['note'] = d.precedents_table(sl, deals, x, y, w, row_h=0.28)
    implied = [[lab, fmt_value(m.value('Precedents', lab, 'C', after='Statistic'), MULT),
                fmt_value(m.value('Precedents', lab, 'D', after='Statistic'), NUM),
                fmt_value(m.value('Precedents', lab, 'F', after='Statistic'), USD),
                fmt_value(m.value('Precedents', lab, 'G', after='Statistic'), PCT)]
               for lab in ('25th Percentile', 'Median', '75th Percentile')]
    d.stack(s, d.left, d.width, [
        dict(header='Selected Transactions ($mm)', h=0.28 * (len(deals) + 3), draw=table),
        dict(header=f'Implied {m.ticker} Share Price (EV / LTM EBITDA)', table=dict(
            header=['Statistic', 'Multiple', 'Implied EV ($mm)', 'Price / Share', 'vs. Current'], rows=implied,
            col_widths=[2.2, 1.2, 1.6, 1.4, 1.4]), flex=0),
        dict(takeaway=f'Deals span **{fmt_value(q1, MULT)} to {fmt_value(q3, MULT)}** LTM EBITDA (25th to 75th percentile)'
                      + ('; * terminated deals are excluded from the mean and median' if terminated else ''))])
    return s


def sotp_slide(d, m, title='Sum of the Parts Valuation', takeaway=None, sources=None):
    ws = m.sheet('SOTP')
    hdr = m._find(ws, 'Business').row
    parts = []
    r = hdr + 1
    while isinstance(ws.cell(r, 4).value, (int, float)):
        parts.append([ws.cell(r, c).value for c in range(2, 11)])
        r += 1
    px = [m.value('SOTP', 'Implied Share Price: Low / Mid / High ($)', c) for c in 'CDE']
    nd = -m.value('SOTP', '(-) Net Debt', 'I')
    takeaway = takeaway or (f'Valuing each business on its own peer multiples gives {fmt_value(px[0], USD)} to '
                            f'{fmt_value(px[2], USD)} per share, {fmt_value(px[1], USD)} at the midpoint versus '
                            f'{fmt_value(m.price, USD)} today')
    s = d.content_slide(title, takeaway, sources=_src(m, sources),
                        notes=_notes('Each segment valued at low / mid / high peer multiples of NTM EBITDA.', m))
    rows = [[p[0], p[1], fmt_value(p[2], NUM)] + [fmt_value(p[k], MULT) for k in (3, 4, 5)] +
            [fmt_value(p[k], NUM) for k in (6, 7, 8)] for p in parts]
    rows.append(['**Total Enterprise Value**', '', '', '', '', ''] +
                [f'**{fmt_value(m.value("SOTP", "Total Enterprise Value", c), NUM)}**' for c in 'HIJ'])
    rows.append(['**Implied Share Price**', '', '', '', '', ''] + [f'**{fmt_value(v, USD)}**' for v in px])
    d.stack(s, d.left, d.width, [
        dict(header='Segment Valuation ($mm)', table=dict(
            header=['Business', 'Metric', 'Value', 'Low', 'Mid', 'High', 'EV Low', 'EV Mid', 'EV High'], rows=rows,
            col_widths=[2.0, 1.1, 0.8, 0.7, 0.7, 0.7, 0.9, 0.9, 0.9]), flex=0),
        dict(header='Value Build at Mid Multiples ($mm)', draw=lambda sl, x, y, w, h: d.sotp_bridge(
            sl, [(p[0], p[7]) for p in parts], x, y, w, h, net_debt=nd)),
        dict(takeaway=f'Every **$1bn** of segment value is worth about '
                      f'**{fmt_value(m.value("SOTP", "Value per Share of Each $1bn of Segment Value ($)"), USD)}** per share; '
                      f'the midpoint is **{fmt_value(px[1] / m.price - 1, PCT)}** versus the current price')])
    return s


def sources_uses_slide(d, m, title='Sources and Uses', takeaway=None, sources=None):
    ws = m.sheet('Merger')
    tgt = ws.title.split('_')[0]
    acq = m.ticker
    v = lambda lab: m.value('Merger', lab)
    src = [(f'{acq} Cash on Hand', v(f'{acq} Cash on Hand')), ('New Debt', v('New Debt')), (f'{acq} Stock Issued', v(f'{acq} Stock Issued'))]
    src = [(a, b) for a, b in src if abs(b) > 0.005]
    uses = [(f'Purchase of {tgt} Equity', v(f'Purchase of {tgt} Equity')), ('Transaction Fees', v('Transaction Fees'))]
    own_acq, own_tgt = v(f'{acq} Shareholders'), v(f'{tgt} Shareholders')
    takeaway = takeaway or (f'The {fmt_value(v("Total Sources"), USD1)}mm purchase is funded '
                            f'{fmt_value(v("% Cash"), "0%")} cash, {fmt_value(v("% New Debt"), "0%")} debt and '
                            f'{fmt_value(v("% Stock"), "0%")} stock, leaving {acq} holders with {fmt_value(own_acq, PCT)} '
                            f'of the combined company')
    s = d.content_slide(title, takeaway, sources=_src(m, sources),
                        notes=_notes(f'Financing case: {fmt_value(v("% Cash"), "0%")} cash / {fmt_value(v("% New Debt"), "0%")} '
                                     f'debt / {fmt_value(v("% Stock"), "0%")} stock.', m))
    n = max(len(src), len(uses))
    d.stack(s, d.left, d.width, [
        dict(header='Sources and Uses of Funds ($mm)', h=0.28 * (n + 2),
             draw=lambda sl, x, y, w, h: d.sources_uses(sl, src, uses, x, y, w, row_h=0.28)),
        dict(header='Pro Forma Ownership at Close', min_h=2.0, draw=lambda sl, x, y, w, h: d.ownership(
            sl, [(f'{acq} Shareholders', v(f'{acq} Diluted Shares Outstanding (mm)')), (f'{tgt} Shareholders', v('New Shares Issued (mm)'))],
            x, y, w, h)),
        dict(takeaway=f'Offer of **{fmt_value(v("Offer Price per Share ($)"), USD)}** per share is a '
                      f'**{fmt_value(v("Offer Price per Share ($)") / v(f"{acq} Share Price ($)"), "0.000")}x** exchange ratio '
                      f'if paid all in stock; {tgt} holders would own **{fmt_value(own_tgt, PCT)}** at this mix')])
    return s
