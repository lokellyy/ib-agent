#!/usr/bin/env python3
"""Build an Excel financial model from a YAML (or JSON) spec, in the SIBC model architecture.

    python model_build.py spec.yaml -o Model.xlsx [--recalc]

What it writes (see references/models/architecture.md):
  Cover, Master (case selector, price, shares, model checks), then per company
  <TKR>_IS / _BS / _CF, <TKR>_Assumptions / _Revenue / _NWC / _PPE / _Equity / _Debt,
  then valuation sheets: _WACC, _DCF, _Comps, _Precedents, _LBO, _SOTP, _FF, and deal sheets
  when the spec has a target (synergies, accretion / dilution, sources and uses, ownership).

Rules it follows (references/models/lessons.md):
  - every number is a blue input cell; formulas never hold hard-coded numbers
  - black = formula on the same sheet, green = formula that links to another sheet
  - every projected driver is a 4-row case block wired with OFFSET to the Master case selector
  - EDATE for dates, tax on pre-tax income, inventory and payables days on COGS
  - balance check and cash check in every year, summed into one Model checks cell on Master
  - a notes column on the right of every time-series sheet

How formulas are written: each row is declared once with a template such as
"={IS:revenue}*{cogs_pct}" and the builder resolves the tokens to cell addresses.
  {key}            same sheet, same column          {key@p}   previous column
  {Sheet:key}      another sheet, same column       {key@LA}  last actual column (also F1, LF)
  {key$}           single-value cell, absolute      {key@F1:LF} a range across columns
  {c} {r}          the current column and row       {case}   this sheet's case number cell
"""
import argparse
import datetime as dt
import json
import os
import re
import sys

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties
from openpyxl.worksheet.datavalidation import DataValidation

# ---------------------------------------------------------------- style
BLUE, BLACK, GREEN = 'FF0000FF', 'FF000000', 'FF00B050'
NAVY = 'FF0B2D5B'
FONT = 'Arial'
SIZE = 10
FMT = {
    'num': '#,##0.0_);\\(#,##0.0\\);\\-_)',
    'int': '#,##0_);\\(#,##0\\);\\-_)',
    'pct': '0.0%_);\\(0.0%\\);\\-_)',
    'pct2': '0.00%_);\\(0.00%\\);\\-_)',
    'factor': '0.000_);\\(0.000\\)',
    'mult': '0.0"x"_);\\(0.0"x"\\);\\-_)',
    'usd': '$#,##0.00_);\\($#,##0.00\\);\\-_)',
    'days': '0.0_);\\(0.0\\);\\-_)',
    'date': 'mm/dd/yyyy',
    'yearA': 'yyyy"A"',
    'yearE': 'yyyy"E"',
    'text': '@',
    'gen': 'General',
    'flag': '0',
}
THIN = Side(style='thin', color='FF000000')
MED = Side(style='medium', color='FF000000')
HEADER_FILL = PatternFill('solid', fgColor=NAVY)
CHECK_FILL = PatternFill('solid', fgColor='FFFFC7CE')
INPUT_FILL = PatternFill('solid', fgColor='FFFFF2CC')

TOKEN = re.compile(r'\{([^{}]+)\}')


class SpecError(ValueError):
    pass


# ---------------------------------------------------------------- engine
class Row:
    def __init__(self, key, label, *, hist=None, fcst=None, cells=None, fmt='num', bold=False, total=False,
                 italic=False, indent=0, note=None, check=False, value_col=None, header=False, section=False,
                 input_fill=False):
        self.key, self.label = key, label
        self.hist, self.fcst, self.cells = hist, fcst, cells or {}
        self.fmt, self.bold, self.total, self.italic, self.indent = fmt, bold, total, italic, indent
        self.note, self.check, self.header, self.section = note, check, header, section
        self.value_col = value_col          # column of a single-value row (panel rows)
        self.input_fill = input_fill
        self.r = None


class Sheet:
    """One worksheet: rows declared in order, rendered after every sheet has its row numbers."""

    def __init__(self, model, key, title, company=None, series=True, divider=False, tab=None):
        self.model, self.key, self.company = model, key, company
        self.name = f'{company.ticker}_{key}' if company else key
        self.title = title
        self.series = series                 # time-series sheet (years across) or a panel / table
        self.divider = divider
        self.rows, self.keys = [], {}
        self.tab = tab
        self.start = 8 if series else 6

    # declaring rows
    def add(self, key, label, **kw):
        row = Row(key, label, **kw)
        if key:
            if key in self.keys:
                raise SpecError(f'duplicate row key {key} on {self.name}')
            self.keys[key] = row
        self.rows.append(row)
        return row

    def blank(self, n=1):
        for _ in range(n):
            self.rows.append(Row(None, None))

    def section(self, label):
        self.add(None, label, section=True, bold=True)

    def case_block(self, key, label, hist, values, fmt='pct', notes=None, note=None):
        """4-row case block: live row (historical formula, OFFSET in forecast) + one input row per case."""
        self.add(key, label, hist=hist, fcst='=OFFSET({c}{r},{case},0)', fmt=fmt, note=note, italic=True)
        cases = self.model.cases
        for i, case in enumerate(cases):
            self.add(f'{key}__{i + 1}', case, fcst=values[i], fmt=fmt, indent=1,
                     note=(notes or {}).get(case.lower()))

    def place(self):
        r = self.start
        for row in self.rows:
            row.r = r
            r += 1


class Model:
    def __init__(self, spec):
        self.spec = spec
        self.cases = spec.get('cases') or ['Street', 'Bull', 'Bear']
        self.sheets = []                     # in tab order
        self.by_name = {}
        self.companies = []
        self.checks = []                     # (sheet name, row key) of check rows
        self.na = None
        self.nf = None

    # columns
    def col(self, i):
        return get_column_letter(3 + i)

    @property
    def hist_cols(self):
        return [self.col(i) for i in range(self.na)]

    @property
    def fcst_cols(self):
        return [self.col(self.na + i) for i in range(self.nf)]

    @property
    def all_cols(self):
        return self.hist_cols + self.fcst_cols

    @property
    def note_col(self):
        return self.col(self.na + self.nf + 1)

    def add_sheet(self, sheet):
        self.sheets.append(sheet)
        self.by_name[sheet.name] = sheet
        return sheet

    def try_find(self, ref, here):
        try:
            return self.find(ref, here)
        except SpecError:
            return None

    def find(self, ref, here):
        """Resolve a sheet reference: 'IS' (this company), 'TGCO/IS' (another company), 'Master'."""
        if '/' in ref:
            tkr, key = ref.split('/', 1)
            name = f'{tkr}_{key}'
        elif here.company and f'{here.company.ticker}_{ref}' in self.by_name:
            name = f'{here.company.ticker}_{ref}'
        else:
            name = ref
        if name not in self.by_name:
            raise SpecError(f'unknown sheet {ref} (from {here.name})')
        return self.by_name[name]

    def resolve(self, template, sheet, col, row_num):
        if not isinstance(template, str) or not template.startswith('='):
            return template
        cols = self.all_cols

        def colmod(mod, c):
            if mod is None:
                return c
            if mod == 'p':
                return get_column_letter(max(3, _ci(c) - 1))
            if mod == 'n':
                return get_column_letter(_ci(c) + 1)
            if mod == 'LA':
                return self.hist_cols[-1]
            if mod == 'F1':
                return self.fcst_cols[0]
            if mod == 'LF':
                return self.fcst_cols[-1]
            if mod == 'FA':
                return self.hist_cols[0]
            if re.fullmatch(r'[A-Z]{1,2}', mod):
                return mod
            raise SpecError(f'bad column modifier {mod}')

        def sub(m):
            tok = m.group(1)
            if tok == 'c':
                return col
            if tok == 'r':
                return str(row_num)
            if tok == 'case':
                return '$D$4'
            absolute = tok.endswith('$')
            tok = tok.rstrip('$')
            ref_sheet, key = sheet, tok
            if ':' in tok:
                head, rest = tok.split(':', 1)
                found = self.try_find(head, sheet)
                if found is not None:
                    ref_sheet, key = found, rest
            mod = None
            if '@' in key:
                key, mod = key.split('@', 1)
            if key not in ref_sheet.keys:
                raise SpecError(f'unknown row {key} on {ref_sheet.name} (template {template} on {sheet.name})')
            target = ref_sheet.keys[key]
            prefix = '' if ref_sheet is sheet else f"{_q(ref_sheet.name)}!"
            if absolute or target.value_col:
                c = target.value_col or 'C'
                return f'{prefix}${c}${target.r}'
            if mod and ':' in mod:
                a, b = mod.split(':')
                return f'{prefix}{colmod(a, col)}{target.r}:{colmod(b, col)}{target.r}'
            return f'{prefix}{colmod(mod, col)}{target.r}'

        return TOKEN.sub(sub, template)

    # -------------------------------------------------------- write
    def write(self, path):
        for sh in self.sheets:
            sh.place()
        wb = Workbook()
        wb.remove(wb.active)
        for sh in self.sheets:
            ws = wb.create_sheet(sh.name[:31])
            ws.sheet_view.showGridLines = False
            if sh.tab:
                ws.sheet_properties.tabColor = sh.tab
            if sh.divider:
                ws['B2'] = sh.title
                ws['B2'].font = Font(name=FONT, size=14, bold=True)
                continue
            self._write_sheet(ws, sh)
        wb.calculation = CalcProperties(fullCalcOnLoad=True, iterate=True, iterateCount=1000, iterateDelta=0.000001)
        wb.save(path)
        return path

    def _write_sheet(self, ws, sh):
        f = lambda **k: Font(**{'name': FONT, 'size': SIZE, **k})
        ws.column_dimensions['A'].width = 2
        ws.column_dimensions['B'].width = 40
        if sh.series:
            for c in self.all_cols:
                ws.column_dimensions[c].width = 12
            ws.column_dimensions[get_column_letter(_ci(self.note_col) - 1)].width = 3
            ws.column_dimensions[self.note_col].width = 60
        else:
            for i in range(3, 22):
                ws.column_dimensions[get_column_letter(i)].width = 13
        co = sh.company
        ws['B2'] = co.name if co else self.spec['company']
        ws['B2'].font = f(bold=True, size=12)
        ws['B3'] = sh.title
        ws['B3'].font = f(italic=True)
        if sh.series or sh.key in ('DCF', 'LBO'):
            ws['B4'] = 'Active Case'
            ws['B4'].font = f(bold=True)
            ws['C4'] = '=Master!$C$10'
            ws['C4'].font = Font(name=FONT, size=SIZE, bold=True, color=GREEN)
            ws['D4'] = '=Master!$B$10'
            ws['D4'].font = Font(name=FONT, size=SIZE, color=GREEN)
        if sh.series:
            ws['B6'] = 'For the Fiscal Year Ended'
            for i, c in enumerate(self.all_cols):
                cell = ws[f'{c}6']
                if i == 0:
                    cell.value = self.first_year_end
                else:
                    cell.value = f'=EDATE({get_column_letter(_ci(c) - 1)}6,12)'
                cell.font = Font(name=FONT, size=SIZE, bold=True, color='FFFFFFFF')
                cell.number_format = FMT['yearA'] if i < self.na else FMT['yearE']
                cell.alignment = Alignment(horizontal='right')
            for c in ['B'] + self.all_cols:
                ws[f'{c}6'].fill = HEADER_FILL
            ws['B6'].font = Font(name=FONT, size=SIZE, bold=True, color='FFFFFFFF')
            ws[f'{self.note_col}6'] = 'Notes and sources'
            ws[f'{self.note_col}6'].font = f(bold=True, italic=True)
            ws.freeze_panes = 'C7'
        for row in sh.rows:
            r = row.r
            if row.label is not None:
                lab = ws[f'B{r}']
                lab.value = row.label
                lab.font = f(bold=row.bold or row.total or row.section, italic=row.italic and not row.bold,
                             underline='single' if row.section else None)
                if row.indent:
                    lab.alignment = Alignment(indent=row.indent)
            cells = {}
            if sh.series:
                for i, c in enumerate(self.all_cols):
                    src = row.hist if i < self.na else row.fcst
                    j = i if i < self.na else i - self.na
                    v = _pick(src, j, i, self.na)
                    if v is not None:
                        cells[c] = v
            if row.value_col and row.hist is not None and not row.cells:
                cells[row.value_col] = row.hist
            cells.update(row.cells)
            for c, v in cells.items():
                cell = ws[f'{c}{r}']
                val = self.resolve(v, sh, c, r)
                cell.value = val
                cell.number_format = FMT.get(row.fmt, row.fmt)
                color = _color(val)
                cell.font = Font(name=FONT, size=SIZE, color=color, bold=row.bold or row.total,
                                 italic=row.italic and not row.bold)
                if row.total:
                    cell.border = Border(top=THIN)
                if row.input_fill and color == BLUE:
                    cell.fill = INPUT_FILL
            if row.check and cells:
                rng = f'{min(cells)}{r}:{max(cells)}{r}' if len(cells) > 1 else f'{list(cells)[0]}{r}'
                ws.conditional_formatting.add(rng, CellIsRule(operator='notEqual', formula=['0'], fill=CHECK_FILL))
            if row.note:
                n = ws[f'{self.note_col if sh.series else _next_free(cells)}{r}']
                n.value = row.note
                n.font = Font(name=FONT, size=SIZE - 1, italic=True, color='FF595959')
            if row.header:
                for c in ['B'] + sorted(cells, key=_ci):
                    cell = ws[f'{c}{r}']
                    if isinstance(cell.value, str) and cell.value.startswith('='):
                        # formulas keep their color code; shade them so the axis reads as a header
                        cell.font = Font(name=FONT, size=SIZE, bold=True, color=_color(cell.value))
                        cell.fill = PatternFill('solid', fgColor='FFD9E1F2')
                    else:
                        cell.font = Font(name=FONT, size=SIZE, bold=True, color='FFFFFFFF')
                        cell.fill = HEADER_FILL
        for fn in getattr(sh, 'after', []):
            fn(ws)


def _ci(c):
    from openpyxl.utils import column_index_from_string
    return column_index_from_string(c)


def _next_free(cells):
    return get_column_letter(max([_ci(c) for c in cells] + [3]) + 2)


def _q(name):
    return name if re.fullmatch(r'[A-Za-z_][A-Za-z0-9_]*', name) else "'" + name.replace("'", "''") + "'"


def _pick(src, j, i, na):
    """Value for one column: a list (by position within its block), a template, or a callable."""
    if src is None:
        return None
    if callable(src):
        return src(j, i)
    if isinstance(src, (list, tuple)):
        return src[j] if j < len(src) else None
    if isinstance(src, dict):
        return src.get(j)
    return src


def _color(val):
    if isinstance(val, str) and val.startswith('='):
        return GREEN if '!' in val else BLACK
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return BLUE
    if isinstance(val, (dt.date, dt.datetime)):
        return BLUE
    return BLACK


def skip_first(template, n=1):
    """A historical template that starts in the (n+1)th actual year (growth rates, changes)."""
    return lambda j, i: None if j < n else template


def neg(values):
    return [None if v is None else -v for v in values]


# ---------------------------------------------------------------- spec helpers
class Company:
    def __init__(self, spec, model, role='company'):
        self.spec, self.model, self.role = spec, model, role
        self.name = spec['company']
        self.ticker = re.sub(r'[^A-Za-z0-9]', '', spec['ticker'].split(':')[-1]).upper()
        self.h = spec['historicals']
        self.a = spec.get('assumptions', {})
        # where this company's share price lives: Master for the main company, the deal sheet for a target
        self.price_ref = 'Master:price$' if role == 'company' else f'{self.ticker}/Merger:tgt_px$'

    def hist(self, *path, default=None, required=True):
        cur = self.h
        for p in path:
            if not isinstance(cur, dict) or p not in cur:
                if required and default is None:
                    raise SpecError(f'{self.ticker}: historicals.{".".join(path)} is missing')
                return default
            cur = cur[p]
        if isinstance(cur, list) and len(cur) != self.model.na:
            raise SpecError(f'{self.ticker}: historicals.{".".join(path)} needs {self.model.na} values, got {len(cur)}')
        return cur

    def case(self, name, default=None):
        """[[case1 values], [case2], [case3]] for a driver, each the length of the forecast."""
        a = self.a.get(name)
        if a is None:
            if default is None:
                raise SpecError(f'{self.ticker}: assumptions.{name} is missing')
            a = default
        return self.case_of(a, name)

    def case_of(self, a, name):
        nf, cases = self.model.nf, self.model.cases
        if not isinstance(a, dict):
            a = {c.lower(): a for c in cases}
        out = []
        for c in cases:
            v = a.get(c.lower(), a.get('base') if c.lower() == 'street' else None)
            if v is None:
                v = a.get(cases[0].lower())
            if v is None:
                raise SpecError(f'{self.ticker}: assumptions.{name}.{c.lower()} is missing')
            if not isinstance(v, list):
                v = [v] * nf
            if len(v) != nf:
                raise SpecError(f'{self.ticker}: assumptions.{name}.{c.lower()} needs {nf} values, got {len(v)}')
            out.append(v)
        return out

    def notes(self, name):
        a = self.a.get(name)
        if isinstance(a, dict):
            return a.get('notes') or {k: v for k, v in a.items() if k.endswith('_note')}
        return None

    def note(self, name):
        a = self.a.get(name)
        return a.get('note') if isinstance(a, dict) else None


def last_only(model, template):
    na = model.na
    return lambda j, i: template if j == na - 1 else None


# ---------------------------------------------------------------- company block
def build_company(model, co, tab):
    na, nf = model.na, model.nf
    tk = co.ticker
    m = model
    S = lambda key, title, **kw: m.add_sheet(Sheet(m, key, title, company=co, tab=tab, **kw))

    m.add_sheet(Sheet(m, 'Statements >>', f'{co.name}: Financial Statements', company=co, divider=True, tab=tab))
    IS = S('IS', 'Income Statement ($ in millions, except per share)')
    BS = S('BS', 'Balance Sheet ($ in millions)')
    CF = S('CF', 'Cash Flow Statement ($ in millions)')
    m.add_sheet(Sheet(m, 'M&D >>', f'{co.name}: Models and Drivers', company=co, divider=True, tab=tab))
    AS = S('Assumptions', 'Assumptions ($ in millions)')
    RV = S('Revenue', 'Revenue Build ($ in millions)')
    NW = S('NWC', 'Net Working Capital Schedule ($ in millions)')
    PP = S('PPE', 'PP&E Schedule ($ in millions)')
    EQ = S('Equity', 'Equity Schedule ($ in millions)')
    DB = S('Debt', 'Debt Schedule ($ in millions)')
    co.sheets = dict(IS=IS, BS=BS, CF=CF, AS=AS, RV=RV, NW=NW, PP=PP, EQ=EQ, DB=DB)

    g = lambda t: skip_first(t)            # growth-style historical template
    last = lambda t: last_only(m, t)

    # ---------------- Revenue
    segs = co.spec.get('segments') or [dict(name='Total Revenue', revenue=co.hist('income_statement', 'revenue'),
                                            growth=co.a.get('revenue_growth'))]
    reported = co.h.get('income_statement', {}).get('revenue')
    if reported and co.spec.get('segments'):
        for j in range(na):
            tot = sum(sg['revenue'][j] for sg in segs if len(sg['revenue']) == na)
            if any(len(sg['revenue']) != na for sg in segs):
                raise SpecError(f'{tk}: every segment revenue list needs {na} historical values')
            if abs(tot - reported[j]) > 0.5:
                raise SpecError(f'{tk}: segment revenue adds to {tot:,.1f} in year {j + 1}, '
                                f'but historicals.income_statement.revenue says {reported[j]:,.1f}')
    RV.section('Revenue by Segment')
    seg_keys = []
    for i, sgm in enumerate(segs):
        k = f'seg{i + 1}'
        seg_keys.append(k)
        vals = sgm['revenue']
        if len(vals) != na:
            raise SpecError(f'{tk}: segment {sgm["name"]} needs {na} historical values')
        RV.add(k, sgm['name'], hist=vals, fcst=f'={{{k}@p}}*(1+{{{k}_g}})', bold=True, note=sgm.get('source'))
        growth = sgm.get('growth') if sgm.get('growth') is not None else co.a.get('revenue_growth')
        if growth is None:
            raise SpecError(f'{tk}: segment {sgm["name"]} needs growth assumptions')
        RV.case_block(f'{k}_g', '% Growth', g(f'={{{k}}}/{{{k}@p}}-1'), co.case_of(growth, f'{sgm["name"]} growth'),
                      notes=growth.get('notes') if isinstance(growth, dict) else None,
                      note=growth.get('note') if isinstance(growth, dict) else None)
        RV.blank()
    RV.add('revenue', 'Total Revenue', hist='=SUM(' + ','.join('{%s}' % k for k in seg_keys) + ')',
           fcst='=SUM(' + ','.join('{%s}' % k for k in seg_keys) + ')', total=True)
    RV.add('revenue_g', '% Growth', hist=g('={revenue}/{revenue@p}-1'), fcst='={revenue}/{revenue@p}-1', fmt='pct', italic=True)
    if len(segs) > 1:
        RV.blank()
        RV.section('Revenue Mix')
        for k, sgm in zip(seg_keys, segs):
            RV.add(f'{k}_mix', f'{sgm["name"]} % of Total', hist=f'={{{k}}}/{{revenue}}', fcst=f'={{{k}}}/{{revenue}}',
                   fmt='pct', italic=True)

    # ---------------- Income statement
    inc = co.h['income_statement']
    IS.add('revenue', 'Total Revenue', hist='={Revenue:revenue}', fcst='={Revenue:revenue}', bold=True)
    IS.add('revenue_g', '% Growth', hist=g('={revenue}/{revenue@p}-1'), fcst='={revenue}/{revenue@p}-1', fmt='pct', italic=True)
    IS.blank()
    IS.add('cogs', 'Cost of Goods Sold', hist=neg(co.hist('income_statement', 'cogs')), fcst='=-{Assumptions:cogs}')
    IS.add('gross', 'Gross Profit', hist='={revenue}+{cogs}', fcst='={revenue}+{cogs}', total=True)
    IS.add('gross_m', '% Margin', hist='={gross}/{revenue}', fcst='={gross}/{revenue}', fmt='pct', italic=True)
    IS.blank()
    opex = [('sga', 'Selling, General and Administrative'), ('rnd', 'Research and Development'),
            ('other_opex', 'Other Operating Expense, Net')]
    opex = [(k, l) for k, l in opex if k in inc]
    if not opex:
        raise SpecError(f'{tk}: historicals.income_statement needs at least sga')
    for k, l in opex:
        IS.add(k, l, hist=neg(co.hist('income_statement', k)), fcst=f'=-{{Assumptions:{k}}}')
    first, lastk = opex[0][0], opex[-1][0]
    IS.add('opex', 'Total Operating Expenses', hist=f'=SUM({{{first}}}:{{{lastk}}})',
           fcst=f'=SUM({{{first}}}:{{{lastk}}})', total=True)
    IS.blank()
    IS.add('ebit', 'Operating Income (EBIT)', hist='={gross}+{opex}', fcst='={gross}+{opex}', total=True)
    IS.add('ebit_m', '% Margin', hist='={ebit}/{revenue}', fcst='={ebit}/{revenue}', fmt='pct', italic=True)
    IS.add('ebit_g', '% Growth', hist=g('={ebit}/{ebit@p}-1'), fcst='={ebit}/{ebit@p}-1', fmt='pct', italic=True)
    IS.blank()
    IS.add('int_exp', 'Interest Expense', hist=neg(co.hist('income_statement', 'interest_expense')),
           fcst='=-{Debt:int_exp}')
    IS.add('int_inc', 'Interest Income', hist=co.hist('income_statement', 'interest_income', default=[0] * na),
           fcst='={Debt:int_inc}')
    IS.add('other_inc', 'Other Income (Expense), Net', hist=co.hist('income_statement', 'other_income', default=[0] * na),
           fcst='={Assumptions:other_inc}')
    IS.add('ebt', 'Earnings Before Taxes', hist='={ebit}+SUM({int_exp}:{other_inc})',
           fcst='={ebit}+SUM({int_exp}:{other_inc})', total=True)
    IS.add('ebt_m', '% Margin', hist='={ebt}/{revenue}', fcst='={ebt}/{revenue}', fmt='pct', italic=True)
    IS.add('tax', 'Provision for Income Taxes', hist=neg(co.hist('income_statement', 'tax')), fcst='=-{Assumptions:tax}')
    IS.add('ni', 'Net Income', hist='={ebt}+{tax}', fcst='={ebt}+{tax}', total=True)
    IS.add('ni_m', '% Margin', hist='={ni}/{revenue}', fcst='={ni}/{revenue}', fmt='pct', italic=True)
    IS.add('ni_g', '% Growth', hist=g('={ni}/{ni@p}-1'), fcst='={ni}/{ni@p}-1', fmt='pct', italic=True)
    IS.blank()
    IS.add('shares', 'Diluted Shares Outstanding (mm)', hist=co.hist('income_statement', 'diluted_shares'),
           fcst='={Equity:shares}')
    IS.add('eps', 'Diluted EPS ($)', hist='={ni}/{shares}', fcst='={ni}/{shares}', fmt='usd', bold=True)
    IS.add('eps_g', '% Growth', hist=g('={eps}/{eps@p}-1'), fcst='={eps}/{eps@p}-1', fmt='pct', italic=True)
    IS.blank()
    IS.section('EBITDA Calculation')
    IS.add('ebit2', 'Operating Income (EBIT)', hist='={ebit}', fcst='={ebit}')
    IS.add('da', '(+) Depreciation and Amortization', hist='={PPE:da}', fcst='={PPE:da}')
    IS.add('ebitda', 'EBITDA', hist='={ebit2}+{da}', fcst='={ebit2}+{da}', total=True)
    IS.add('ebitda_m', '% Margin', hist='={ebitda}/{revenue}', fcst='={ebitda}/{revenue}', fmt='pct', italic=True)
    IS.add('ebitda_g', '% Growth', hist=g('={ebitda}/{ebitda@p}-1'), fcst='={ebitda}/{ebitda@p}-1', fmt='pct', italic=True)

    # ---------------- Assumptions
    AS.add('revenue', 'Total Revenue', hist='={IS:revenue}', fcst='={IS:revenue}', bold=True)
    AS.blank()
    AS.section('Operating Costs (% of revenue)')
    for k, l in [('cogs', 'Cost of Goods Sold')] + opex:
        AS.add(k, l, hist=f'=-{{IS:{k}}}', fcst=f'={{{k}_pct}}*{{revenue}}', bold=True)
        AS.case_block(f'{k}_pct', '% of Revenue', f'={{{k}}}/{{revenue}}', co.case(f'{k}_pct'),
                      notes=co.notes(f'{k}_pct'), note=co.note(f'{k}_pct'))
        AS.blank()
    AS.section('Non-operating')
    oi = co.a.get('other_income', 0)
    oi = oi if isinstance(oi, list) else [oi] * nf
    AS.add('other_inc', 'Other Income (Expense), Net', hist='={IS:other_inc}', fcst=oi,
           note=co.note('other_income') or 'Held at the input amount; non-operating items are not forecast from revenue')
    AS.blank()
    AS.section('Taxes (% of pre-tax income)')
    AS.add('ebt', 'Earnings Before Taxes', hist='={IS:ebt}', fcst='={IS:ebt}')
    AS.add('tax', 'Provision for Income Taxes', hist='=-{IS:tax}', fcst='={tax_rate}*{ebt}', bold=True)
    AS.case_block('tax_rate', 'Effective Tax Rate', '={tax}/{ebt}', co.case('tax_rate'),
                  notes=co.notes('tax_rate'), note=co.note('tax_rate') or 'Tax = effective rate x pre-tax income')

    # ---------------- NWC
    bs = co.h['balance_sheet']
    NW.add('revenue', 'Total Revenue', hist='={IS:revenue}', fcst='={IS:revenue}')
    NW.add('cogs', 'Cost of Goods Sold', hist='=-{IS:cogs}', fcst='=-{IS:cogs}')
    NW.add('days', 'Days in Year', cells={'C': 365}, value_col='C', fmt='int',
           note='Day count used by every days ratio on this sheet')
    NW.blank()
    nwc_items = [
        ('ar', 'Accounts Receivable', 'asset', 'revenue', 'Days Sales Outstanding', 'ar_days'),
        ('inv', 'Inventory', 'asset', 'cogs', 'Days Inventory Outstanding (on COGS)', 'inventory_days'),
        ('oca', 'Prepaid and Other Current Assets', 'asset', 'revenue', '% of Revenue', 'other_ca_pct'),
        ('ap', 'Accounts Payable', 'liab', 'cogs', 'Days Payable Outstanding (on COGS)', 'ap_days'),
        ('accr', 'Accrued Liabilities', 'liab', 'revenue', 'Accrued Days (on revenue)', 'accrued_days'),
        ('ocl', 'Other Current Liabilities', 'liab', 'revenue', '% of Revenue', 'other_cl_pct'),
    ]
    bs_key = dict(ar='accounts_receivable', inv='inventory', oca='other_current_assets', ap='accounts_payable',
                  accr='accrued_liabilities', ocl='other_current_liabilities')
    present = [it for it in nwc_items if bs_key[it[0]] in bs]
    for side, title in (('asset', 'Current Assets'), ('liab', 'Current Liabilities')):
        NW.section(title)
        for k, l, s_, base, dl, akey in [it for it in present if it[2] == side]:
            if akey.endswith('_pct'):
                NW.add(k, l, hist=f'={{BS:{k}}}', fcst=f'={{{k}_drv}}*{{{base}}}', bold=True)
                NW.case_block(f'{k}_drv', dl, f'={{{k}}}/{{{base}}}', co.case(akey), notes=co.notes(akey), note=co.note(akey))
            else:
                NW.add(k, l, hist=f'={{BS:{k}}}', fcst=f'={{{k}_drv}}/{{days$}}*{{{base}}}', bold=True)
                NW.case_block(f'{k}_drv', dl, f'={{{k}}}/{{{base}}}*{{days$}}', co.case(akey), fmt='days',
                              notes=co.notes(akey), note=co.note(akey))
            NW.blank()
    assets = [it[0] for it in present if it[2] == 'asset']
    liabs = [it[0] for it in present if it[2] == 'liab']
    sum_t = lambda ks: '=' + '+'.join('{%s}' % k for k in ks) if ks else None
    NW.add('ca', 'Operating Current Assets', hist=sum_t(assets), fcst=sum_t(assets), total=True)
    NW.add('cl', 'Operating Current Liabilities', hist=sum_t(liabs), fcst=sum_t(liabs), total=True)
    NW.add('nwc', 'Net Working Capital', hist='={ca}-{cl}', fcst='={ca}-{cl}', total=True)
    NW.add('change', '(Increase) / Decrease in NWC', hist=g('={nwc@p}-{nwc}'), fcst='={nwc@p}-{nwc}',
           note='Cash impact: a rise in working capital uses cash')

    # ---------------- PP&E
    cfh = co.h.get('cash_flow', {})
    PP.add('revenue', 'Total Revenue', hist='={IS:revenue}', fcst='={IS:revenue}')
    PP.blank()
    PP.add('beg', 'Beginning Net PP&E', hist=g('={end@p}'), fcst='={end@p}')
    PP.add('capex', '(+) Capital Expenditures', hist=co.hist('cash_flow', 'capex'), fcst='={capex_pct}*{revenue}')
    PP.add('da', '(-) Depreciation and Amortization', hist=co.hist('cash_flow', 'd_and_a'), fcst='={da_pct}*{beg}')
    PP.add('other', '(+/-) Other (disposals, acquisitions, FX)', hist=g('={end}-{beg}-{capex}+{da}'),
           note='Historical plug to the reported balance; not forecast')
    PP.add('end', 'Ending Net PP&E', hist='={BS:ppe}', fcst='={beg}+{capex}-{da}', total=True)
    PP.blank()
    PP.section('Drivers')
    PP.case_block('capex_pct', 'CapEx % of Revenue', '={capex}/{revenue}', co.case('capex_pct'),
                  notes=co.notes('capex_pct'), note=co.note('capex_pct'))
    PP.blank()
    PP.case_block('da_pct', 'D&A % of Beginning Net PP&E', g('={da}/{beg}'), co.case('da_pct'),
                  notes=co.notes('da_pct'), note=co.note('da_pct'))

    # ---------------- Equity
    EQ.add('revenue', 'Total Revenue', hist='={IS:revenue}', fcst='={IS:revenue}')
    EQ.add('ni', 'Net Income', hist='={IS:ni}', fcst='={IS:ni}')
    EQ.blank()
    EQ.section('Common Stock and APIC')
    EQ.add('apic_beg', 'Beginning Balance', hist=g('={apic_end@p}'), fcst='={apic_end@p}')
    EQ.add('sbc', '(+) Stock-Based Compensation', hist=co.hist('cash_flow', 'sbc', default=[0] * na),
           fcst='={sbc_pct}*{revenue}')
    EQ.add('apic_other', '(+/-) Other', hist=g('={apic_end}-{apic_beg}-{sbc}'), note='Historical plug to the reported balance')
    EQ.add('apic_end', 'Ending Balance', hist='={BS:apic}', fcst='={apic_beg}+{sbc}', total=True)
    EQ.case_block('sbc_pct', 'SBC % of Revenue', '={sbc}/{revenue}', co.case('sbc_pct', default=0),
                  notes=co.notes('sbc_pct'), note=co.note('sbc_pct'))
    EQ.blank()
    EQ.section('Retained Earnings')
    EQ.add('re_beg', 'Beginning Balance', hist=g('={re_end@p}'), fcst='={re_end@p}')
    EQ.add('re_ni', '(+) Net Income', hist=g('={ni}'), fcst='={ni}')
    EQ.add('div', '(-) Dividends', hist=co.hist('cash_flow', 'dividends', default=[0] * na), fcst='={payout}*{ni}')
    EQ.add('buyback', '(-) Share Repurchases', hist=co.hist('cash_flow', 'buybacks', default=[0] * na), fcst='={bb_amt}')
    EQ.add('re_other', '(+/-) Other', hist=g('={re_end}-{re_beg}-{re_ni}+{div}+{buyback}'),
           note='Historical plug to the reported balance')
    EQ.add('re_end', 'Ending Balance', hist='={BS:re}', fcst='={re_beg}+{re_ni}-{div}-{buyback}', total=True,
           note='Repurchases are charged to retained earnings')
    EQ.case_block('payout', 'Dividend Payout % of Net Income', '={div}/{ni}', co.case('payout_pct', default=0),
                  notes=co.notes('payout_pct'), note=co.note('payout_pct'))
    EQ.case_block('bb_amt', 'Share Repurchases ($mm)', '={buyback}', co.case('buybacks', default=0), fmt='num',
                  notes=co.notes('buybacks'), note=co.note('buybacks'))
    EQ.blank()
    EQ.section('Diluted Shares')
    EQ.add('price', 'Repurchase Price per Share ($)', hist=last('={' + co.price_ref + '}'), fcst='={price@p}', fmt='usd',
           note='Current share price held flat; set your own path if you expect a move')
    EQ.add('shares', 'Diluted Shares Outstanding (mm)', hist='={IS:shares}', fcst='={shares@p}-{buyback}/{price}',
           total=True)

    # ---------------- Debt
    debt = co.spec.get('debt', {})
    tranches = debt.get('tranches') or [dict(name='Long-Term Debt', balance=co.hist('balance_sheet', 'debt')[-1],
                                             rate=co.spec.get('wacc', {}).get('pre_tax_cost_of_debt', 0.05),
                                             amortization=0, sweep=False)]
    DB.section('Settings')
    DB.add('circ', 'Circularity Switch (1 = average balances)', cells={'C': int(debt.get('circularity', 1))},
           value_col='C', fmt='flag', input_fill=True,
           note='1 = interest on average balances (needs iterative calculation, on in this file); 0 = beginning balances')
    DB.add('min_cash', 'Minimum Cash Balance', cells={'C': debt.get('min_cash', 0)}, value_col='C')
    DB.add('cash_rate', 'Interest Rate on Cash', cells={'C': debt.get('cash_rate', 0.0)}, value_col='C', fmt='pct')
    DB.blank()
    DB.section('Cash Available for Debt Repayment')
    DB.add('ni', 'Net Income', fcst='={IS:ni}')
    DB.add('da', '(+) Depreciation and Amortization', fcst='={PPE:da}')
    DB.add('sbc', '(+) Stock-Based Compensation', fcst='={Equity:sbc}')
    DB.add('nwc', '(+/-) Change in Net Working Capital', fcst='={NWC:change}')
    DB.add('capex', '(-) Capital Expenditures', fcst='=-{PPE:capex}')
    DB.add('div', '(-) Dividends', fcst='=-{Equity:div}')
    DB.add('bb', '(-) Share Repurchases', fcst='=-{Equity:buyback}')
    DB.add('fcf', 'Free Cash Flow after Dividends and Buybacks', fcst='=SUM({ni}:{bb})', total=True)
    DB.blank()
    DB.add('beg_cash', 'Beginning Cash', fcst='={BS:cash@p}')
    DB.add('less_min', '(-) Minimum Cash', fcst='=-{min_cash$}')
    DB.add('issue', '(+) New Debt Issuance', fcst='=' + '+'.join('{t%d_iss}' % (i + 1) for i in range(len(tranches))))
    DB.add('avail', 'Cash Available for Debt Repayment', fcst='={beg_cash}+{fcf}+{less_min}+{issue}', total=True)
    DB.add('mand', '(-) Mandatory Repayment', fcst='=' + '+'.join('{t%d_mand}' % (i + 1) for i in range(len(tranches))))
    DB.add('avail2', 'Cash Available for Optional Repayment', fcst='={avail}+{mand}', total=True)
    DB.blank()
    prev_left = 'avail2'
    for i, t in enumerate(tranches):
        n = i + 1
        p = f't{n}'
        rev = t.get('revolver', False)
        DB.section(t['name'])
        DB.add(f'{p}_cap', 'Facility Size' if rev else 'Original Principal',
               cells={'C': t.get('size', t['balance']) if rev else t.get('original', t['balance'])}, value_col='C')
        DB.add(f'{p}_amort', 'Mandatory Amortization (% of original per year)', cells={'C': t.get('amortization', 0)},
               value_col='C', fmt='pct')
        if not rev:          # a revolver always draws and repays from the cash left, so it needs no sweep switch
            DB.add(f'{p}_sweep', 'Cash Sweep (1 = yes)', cells={'C': int(bool(t.get('sweep', False)))},
                   value_col='C', fmt='flag')
        rate = t['rate'] if isinstance(t['rate'], list) else [t['rate']] * nf
        DB.add(f'{p}_rate', 'Interest Rate', fcst=rate, fmt='pct', note=t.get('note'))
        DB.add(f'{p}_beg', 'Beginning Balance', fcst=f'={{{p}_end@p}}')
        iss = t.get('issuance', [0] * nf)
        DB.add(f'{p}_iss', '(+) Issuance', fcst=iss)
        DB.add(f'{p}_mand', '(-) Mandatory Repayment', fcst=f'=-MIN({{{p}_beg}},{{{p}_amort$}}*{{{p}_cap$}})')
        if rev:
            DB.add(f'{p}_opt', '(+) Draw / (-) Repayment',
                   fcst=(f'=IF({{{prev_left}}}<0,MIN(-{{{prev_left}}},{{{p}_cap$}}-{{{p}_beg}}-{{{p}_iss}}-{{{p}_mand}}),'
                         f'-MIN({{{p}_beg}}+{{{p}_iss}}+{{{p}_mand}},{{{prev_left}}}))'))
            left = f'={{{prev_left}}}+{{{p}_opt}}'
        else:
            DB.add(f'{p}_opt', '(-) Optional Repayment (Sweep)',
                   fcst=f'=IF({{{p}_sweep$}}=1,-MIN(MAX(0,{{{prev_left}}}),{{{p}_beg}}+{{{p}_iss}}+{{{p}_mand}}),0)')
            left = f'={{{prev_left}}}+{{{p}_opt}}'
        DB.add(f'{p}_end', 'Ending Balance', hist=last(t['balance']),
               fcst=f'={{{p}_beg}}+{{{p}_iss}}+{{{p}_mand}}+{{{p}_opt}}', total=True)
        DB.add(f'{p}_int', 'Interest Expense',
               fcst=f'={{{p}_rate}}*IF({{circ$}}=1,AVERAGE({{{p}_beg}},{{{p}_end}}),{{{p}_beg}})')
        DB.add(f'{p}_left', 'Cash Remaining after This Tranche', fcst=left, italic=True)
        prev_left = f'{p}_left'
        DB.blank()
    ends = [f'{{t{i + 1}_end}}' for i in range(len(tranches))]
    DB.section('Summary')
    DB.add('total_debt', 'Total Debt', hist=last('=' + '+'.join(ends)), fcst='=' + '+'.join(ends), total=True)
    DB.add('int_exp', 'Total Interest Expense', fcst='=' + '+'.join(f'{{t{i + 1}_int}}' for i in range(len(tranches))))
    DB.add('int_inc', 'Interest Income on Cash', fcst='={cash_rate$}*{beg_cash}',
           note='On beginning cash, so cash interest never makes the model circular')
    DB.add('net_borrow', 'Net Borrowing / (Repayment)',
           fcst='=' + '+'.join(f'{{t{i + 1}_iss}}+{{t{i + 1}_mand}}+{{t{i + 1}_opt}}' for i in range(len(tranches))))
    DB.add('end_cash', 'Ending Cash', fcst='={beg_cash}+{fcf}+{net_borrow}', total=True)
    DB.add('cash_check', 'Cash Check (vs. cash flow statement)', fcst='=ROUND({end_cash}-{CF:end_cash},1)', check=True,
           fmt='num', bold=True)
    DB.add('debt_tie', 'Opening Debt Check (vs. balance sheet)', hist=last('=ROUND({total_debt}-{BS:debt},1)'),
           check=True, bold=True, note='Tranche opening balances must add up to balance sheet debt')
    m.checks += [(DB.name, 'cash_check'), (DB.name, 'debt_tie')]

    # ---------------- Balance sheet
    def bsrow(key, label, spec_key, fcst, **kw):
        BS.add(key, label, hist=co.hist('balance_sheet', spec_key, default=[0] * na, required=False), fcst=fcst, **kw)

    BS.section('Assets')
    bsrow('cash', 'Cash and Equivalents', 'cash', '={CF:end_cash}')
    for k, _, s_, *_ in nwc_items:
        if s_ == 'asset' and bs_key[k] in bs:
            bsrow(k, dict(ar='Accounts Receivable', inv='Inventory', oca='Prepaid and Other Current Assets')[k],
                  bs_key[k], f'={{NWC:{k}}}')
    ca_keys = ['cash'] + [k for k in assets]
    BS.add('tca', 'Total Current Assets', hist=f'=SUM({{cash}}:{{{ca_keys[-1]}}})', fcst=f'=SUM({{cash}}:{{{ca_keys[-1]}}})',
           total=True)
    bsrow('ppe', 'Property, Plant and Equipment, Net', 'ppe', '={PPE:end}')
    bsrow('gw', 'Goodwill and Intangibles', 'goodwill_intangibles', '={gw@p}')
    bsrow('onca', 'Other Non-current Assets', 'other_noncurrent_assets', '={onca@p}',
          note='Held flat in the forecast')
    BS.add('ta', 'Total Assets', hist='={tca}+SUM({ppe}:{onca})', fcst='={tca}+SUM({ppe}:{onca})', total=True)
    BS.blank()
    BS.section('Liabilities')
    for k, _, s_, *_ in nwc_items:
        if s_ == 'liab' and bs_key[k] in bs:
            bsrow(k, dict(ap='Accounts Payable', accr='Accrued Liabilities', ocl='Other Current Liabilities')[k],
                  bs_key[k], f'={{NWC:{k}}}')
    BS.add('tcl', 'Total Current Liabilities', hist=f'=SUM({{{liabs[0]}}}:{{{liabs[-1]}}})',
           fcst=f'=SUM({{{liabs[0]}}}:{{{liabs[-1]}}})', total=True)
    bsrow('debt', 'Total Debt', 'debt', '={Debt:total_debt}')
    bsrow('oncl', 'Other Non-current Liabilities', 'other_noncurrent_liabilities', '={oncl@p}', note='Held flat in the forecast')
    BS.add('tl', 'Total Liabilities', hist='={tcl}+{debt}+{oncl}', fcst='={tcl}+{debt}+{oncl}', total=True)
    BS.blank()
    BS.section("Shareholders' Equity")
    bsrow('apic', 'Common Stock and APIC', 'common_stock_apic', '={Equity:apic_end}')
    bsrow('re', 'Retained Earnings', 're' if 're' in bs else 'retained_earnings', '={Equity:re_end}')
    bsrow('oeq', 'Other Equity (AOCI, treasury, NCI)', 'other_equity', '={oeq@p}', note='Held flat in the forecast')
    BS.add('te', "Total Shareholders' Equity", hist='=SUM({apic}:{oeq})', fcst='=SUM({apic}:{oeq})', total=True)
    BS.blank()
    BS.add('tle', 'Total Liabilities and Equity', hist='={tl}+{te}', fcst='={tl}+{te}', total=True)
    BS.blank()
    BS.add('check', 'Balance Check', hist='=ROUND({ta}-{tle},1)', fcst='=ROUND({ta}-{tle},1)', check=True, bold=True,
           note='Must be zero in every year')
    m.checks.append((BS.name, 'check'))

    # ---------------- Cash flow
    CF.section('Operating Activities')
    CF.add('ni', 'Net Income', hist=g('={IS:ni}'), fcst='={IS:ni}')
    CF.add('da', '(+) Depreciation and Amortization', hist=g('={PPE:da}'), fcst='={PPE:da}')
    CF.add('sbc', '(+) Stock-Based Compensation', hist=g('={Equity:sbc}'), fcst='={Equity:sbc}')
    CF.add('nwc', '(+/-) Change in Net Working Capital', hist=g('={NWC:change}'), fcst='={NWC:change}')
    CF.add('cfo', 'Cash from Operating Activities', hist=g('=SUM({ni}:{nwc})'), fcst='=SUM({ni}:{nwc})', total=True)
    CF.blank()
    CF.section('Investing Activities')
    CF.add('capex', '(-) Capital Expenditures', hist=g('=-{PPE:capex}'), fcst='=-{PPE:capex}')
    CF.add('cfi', 'Cash from Investing Activities', hist=g('={capex}'), fcst='={capex}', total=True)
    CF.blank()
    CF.section('Financing Activities')
    CF.add('div', '(-) Dividends', hist=g('=-{Equity:div}'), fcst='=-{Equity:div}')
    CF.add('bb', '(-) Share Repurchases', hist=g('=-{Equity:buyback}'), fcst='=-{Equity:buyback}')
    CF.add('borrow', '(+/-) Net Borrowing / (Repayment)', hist=g('={BS:debt}-{BS:debt@p}'), fcst='={Debt:net_borrow}')
    CF.add('cff', 'Cash from Financing Activities', hist=g('=SUM({div}:{borrow})'), fcst='=SUM({div}:{borrow})', total=True)
    CF.blank()
    CF.add('other', 'Other, Net (reconciles to reported cash)', hist=g('={BS:cash}-{BS:cash@p}-{cfo}-{cfi}-{cff}'),
           note='Historical only: items the summary model does not split out (acquisitions, FX, other)')
    CF.add('net', 'Net Change in Cash', hist=g('={cfo}+{cfi}+{cff}+{other}'), fcst='={cfo}+{cfi}+{cff}', total=True)
    CF.add('beg_cash', 'Beginning Cash', hist=g('={BS:cash@p}'), fcst='={end_cash@p}')
    CF.add('end_cash', 'Ending Cash', hist='={BS:cash}', fcst='={beg_cash}+{net}', total=True)
    return co


# ---------------------------------------------------------------- Master and cover
def build_front(model, spec):
    m = model
    CV = m.add_sheet(Sheet(m, 'Cover', f'{spec.get("project", spec["company"])}', series=False))
    CV.add('prepared', 'Prepared by', cells={'C': ', '.join(spec.get('team', [])) or 'Analyst team'}, value_col='C', fmt='text')
    CV.add('date', 'Date', cells={'C': '=TODAY()'}, value_col='C', fmt='date')
    CV.add('illus', 'Note', cells={'C': spec.get('disclaimer', 'Built with model_build.py from a YAML spec')}, value_col='C',
           fmt='text')
    CV.blank()
    CV.section('Color code')
    CV.add('k_blue', 'Blue', cells={'C': 'Hard-coded input'}, value_col='C', fmt='text')
    CV.add('k_black', 'Black', cells={'C': 'Formula on the same sheet'}, value_col='C', fmt='text')
    CV.add('k_green', 'Green', cells={'C': 'Formula linking to another sheet'}, value_col='C', fmt='text')

    MS = m.add_sheet(Sheet(m, 'Master', 'Master Inputs', series=False))
    MS.start = 5
    MS.add('ticker', 'Ticker', cells={'C': spec['ticker']}, value_col='C', fmt='text')
    MS.add('val_date', 'Valuation Date', cells={'C': _date(spec.get('valuation_date') or dt.date.today())}, value_col='C',
           fmt='date', input_fill=True)
    MS.add('price', 'Current Share Price ($)', cells={'C': spec['share_price']}, value_col='C', fmt='usd', input_fill=True,
           note=spec.get('price_source'))
    MS.add('shares', 'Diluted Shares Outstanding (mm)', cells={'C': spec['diluted_shares']}, value_col='C',
           input_fill=True, note=spec.get('shares_source'))
    # rows 9-13: the case selector exactly where every sheet's row 4 expects it (Master!$B$10 / $C$10)
    MS.add(None, 'Operating Case Legend', bold=True)
    MS.add('case', None, cells={'B': 1, 'C': '=OFFSET(C10,$B$10,0)'}, fmt='gen', bold=True)
    for i, c in enumerate(m.cases):
        MS.add(f'case_{i + 1}', None, cells={'B': i + 1, 'C': c}, fmt='gen')
    MS.blank()
    MS.add('hi52', '52-Week High ($)', cells={'C': spec.get('week52_high', spec['share_price'])}, value_col='C', fmt='usd')
    MS.add('lo52', '52-Week Low ($)', cells={'C': spec.get('week52_low', spec['share_price'])}, value_col='C', fmt='usd')
    MS.add('mktcap', 'Equity Value ($mm)', cells={'C': '=C7*C8'}, value_col='C')
    MS.blank()
    MS.add('checks', 'Model Checks (0 = all pass)', value_col='C', bold=True, check=True)

    def master_after(ws):
        ws['B10'].font = Font(name=FONT, size=SIZE, bold=True, color=BLUE)
        ws['B10'].fill = INPUT_FILL
        dv = DataValidation(type='whole', operator='between', formula1='1', formula2=str(len(m.cases)),
                            showErrorMessage=True, error=f'Pick 1 to {len(m.cases)}')
        ws.add_data_validation(dv)
        dv.add('B10')
        for i in range(len(m.cases)):     # legend numbers are labels, not inputs
            ws[f'B{11 + i}'].font = Font(name=FONT, size=SIZE)
        ws['D10'] = '<- type 1, 2 or 3 to switch every driver in the model'
        ws['D10'].font = Font(name=FONT, size=SIZE - 1, italic=True, color='FF595959')

    MS.after = [master_after]
    return MS


def finish_checks(model):
    MS = model.by_name['Master']
    parts = []
    for name, key in model.checks:
        sh = model.by_name[name]
        ref = f'{sh.company.ticker}/{sh.key}' if sh.company else sh.key
        parts.append(f'SUMPRODUCT(ABS({{{ref}:{key}@FA:LF}}))')
    MS.keys['checks'].cells = {'C': '=' + '+'.join(parts)} if parts else {'C': 0}


def _date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return dt.date.fromisoformat(str(v))


# ---------------------------------------------------------------- top level
def load_spec(path):
    with open(path) as f:
        text = f.read()
    if path.endswith('.json'):
        return json.loads(text)
    import yaml
    return yaml.safe_load(text)


def build_model(spec, out):
    """Build the workbook for `spec` (a dict or a path to .yaml/.json). Returns the Model."""
    if isinstance(spec, str):
        spec = load_spec(spec)
    model = Model(spec)
    yrs = spec.get('years', {})
    model.na, model.nf = int(yrs.get('actual', 5)), int(yrs.get('forecast', 5))
    fye = _date(spec['last_fiscal_year_end'])
    model.first_year_end = dt.date(fye.year - model.na + 1, fye.month, fye.day)
    if len(model.cases) != 3:
        raise SpecError('cases: the case selector expects exactly 3 cases (e.g. Street, Bull, Bear)')
    build_front(model, spec)
    co = Company(spec, model)
    model.companies.append(co)
    build_company(model, co, tab='FF1F4E79')
    import model_valuation
    model_valuation.build(model, co, spec)
    if spec.get('target'):
        import model_deals
        tspec = {**spec['target'], 'last_fiscal_year_end': spec['last_fiscal_year_end'], 'years': spec.get('years')}
        tco = Company(tspec, model, role='target')
        model.companies.append(tco)
        build_company(model, tco, tab='FF7F7F7F')
        model_deals.build(model, co, tco, spec)
    finish_checks(model)
    model.write(out)
    return model


def main():
    ap = argparse.ArgumentParser(description=__doc__.split('\n')[0])
    ap.add_argument('spec')
    ap.add_argument('-o', '--out', default=None)
    ap.add_argument('--recalc', action='store_true', help='recalculate with LibreOffice and report formula errors')
    a = ap.parse_args()
    out = a.out or os.path.splitext(os.path.basename(a.spec))[0] + '.xlsx'
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    build_model(a.spec, out)
    print(f'Wrote {out}')
    if a.recalc:
        import recalc
        rc = recalc.recalc(out, out)
        errs = recalc.formula_errors(rc)
        print(f'Recalculated in place: {len(errs)} formula error(s)')
        for e in errs[:30]:
            print('  ', *e)
        sys.exit(1 if errs else 0)


if __name__ == '__main__':
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    main()
