#!/usr/bin/env python3
"""Model checker: flags the mistakes listed in references/models/lessons.md.

Usage: python check_model.py Model.xlsx [--recalc] [--show 10] [--json]

Checks
  COLOR       hard-coded numbers not blue, same-sheet formulas not black, cross-sheet links not green
  HARDCODE    numbers typed inside formulas (=-F22*(0.21)); allowed: 0, 1, 2, 12, 100, 1000
  DATE        year-end dates rolled with +365 instead of EDATE
  CASE        a forecast cell in a case block's live row that does not pick a case (no OFFSET / INDEX / CHOOSE)
  UNUSED      blue inputs no formula reads
  BALANCE     a balance or cash check row that is not zero (needs calculated values: --recalc)
  ERROR       formula errors in calculated values (#REF!, #DIV/0!, ...)
  SPELLING    words in column B labels that are not in the dictionary or the finance word list
It does not replace reading the model.
"""
import argparse
import collections
import json
import os
import re
import sys

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries

BLUE = {'FF0000FF', '000000FF'}
GREEN = {'FF00B050', 'FF008000', '0000B050'}
BLACK = {'FF000000', '00000000'}
ALLOWED_NUMBERS = {0.0, 1.0, 2.0, 12.0, 100.0, 1000.0}
CASE_NAMES = {'base', 'street', 'bull', 'bear', 'management', 'upside', 'downside', 'mgmt', 'consensus', 'base case',
              'bull case', 'bear case', 'street case', 'management case'}
ERRORS = ('#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#N/A', '#NUM!', '#NULL!', 'Err:')

REF = re.compile(r"(?:(?P<sheet>'[^']+'|[A-Za-z_][\w\.]*(?:\s>>)?)!)?(?P<a>\$?[A-Z]{1,3}\$?\d+)(?::(?P<b>\$?[A-Z]{1,3}\$?\d+))?")
STRING = re.compile(r'"[^"]*"')
SHEETREF = re.compile(r"('[^']+'|[A-Za-z_][\w\.]*)!")
CELL = re.compile(r'\$?[A-Z]{1,3}\$?\d+')
NUMBER = re.compile(r'(?<![A-Za-z_\$\d\.])(\d+\.?\d*(?:[eE][+-]?\d+)?|\.\d+)(?![\d\(A-Za-z_])')
OFFSET = re.compile(r'OFFSET\(\s*(\$?[A-Z]{1,3}\$?\d+)', re.I)

FINANCE_WORDS = set('''
ebitda ebit ebt eps capex sbc nwc ppe d&a da sg&a sga r&d rnd cogs dso dio dpo apic aoci nci fcf ufcf lfcf nopat roic wacc
dcf lbo moic irr tv pgr ev evs ltm ntm yoy cagr mm bn bps sofr libor capm beta yrs fy fye cf bs is pp&e amort amortization
accretion accretive dilution dilutive synergies synergy jv sotp precedents comps capitalization refinanced refinance
subtotal sublease leaseback opex non-operating nonoperating noncurrent non-current pre-tax pretax after-tax aftertax
stub repurchases repurchase buyback buybacks payout writedown writedowns impairment impairments deferred accrued
receivable receivables payable payables prepaid inventories goodwill intangibles intangible unlevered levered delevering
sponsor sponsors mezzanine revolver revolving tranche tranches covenant covenants drawdown drawdowns paydown paydowns
microcap midcap largecap ipo m&a vwap fdso ps p/e ev/ebitda ev/revenue diluted undiluted dividends dividend
forma pro paid vs etc excl incl misc lt st avg est approx mgmt ops yr qtr illustrative xlsx yaml json eur usd gbp twd jpy cny hkd ttm hpc iot asp asps qoq ytd wd sweep upside downside
'''.split())


def _font_color(cell):
    c = cell.font.color if cell.font else None
    if c is None:
        return None
    if c.type == 'rgb':
        return str(c.rgb).upper()
    return f'theme{c.theme}'


def _formula(v):
    if isinstance(v, str) and v.startswith('='):
        return v
    t = getattr(v, 'text', None)            # openpyxl ArrayFormula
    if isinstance(t, str):
        return t if t.startswith('=') else '=' + t
    return None


def _strip(f):
    """Formula text with strings, sheet names and cell references removed, so only literals remain."""
    f = STRING.sub('""', f)
    f = SHEETREF.sub('', f)
    f = _drop_int_args(f)
    f = re.sub(r'\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?', 'R', f)
    f = re.sub(r'\$?[A-Z]{1,3}:\$?[A-Z]{1,3}', 'R', f)          # whole columns
    f = re.sub(r'\b[A-Z][A-Z0-9\.]*\(', 'F(', f)                # function names (LOG10, QUARTILE.INC)
    return f


INT_ARG_FUNCS = ('QUARTILE', 'QUARTILE.INC', 'QUARTILE.EXC', 'PERCENTILE', 'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'LARGE',
                 'SMALL', 'YEARFRAC', 'EDATE', 'EOMONTH', 'RANK')


def _drop_int_args(f):
    """Remove a small integer last argument that is part of a function's meaning: QUARTILE(r,3), ROUND(x,1)."""
    out, i = [], 0
    for m in re.finditer(r'\b([A-Z][A-Z\.]*)\(', f):
        if m.group(1).upper() not in INT_ARG_FUNCS or m.start() < i:
            continue
        depth, j, last_comma = 0, m.end(), None
        while j < len(f):
            ch = f[j]
            if ch == '(':
                depth += 1
            elif ch == ')':
                if depth == 0:
                    break
                depth -= 1
            elif ch == ',' and depth == 0:
                last_comma = j
            j += 1
        if last_comma is not None and re.fullmatch(r'\s*-?\d+\s*', f[last_comma + 1:j]):
            out.append(f[i:last_comma])
            i = j
    out.append(f[i:])
    return ''.join(out)


def hardcodes(f):
    return [n for n in NUMBER.findall(_strip(f)) if float(n) not in ALLOWED_NUMBERS]


def _refs(f, here):
    """Yield (sheet, min_col, min_row, max_col, max_row) for every reference in a formula."""
    g = STRING.sub('""', f)
    for m in REF.finditer(g):
        sheet = m.group('sheet')
        sheet = sheet.strip("'") if sheet else here
        a = m.group('a').replace('$', '')
        b = (m.group('b') or m.group('a')).replace('$', '')
        c1, r1, c2, r2 = range_boundaries(f'{a}:{b}')
        yield sheet, min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2)
    for m in OFFSET.finditer(g):                             # case blocks: OFFSET reads the rows under its anchor
        a = m.group(1).replace('$', '')
        c1, r1, _, _ = range_boundaries(f'{a}:{a}')
        yield here, c1, r1, c1, r1 + 10


def load_words():
    for p in ('/usr/share/dict/words', '/usr/share/dict/american-english', '/usr/share/dict/web2'):
        if os.path.exists(p):
            with open(p, errors='ignore') as fh:
                return {w.strip().lower() for w in fh if w.strip()}
    return None


def _known(w, words):
    lw = w.lower().strip("'")
    if lw in FINANCE_WORDS or lw in words:
        return True
    for suf in ('s', 'es', 'ed', 'ing', 'ly', "'s", 'd', 'r'):        # simple plurals and tenses
        if lw.endswith(suf) and lw[:-len(suf)] in words:
            return True
    if lw.endswith('ing') and lw[:-3] + 'e' in words:
        return True
    if lw.endswith('ies') and lw[:-3] + 'y' in words:
        return True
    return False


def _edits1(w):
    letters = 'abcdefghijklmnopqrstuvwxyz'
    splits = [(w[:i], w[i:]) for i in range(len(w) + 1)]
    return ({a + b[1:] for a, b in splits if b} | {a + b[1] + b[0] + b[2:] for a, b in splits if len(b) > 1} |
            {a + c + b[1:] for a, b in splits if b for c in letters} | {a + c + b for a, b in splits for c in letters})


def misspelled(w, words):
    """A word that is not known but is one edit away from a known word: a likely typo, not a name."""
    if _known(w, words):
        return None
    lw = w.lower().strip("'")
    near = sorted((e for e in _edits1(lw) if e in FINANCE_WORDS or (e in words and len(e) > 3)),
                  key=lambda e: (e[0] != lw[0], e not in FINANCE_WORDS, e))
    return near[0] if near else None


def check(path, values_path=None, spelling=True):
    """Check a workbook. values_path: a recalculated copy (for BALANCE and ERROR). Returns {type: [(sheet, cell, msg)]}."""
    wb = openpyxl.load_workbook(path)
    vals = openpyxl.load_workbook(values_path or path, data_only=True)
    issues = collections.defaultdict(list)
    add = lambda kind, ws, cell, msg: issues[kind].append((ws, cell, msg))
    referenced = collections.defaultdict(list)            # sheet -> [(c1, r1, c2, r2)]
    inputs = []
    words = load_words() if spelling else None
    if words is not None:     # company and project names are not typos
        words = set(words)
        for ws in wb.worksheets:
            for ref in ('B2', 'B3') if ws.title == 'Cover' else ('B2',):
                if isinstance(ws[ref].value, str):
                    words.update(w.lower() for w in re.findall(r"[A-Za-z]+", ws[ref].value))

    for ws in wb.worksheets:
        case_live = {}
        labels = {r: ws.cell(r, 2).value for r in range(1, ws.max_row + 1)}
        # case blocks: rows labeled with a case name, the live row is the first row above that is not one
        for r, lab in labels.items():
            if isinstance(lab, str) and lab.strip().lower() in CASE_NAMES:
                up = r - 1
                while up > 0 and isinstance(labels.get(up), str) and labels[up].strip().lower() in CASE_NAMES:
                    up -= 1
                if up > 0:
                    case_live.setdefault(up, set()).add(r)
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if v is None:
                    continue
                f = _formula(v)
                col = _font_color(c)
                if f:
                    for ref in _refs(f, ws.title):
                        referenced[ref[0]].append(ref[1:])
                    cross = bool(SHEETREF.search(STRING.sub('""', f)))
                    if c.row > 6 or c.column > 2:
                        if cross and col not in GREEN and c.fill.fgColor.rgb not in ('FF0B2D5B',):
                            add('COLOR', ws.title, c.coordinate, f'links to another sheet but is not green ({col})')
                        elif not cross and col in BLUE | GREEN:
                            add('COLOR', ws.title, c.coordinate, f'same-sheet formula colored {"blue" if col in BLUE else "green"}')
                    hc = hardcodes(f)
                    if hc:
                        add('HARDCODE', ws.title, c.coordinate, f'{f[:60]} has {", ".join(hc[:3])} typed in')
                    if re.search(r'\+\s*365(?!\d)', f) and 'EDATE' not in f.upper():
                        add('DATE', ws.title, c.coordinate, f'{f[:40]}: roll dates with EDATE(...,12), not +365')
                elif isinstance(v, (int, float)) and not isinstance(v, bool):
                    if c.column <= 2 and col not in BLUE:
                        continue          # numbers in the label column are labels (case legends)
                    if col not in BLUE:
                        add('COLOR', ws.title, c.coordinate, f'typed number {v} is not blue ({col})')
                    else:
                        inputs.append((ws.title, c.column, c.row))
            # case wiring
        for live, case_rows in case_live.items():
            for cc in range(3, ws.max_column + 1):
                has_case = any(isinstance(ws.cell(cr, cc).value, (int, float)) for cr in case_rows)
                if not has_case:
                    continue
                lv = ws.cell(live, cc)
                f = _formula(lv.value)
                if not f or not re.search(r'OFFSET\(|INDEX\(|CHOOSE\(', f, re.I):
                    add('CASE', ws.title, lv.coordinate,
                        f'"{labels.get(live)}" has case inputs below but this cell ignores the case switch ({lv.value!r})')
        if words is not None and ws.title != 'Cover':      # the cover lists team names
            for r, lab in labels.items():
                if not isinstance(lab, str):
                    continue
                for w in re.findall(r"[A-Za-z][A-Za-z']+", lab):
                    if len(w) < 4 or w.isupper() or any(ch.isupper() for ch in w[1:]):
                        continue
                    fix = misspelled(w, words)
                    if fix:
                        add('SPELLING', ws.title, f'B{r}', f'"{w}" (did you mean "{fix}"?) in "{lab[:50]}"')

    # unused inputs
    for sheet, col, row in inputs:
        hit = any(c1 <= col <= c2 and r1 <= row <= r2 for c1, r1, c2, r2 in referenced.get(sheet, []))
        if not hit:
            add('UNUSED', sheet, f'{get_column_letter(col)}{row}', 'blue input that no formula reads')

    # calculated values: errors and checks
    has_values = False
    for ws in vals.worksheets:
        for row in ws.iter_rows():
            lab = row[1].value if len(row) > 1 else None
            is_check = isinstance(lab, str) and re.search(r'\b(balance check|cash check|check)\b', lab, re.I)
            for c in row:
                if isinstance(c.value, str) and c.value.startswith(ERRORS):
                    add('ERROR', ws.title, c.coordinate, c.value)
                if isinstance(c.value, (int, float)) and c.column > 2:
                    has_values = True
                    if is_check and abs(c.value) > 0.05 and c.column > 2:
                        add('BALANCE', ws.title, c.coordinate, f'{lab}: {c.value:,.2f} (must be 0)')
    if not has_values:
        add('NOTE', '', '', 'no calculated values in the file: run with --recalc to check balances and errors')
    return dict(issues)


def main():
    ap = argparse.ArgumentParser(description='Check an Excel model against references/models/lessons.md')
    ap.add_argument('workbook')
    ap.add_argument('--recalc', action='store_true', help='recalculate with LibreOffice first (balance and error checks)')
    ap.add_argument('--show', type=int, default=8, help='examples to print per issue type')
    ap.add_argument('--no-spelling', action='store_true')
    ap.add_argument('--json', action='store_true')
    a = ap.parse_args()
    values = None
    if a.recalc:
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import recalc
        values = recalc.recalc(a.workbook)
    issues = check(a.workbook, values, spelling=not a.no_spelling)
    if a.json:
        print(json.dumps(issues, indent=1))
        return
    total = sum(len(v) for k, v in issues.items() if k != 'NOTE')
    print(f'{a.workbook}: {total} issue(s)')
    for kind in ('ERROR', 'BALANCE', 'CASE', 'HARDCODE', 'DATE', 'COLOR', 'UNUSED', 'SPELLING', 'NOTE'):
        items = issues.get(kind, [])
        if not items:
            continue
        by_sheet = collections.Counter(s for s, _, _ in items)
        print(f'\n[{kind}] {len(items)}  ({", ".join(f"{s}: {n}" for s, n in by_sheet.most_common(5))})')
        for s, cell, msg in items[:a.show]:
            print(f'  {s}!{cell}: {msg}' if s else f'  {msg}')
    sys.exit(1 if any(issues.get(k) for k in ('ERROR', 'BALANCE', 'CASE', 'HARDCODE')) else 0)


if __name__ == '__main__':
    main()
