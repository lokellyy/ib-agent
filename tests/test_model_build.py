"""Model builder: the example spec builds, recalculates in LibreOffice with zero errors, and every check passes."""
import os

import openpyxl
import pytest

from conftest import ROOT

import model_build
import recalc

SPEC = os.path.join(ROOT, 'models', 'specs', 'acme.yaml')
need_lo = pytest.mark.skipif(recalc.soffice() is None, reason='LibreOffice not installed')


def _row(ws, label):
    for r in ws.iter_rows():
        if r[1].value == label:
            return r
    raise KeyError(label)


@pytest.fixture(scope='module')
def built(tmp_path_factory):
    out = tmp_path_factory.mktemp('model') / 'ACME.xlsx'
    model_build.build_model(SPEC, str(out))
    return out


@pytest.fixture(scope='module')
def values(built):
    if recalc.soffice() is None:
        pytest.skip('LibreOffice not installed')
    out = recalc.recalc(str(built), str(built.with_name('ACME_recalc.xlsx')))
    return out


def test_tab_order_follows_architecture(built):
    names = openpyxl.load_workbook(built).sheetnames
    want = ['Cover', 'Master', 'ACME_Statements >>', 'ACME_IS', 'ACME_BS', 'ACME_CF', 'ACME_M&D >>',
            'ACME_Assumptions', 'ACME_Revenue', 'ACME_NWC', 'ACME_PPE', 'ACME_Equity', 'ACME_Debt', 'Valuation >>']
    assert names[:len(want)] == want
    assert {'ACME_WACC', 'ACME_DCF', 'ACME_Comps', 'ACME_Precedents', 'ACME_FF'} <= set(names)


def test_color_code(built):
    wb = openpyxl.load_workbook(built)
    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=7):
            for c in row:
                v = c.value
                color = c.font.color.rgb if c.font and c.font.color is not None else None
                if isinstance(v, str) and v.startswith('='):
                    want = model_build.GREEN if '!' in v else model_build.BLACK
                    assert color == want, f'{ws.title}!{c.coordinate} {v} is {color}'
                elif isinstance(v, (int, float)) and not isinstance(v, bool) and c.column > 2:
                    if ws.title == 'Master' and c.coordinate in ('B11', 'B12', 'B13'):
                        continue      # case legend numbers are labels
                    assert color == model_build.BLUE, f'{ws.title}!{c.coordinate} input {v} is {color}'


def test_forecast_drivers_are_case_wired(built):
    ws = openpyxl.load_workbook(built)['ACME_Assumptions']
    r = _row(ws, 'Effective Tax Rate')
    assert all(str(c.value).startswith('=OFFSET(') for c in r[7:12])


@need_lo
def test_zero_formula_errors_and_checks_pass(values):
    assert recalc.formula_errors(values) == []
    wb = openpyxl.load_workbook(values, data_only=True)
    assert wb['Master']['C19'].value == 0
    bal = _row(wb['ACME_BS'], 'Balance Check')
    assert all(c.value == 0 for c in bal[2:12])


@need_lo
def test_sensitivity_center_matches_base(values):
    ws = openpyxl.load_workbook(values, data_only=True)['ACME_DCF']
    px = _row(ws, 'Implied Share Price ($)')
    labels = [r[1].value for r in ws.iter_rows()]
    sg_title = labels.index('Implied Share Price: WACC (down) vs. Perpetual Growth Rate (across)')
    center = list(ws.iter_rows())[sg_title + 4][5].value     # header row, then 3rd WACC row, middle column
    assert abs(center - px[2].value) < 1e-6
    sx_title = [i for i, l in enumerate(labels) if l and l.startswith('Implied Share Price: WACC (down) vs. Exit')][0]
    center = list(ws.iter_rows())[sx_title + 4][5].value
    assert abs(center - px[3].value) < 1e-6


@need_lo
def test_case_switch_moves_the_model(built, tmp_path):
    wb = openpyxl.load_workbook(built)
    wb['Master']['B10'] = 2                     # Bull
    p = tmp_path / 'bull.xlsx'
    wb.save(p)
    bull = openpyxl.load_workbook(recalc.recalc(str(p)), data_only=True)
    base = openpyxl.load_workbook(recalc.recalc(str(built)), data_only=True)
    rb = _row(bull['ACME_IS'], 'Total Revenue')[11].value
    rs = _row(base['ACME_IS'], 'Total Revenue')[11].value
    assert bull['Master']['C10'].value == 'Bull' and rb > rs
    assert bull['Master']['C19'].value == 0


def test_spec_errors_are_clear(tmp_path):
    spec = model_build.load_spec(SPEC)
    spec['segments'][0]['revenue'][2] += 50          # segments no longer add up to reported revenue
    with pytest.raises(model_build.SpecError, match='revenue'):
        model_build.build_model(spec, str(tmp_path / 'x.xlsx'))


MERGER = os.path.join(ROOT, 'models', 'specs', 'acme_widg_merger.yaml')


@pytest.fixture(scope='module')
def merger_values(tmp_path_factory):
    if recalc.soffice() is None:
        pytest.skip('LibreOffice not installed')
    out = tmp_path_factory.mktemp('merger') / 'M.xlsx'
    model_build.build_model(MERGER, str(out))
    return recalc.recalc(str(out), str(out.with_name('M_recalc.xlsx')))


def test_merger_has_deal_sheets(tmp_path):
    out = tmp_path / 'm.xlsx'
    model_build.build_model(MERGER, str(out))
    names = openpyxl.load_workbook(out).sheetnames
    assert {'WIDG_IS', 'WIDG_BS', 'Merger >>', 'WIDG_Synergies', 'WIDG_Merger'} <= set(names)


@need_lo
def test_merger_recalculates_clean(merger_values):
    assert recalc.formula_errors(merger_values) == []
    wb = openpyxl.load_workbook(merger_values, data_only=True)
    assert wb['Master']['C19'].value == 0
    ws = wb['WIDG_Merger']
    src, use = _row(ws, 'Total Sources')[2].value, _row(ws, 'Total Uses')[2].value
    assert abs(src - use) < 0.05
    own = _row(ws, 'ACME Shareholders')[2].value + _row(ws, 'WIDG Shareholders')[2].value
    assert abs(own - 1) < 1e-9
    acc = _row(ws, 'Accretion / (Dilution) (%)')
    pf, sa = _row(ws, 'Pro Forma EPS ($)'), _row(ws, 'ACME Standalone EPS ($)')
    assert abs(acc[7].value - (pf[7].value / sa[7].value - 1)) < 1e-9


@need_lo
def test_lbo_price_at_target_irr_gives_that_irr(values):
    ws = openpyxl.load_workbook(values, data_only=True)['ACME_LBO']
    v = lambda label: _row(ws, label)[2].value
    px = v('Implied Offer Price at low target IRR ($)')
    shares, fee = v('Diluted Shares Outstanding (mm)'), v('Transaction Fees (% of EV)')
    eqp = px * shares
    sponsor = (eqp + v('(+) Existing Debt Refinanced') + fee * (eqp + v('(+) Existing Debt Refinanced') - v('(-) Existing Cash'))
               - v('Total New Debt') - v('Existing Cash Used'))
    irr = (v('Sponsor Exit Equity') / sponsor) ** (1 / v('Holding Period (years)')) - 1
    assert abs(irr - v('Target IRR (low)')) < 1e-9
    assert abs(v('Sources less Uses')) < 1e-9
