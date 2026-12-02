"""Model checker: clean on generated models, finds the known mistakes in the real SIBC examples."""
import os

import openpyxl
import pytest

from conftest import ROOT

import check_model
import model_build
import recalc

EX = os.path.join(ROOT, 'models', 'examples')


@pytest.mark.parametrize('formula, found', [
    ('=ROUND(A1-B1,1)', []), ('=A1*0.21', ['0.21']), ('=QUARTILE(A1:A5,3)', []), ("='My Sheet'!A1*2", []),
    ('=ROUND(SUM(H36:L36)-$C$39,4)', []), ('=C45-0.005', ['0.005']), ('=IF(A1>0,"Q3 2025",0)', []),
    ('=EDATE(G6,12)', []), ('=H36/365*H$30', ['365']), ('=LOG10(A1)', [])])
def test_hardcode_detection(formula, found):
    assert check_model.hardcodes(formula) == found


def test_generated_model_is_clean(tmp_path):
    out = tmp_path / 'm.xlsx'
    model_build.build_model(os.path.join(ROOT, 'models', 'specs', 'acme_widg_merger.yaml'), str(out))
    values = recalc.recalc(str(out)) if recalc.soffice() else None
    issues = check_model.check(str(out), values)
    issues.pop('NOTE', None)
    assert issues == {}


def test_finds_known_mistakes_in_examples():
    croc = check_model.check(os.path.join(EX, 'Project_Crocadialed.xlsx'))
    assert any('0.21' in msg for _, _, msg in croc['HARDCODE'])                   # =-F22*(0.21) in the paydown
    assert any('Syndergies' in msg for _, _, msg in croc['SPELLING'])
    assert any(s.strip() == 'CROX_LBO' for s, _, _ in croc['DATE'])                 # =G30+365
    tsmc = check_model.check(os.path.join(EX, 'TSMC_vFF.xlsx'))
    assert any('"Lont"' in msg for _, _, msg in tsmc['SPELLING'])
    assert any(s == 'TSM_PPE' for s, _, _ in tsmc['HARDCODE'])                     # -0.0638 typed as a formula


def test_flags_a_live_row_that_ignores_the_case(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws['B10'], ws['H10'] = '% Margin', 0.3                 # typed: ignores the switch
    ws['I10'] = '=OFFSET(I10,$D$4,0)'
    for r, name in ((11, 'Street'), (12, 'Bull'), (13, 'Bear')):
        ws[f'B{r}'] = name
        for c in 'HI':
            ws[f'{c}{r}'] = 0.3
            ws[f'{c}{r}'].font = openpyxl.styles.Font(color='FF0000FF')
    p = tmp_path / 'c.xlsx'
    wb.save(p)
    cells = [c for _, c, _ in check_model.check(str(p))['CASE']]
    assert cells == ['H10']
