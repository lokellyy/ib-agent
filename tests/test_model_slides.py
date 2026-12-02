"""Slides built from a model show the model's own numbers and pass the house-style checker.
Uses the committed example models in models/generated/ (they carry calculated values)."""
import os

import pytest
from pptx import Presentation

from conftest import GENERIC, ROOT

import check_deck
import ib_build
import model_slides as ms
from ib_build import fmt_value

GEN = os.path.join(ROOT, 'models', 'generated')


@pytest.fixture(scope='module')
def models():
    return ms.ModelData(os.path.join(GEN, 'ACME_Model.xlsx')), ms.ModelData(os.path.join(GEN, 'ACME_WIDG_Merger.xlsx'))


def _text(slide):
    out = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            out.append(sh.text_frame.text)
        if sh.has_table:
            out += [c.text for r in sh.table.rows for c in r.cells]
        if sh.shape_type == 6:
            out += [g.text_frame.text for g in sh.shapes if g.has_text_frame]
    return ' | '.join(out)


def test_model_data_reads_by_label(models):
    m, _ = models
    assert m.ticker == 'ACME' and m.case == 'Street'
    assert m.years('IS') == ['2021A', '2022A', '2023A', '2024A', '2025A', '2026E', '2027E', '2028E', '2029E', '2030E']
    assert len(m.row('DCF', 'Unlevered Free Cash Flow', forecast_only=True, after='(+/-) Change in Net Working Capital')) == 5


def test_every_model_slide_builds_and_passes_the_checker(models, tmp_path):
    m, mm = models
    d = ib_build.Deck(*GENERIC)
    slides = [ms.football_field_slide(d, m), ms.dcf_slide(d, m), ms.sensitivity_slide(d, m), ms.comps_slide(d, m),
              ms.accretion_slide(d, mm)]
    out = tmp_path / 'v.pptx'
    d.save(str(out))
    assert len(Presentation(str(out)).slides) == 5
    assert check_deck.check(str(out), GENERIC[1]) == {}
    # numbers on the slides are the model's numbers
    assert fmt_value(m.value('DCF', 'Blended Implied Share Price ($)'), '$#,##0.00') in _text(slides[1])
    ufcf = m.row('DCF', 'Unlevered Free Cash Flow', forecast_only=True, after='(+/-) Change in Net Working Capital')
    assert all(fmt_value(v, '#,##0.0') in _text(slides[1]) for v in ufcf)
    med = m.value('Comps', 'EV / EBITDA NTM', 'E')
    assert fmt_value(med, '0.0x') in _text(slides[3])
    acc = mm.row('Merger', 'Accretion / (Dilution) (%)', forecast_only=True)
    assert all(fmt_value(v, '0.0%') in _text(slides[4]) for v in acc)
    hi = max(r for r in mm.row('Merger', 'Pro Forma Debt / EBITDA', forecast_only=True))
    assert fmt_value(hi, '0.0x') in _text(slides[4])


def test_v12_model_slides(models, tmp_path):
    m, mm = models
    d = ib_build.Deck(*GENERIC)
    sl = [ms.precedents_slide(d, m), ms.sotp_slide(d, m), ms.sources_uses_slide(d, mm)]
    out = tmp_path / 'n.pptx'
    d.save(str(out))
    assert check_deck.check(str(out), GENERIC[1]) == {}
    assert fmt_value(m.value('Precedents', 'Median', 'I'), '0.0x') in _text(sl[0])
    assert fmt_value(m.value('SOTP', 'Implied Share Price: Low / Mid / High ($)', 'D'), '$#,##0.00') in _text(sl[1])
    assert fmt_value(mm.value('Merger', 'Total Sources'), '#,##0.0') in _text(sl[2])
