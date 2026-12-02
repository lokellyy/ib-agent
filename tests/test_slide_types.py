"""Every slide type builds into the generic template, saves, reopens and passes the house-style checker.
Numbers are illustrative test data, not research."""
import datetime as dt
import json
import os
import subprocess
import sys

import pytest
from pptx import Presentation

from conftest import GENERIC, ROOT, SCRIPTS

import check_deck  # noqa: E402

SRC = ['Company Filings', 'FactSet']
YEARS = ['2023A', '2024A', '2025A', '2026E', '2027E', '2028E']


def _save_and_check(d, tmp_path, name='deck.pptx', allow=()):
    out = tmp_path / name
    d.save(str(out), chartbook=str(tmp_path / 'charts.xlsx'))
    prs = Presentation(str(out))
    assert len(prs.slides) >= 1
    issues = check_deck.check(str(out), GENERIC[1])
    bad = {n: [i for i in v if i[0] not in allow] for n, v in issues.items()}
    bad = {n: v for n, v in bad.items() if v}
    assert not bad, bad
    return prs


def _slide(d, title='ACME Test Slide'):
    return d.content_slide(title, 'ACME has grown revenue every year since 2020 and now earns most of its profit from '
                                  'recurring aftermarket services', sources=SRC, notes='Test slide.')


def _charts(slide):
    found = []
    for sh in slide.shapes:
        if getattr(sh, 'has_chart', False) and sh.has_chart:
            found.append(sh.chart)
        if sh.shape_type == 6:
            found += [g.chart for g in sh.shapes if getattr(g, 'has_chart', False) and g.has_chart]
    return found


def test_generic_template_and_profile_agree():
    prof = json.load(open(GENERIC[1]))
    prs = Presentation(GENERIC[0])
    names = {f'{i}:{l.name}' for i, m in enumerate(prs.slide_masters) for l in m.slide_layouts}
    assert prof['layouts']['content'] in names and prof['layouts']['divider'] in names
    assert prs.slide_width / 914400 == prof['slide_w']


def test_template_script_rebuilds_same_layouts(tmp_path):
    out = tmp_path / 't.pptx'
    subprocess.run([sys.executable, os.path.join(SCRIPTS, 'make_generic_template.py'), str(out)], check=True,
                   capture_output=True)
    a = [l.name for l in Presentation(str(out)).slide_layouts]
    b = [l.name for l in Presentation(GENERIC[0]).slide_layouts]
    assert a == b


def test_company_overview(deck, tmp_path):
    s = deck.content_slide('ACME Company Overview', 'ACME Corp. (NYSE: ACME) is a leading maker of industrial '
                           'widgets with a growing aftermarket services business', sources=SRC, notes='Overview.')
    (x1, w1), (x2, w2) = deck.cols(2)
    deck.stack(s, x1, w1, [
        dict(header='Company Snapshot', bullets=['Founded in **1952** in **Chicago, IL**',
                                                 '**$4.2bn** revenue in 2025, **62%** from the U.S.',
                                                 'Serves **12,000 customers** in 40 countries']),
        dict(header='Revenue ($bn)', chart=dict(kind='bar', categories=YEARS,
                                                series={'Revenue': [3.6, 3.9, 4.2, 4.5, 4.8, 5.1]},
                                                name='Revenue', number_format='0.0'))])
    deck.stack(s, x2, w2, [
        dict(header='Revenue by Segment', chart=dict(kind='doughnut', categories=['Widgets', 'Services', 'Other'],
                                                     series={'Share': [0.55, 0.35, 0.10]}, name='Mix',
                                                     number_format='0%')),
        dict(header='Key Financials', metrics=[('Market Cap', '$12.4bn'), ('EV', '$14.0bn'),
                                               ('EV / EBITDA', '11.2x'), ('P / E', '18.5x')]),
        dict(header='History', timeline=[('1952', 'Founded'), ('1998', '**IPO** on NYSE'),
                                         ('2019', 'Buys **ServiceCo**')])])
    prs = _save_and_check(deck, tmp_path)
    assert len(_charts(prs.slides[0])) == 2


def test_divider_and_bullets_spacing(deck, tmp_path):
    deck.divider('I. Situation Overview')
    s = _slide(deck)
    tb = deck.bullets(s, ['one', 'two'], deck.left, deck.top, 4, 1)
    assert tb.text_frame.paragraphs[0].space_after.pt == 4      # generic profile: 4pt after bullets
    _save_and_check(deck, tmp_path)


def test_combo_chart_with_margin_line(deck, tmp_path):
    s = _slide(deck, 'ACME Financial Performance')
    deck.chart(s, 'bar', YEARS, {'Revenue': [3600, 3900, 4200, 4500, 4800, 5100],
                                 'EBITDA Margin': [0.18, 0.19, 0.20, 0.21, 0.21, 0.22]},
               deck.left, deck.top + 0.3, deck.width, 4.5, name='Revenue and Margin', number_format='$#,##0',
               line_series=['EBITDA Margin'])
    _save_and_check(deck, tmp_path)


def test_street_vs_management_pair(deck, tmp_path):
    s = _slide(deck, 'ACME Operating Cases')
    deck.chart(s, 'bar', YEARS, {'Street': [3.6, 3.9, 4.2, 4.4, 4.6, 4.8], 'Management': [3.6, 3.9, 4.2, 4.6, 5.0, 5.4]},
               deck.left, deck.top + 0.3, deck.width, 4.5, name='Cases', number_format='0.0',
               cagr={'Street': '5.0% CAGR', 'Management': '8.7% CAGR'}, divider_after=2)
    _save_and_check(deck, tmp_path)


def test_football_field(deck, tmp_path):
    s = _slide(deck, 'Football Field')
    rows = [dict(method='52-Week Range', low=38.0, high=55.0),
            dict(method='Trading Comps', case='Street', low=42.0, high=58.0, note='EV / NTM EBITDA 9.0x-11.0x'),
            dict(method='Trading Comps', case='Management', low=46.0, high=63.0, note='EV / NTM EBITDA 9.0x-11.0x'),
            dict(method='Precedents', low=50.0, high=66.0, note='EV / LTM EBITDA 10.5x-13.0x'),
            dict(method='DCF', low=47.0, high=64.0, note='WACC 8.5%-9.5%, PGR 2.0%-3.0%')]
    deck.football_field(s, rows, deck.left, deck.top, deck.width, deck.bottom - deck.top, current=48.5, target=57.0)
    _save_and_check(deck, tmp_path)


def test_stock_chart(deck, tmp_path):
    s = _slide(deck, 'ACME Share Price Performance')
    start = dt.date(2023, 1, 2)
    dates = [start + dt.timedelta(days=i) for i in range(0, 1000, 3)]
    prices = [40 + 10 * ((i % 120) / 120) + i * 0.01 for i in range(len(dates))]
    deck.stock_chart(s, dates, prices, deck.left, deck.top, deck.width, deck.bottom - deck.top,
                     events=[(dates[40], 'ACME raises **2023 guidance**', 'above'),
                             (dates[200], 'Closes **ServiceCo** deal', 'below')],
                     stats=[('Current Price', '$48.50'), ('52 Week High', '$55.00'), ('52 Week Low', '$38.00')])
    _save_and_check(deck, tmp_path)


def test_waterfall_and_table(deck, tmp_path):
    s = _slide(deck, 'Equity Value to Enterprise Value')
    (x1, w1), (x2, w2) = deck.cols(2)
    deck.waterfall(s, [('Equity Value', 12.4), ('+ Debt', 2.6), ('- Cash', -1.0), ('Enterprise Value', 14.0)],
                   x1, deck.top + 0.3, w1, 3.5, name='EV Bridge')
    deck.table(s, ['Metric', '2025A', '2026E'], [['Revenue', '$4,200', '$4,500'], ['EBITDA', '$840', '$945']],
               x2, deck.top + 0.3, w2)
    _save_and_check(deck, tmp_path)


def test_executive_summary(deck, tmp_path):
    s = _slide(deck, 'Executive Summary')
    deck.summary_rows(s, [('Situation', ['ACME trades at **11.2x EBITDA**, below peers at 12.5x']),
                          ('Valuation', ['DCF implies **$57 per share**, 18% above today']),
                          ('Recommendation', ['**Buy**: services mix shift is not priced in'])])
    _save_and_check(deck, tmp_path)


def test_chart_with_callouts_and_stats(deck, tmp_path):
    s = _slide(deck, 'ACME Market Position')
    (x1, w1), (x2, w2) = deck.cols(2)
    deck.chart_with_callouts(s, x1, deck.top, w1, 3.0, dict(kind='pie', categories=['ACME', 'Peer A', 'Other'],
                                                             series={'Share': [0.3, 0.25, 0.45]}, name='Share',
                                                             number_format='0%'),
                             ['ACME holds **30% share**', 'Top two players hold **55%**'])
    deck.stat_row(s, [('$14.0bn', 'enterprise value'), ('11.2x', 'EV / EBITDA')], x2, deck.top, w2)
    _save_and_check(deck, tmp_path)


@pytest.mark.parametrize('style', ['line', 'arrow', 'arrow_callouts', 'milestones'])
def test_timeline_styles(deck, tmp_path, style):
    s = _slide(deck, 'ACME History')
    ev = [dict(date=str(2000 + 5 * i), title=f'Step {i}', text='Something that matters to the story') for i in range(5)]
    deck.stack(s, deck.left, deck.width, [dict(header='Timeline', timeline=ev, style=style, flex=1)])
    _save_and_check(deck, tmp_path)


def test_two_line_takeaway_moves_content_down(deck):
    deck.content_slide('Test', 'A takeaway')
    one = deck.cur_top
    deck.content_slide('Test', ' '.join(['A much longer takeaway that keeps going'] * 6))
    assert deck.cur_top > one


def test_checker_flags_problems(deck, tmp_path):
    s = deck.content_slide('Bad Slide', 'A takeaway that is long enough to be a real one for the checker to accept here',
                           sources=SRC)
    deck.bullets(s, ['Revenue fell -5% in XX.'], deck.left, deck.top, 4, 1)
    out = tmp_path / 'bad.pptx'
    deck.save(str(out))
    kinds = {k for v in check_deck.check(str(out), GENERIC[1]).values() for k, _ in v}
    assert kinds   # missing notes, placeholder XX, minus sign and the trailing period are all flagged


def test_sibc_shim_still_imports():
    import ib_build
    import sibc_build
    assert sibc_build is ib_build and sibc_build.Deck is ib_build.Deck
