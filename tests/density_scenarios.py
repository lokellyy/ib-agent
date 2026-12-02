#!/usr/bin/env python3
"""Density regression deck: the main slide-patterns.md recipes, built with the builder in SCRIPTS_DIR.

TEST FIXTURE: numbers are illustrative (shaped like the Crocs deck), not research. Used only to
compare layouts between builder versions.

Usage: python density_scenarios.py <scripts_dir> <template.pptx> <profile.json> <out.pptx>
"""
import sys, os
scripts, template, profile, out = sys.argv[1:5]
sys.path.insert(0, scripts)
import ib_build as sibc_build
# Liberation Sans has Arial's metrics; on a machine without it, measure with Arial itself
for bold, paths in {False: ['/System/Library/Fonts/Supplemental/Arial.ttf', 'C:/Windows/Fonts/arial.ttf'],
                    True: ['/System/Library/Fonts/Supplemental/Arial Bold.ttf', 'C:/Windows/Fonts/arialbd.ttf']}.items():
    if not os.path.exists(sibc_build._FONT_FILES[('sans', bold)]):
        p_ = next((q for q in paths if os.path.exists(q)), None)
        if p_: sibc_build._FONT_FILES[('sans', bold)] = p_
sibc_build._font_cache.clear()

d = sibc_build.Deck(template, profile)
yrs = ['2021A', '2022A', '2023A', '2024A', '2025A', '2026E', '2027E']
src = ['Company Filings', 'Capital IQ']

# 1. company overview (slide-patterns section 1)
s = d.content_slide('ACME Company Overview', 'Acme Corp. (NYSE: ACME) is a leading footwear brand based in Denver, CO with a portfolio of brands across casual footwear', sources=src, notes='Test fixture.')
(x1, w1), (x2, w2) = d.cols(2)
d.stack(s, x1, w1, [
    dict(header='Company Snapshot', bullets=['One of the **largest casual footwear brands** in the U.S., best known for its **clogs**',
                                             'Owner of **Acme, Trailhead and Charmz** brands', '**2,600 mono-branded stores** and kiosks worldwide',
                                             'Large **share buyback** program supported by strong free cash flow']),
    dict(header='Key Financials', boxes=['AV: $6.4bn', 'LTM AV/EBITDA: 5.7x', 'Debt/Equity: 1.25x', 'Unlevered FCF: $499mm'], per_row=2),
    dict(header='Revenue by Region ($bn)', draw=lambda sl, x, y, w, h: d.chart_with_callouts(sl, x, y, w, h,
         dict(kind='doughnut', categories=['U.S.', 'China', 'Europe', 'Japan', 'Other'], series={'Share': [0.60, 0.10, 0.10, 0.07, 0.13]},
              name='Revenue by Region', center_text='2025 Revenue:\n**$4.0bn**'),
         ['U.S. brings in **over half** of revenue', 'China is the **fastest-growing** region'], split=0.58), min_h=1.9, flex=1)])
d.stack(s, x2, w2, [
    dict(header='Revenue ($bn) and EBITDA Margin', chart=dict(kind='bar', categories=yrs, series={'Revenue': [2.3, 3.6, 4.0, 4.1, 4.0, 4.1, 4.3],
         'EBITDA Margin': [0.31, 0.25, 0.28, 0.27, 0.24, 0.25, 0.26]}, name='Revenue and Margin', number_format='0.0', line_series=['EBITDA Margin'])),
    dict(header='Jane Doe, CEO', bullets=['Over **25 years** in the footwear industry', 'At Acme for **over 12 years**',
                                          'Led a turnaround that **tripled revenue**', 'Owns **1.9%** of Acme shares']),
    dict(header='Acquisitions Timeline', timeline=[('2006', 'Acquires **Charmz**'), ('2007', 'Buys **Ocean Co.**'), ('2022', 'Buys **Trailhead** for $2.5bn')])])

# 2. executive summary (section 4)
s = d.content_slide('Executive Summary', 'We recommend Acme acquire Trailhead in a 60% debt, 25% equity and 15% cash transaction at a 30% premium to create a global leader', sources=src, notes='Test fixture.')
d.summary_rows(s, [
    ('Company Overview', ['Acme is a **$4.0bn casual footwear company** with two brands sold in more than 85 countries through wholesale and DTC channels',
                          'Revenue grew at a **15% CAGR** from 2021 to 2025, but the Trailhead brand declined 13% in 2025 and took a $737mm impairment',
                          'Strong **free cash flow of $659mm** funded $582mm of buybacks and continued debt paydown in 2025']),
    ('Industry Overview', ['Casual footwear is **cyclical and trend-driven**; brands that fail to diversify lose share quickly',
                           'Consumers are **fragmenting across brands**, rewarding portfolios that cover performance, lifestyle and work',
                           'International markets are growing faster than the U.S., led by **Asia-Pacific at a 9% CAGR**']),
    ('Valuation', ['Blended DCF and comparable companies imply a share price of **$22.0**, a 30% premium to the current price',
                   'Acme trades at **5.7x LTM AV/EBITDA**, below the peer median of 9.4x despite higher margins',
                   'Street and management cases differ mainly on **Trailhead recovery**, 2 points of annual growth']),
    ('Recommendation', ['Acquire **Trailhead** in a 60% debt, 25% equity and 15% cash transaction to diversify the portfolio',
                        'Keep leverage **under 3.0x** and restore buybacks by 2028 from combined free cash flow',
                        'Realize **$120mm of cost synergies** by 2028 through shared sourcing and distribution'])])

# 3. financial health (section 3)
s = d.content_slide('ACME Financial Health', 'Acme has a structured approach to debt and a growing ability to generate free cash flow to fund buybacks', sources=src, notes='Test fixture.')
(x1, w1), (x2, w2) = d.cols(2)
d.stack(s, x1, w1, [
    dict(header='Capital Structure ($bn)', draw=lambda sl, x, y, w, h: d.waterfall(sl, [('Market Cap', 4.0), ('Total Debt', 1.6), ('Cash', -0.1), ('Aggregate Value', 5.5)], x, y, w, h), min_h=1.6),
    dict(header='Leverage Ratio (x)', chart=dict(kind='line', categories=yrs[:5], series={'Debt / EBITDA': [1.1, 2.7, 1.6, 1.3, 1.4]}, name='Leverage', number_format='0.0'))])
d.stack(s, x2, w2, [
    dict(header='Share Buyback History ($bn)', chart=dict(kind='bar', categories=yrs, series={'Buybacks': [1.0, 0.0, 0.1, 0.6, 0.6, 0.7, 0.8]}, name='Buybacks', number_format='0.0')),
    dict(takeaway='Acme has been buying back shares using **high free cash flow** to capitalize on undervaluation'),
    dict(header='Long-Term Solvency', table=dict(header=['Metric', 'Value'], rows=[['Total Debt / EBITDA', '1.4x'], ['EBIT / Interest', '10.1x'], ['Total Debt / Capital', '0.56x']], col_widths=[3, 1]), flex=0)])

# 4. football field (section 7)
s = d.content_slide('Football Field', 'Blending intrinsic and relative valuation methods implies a share price of $21.22, 30% above the current price', sources=src, notes='Test fixture.')
rows = [dict(method='Comparable Companies', case='Street', low=17.4, high=22.2, note='AV/EBITDA 9.4x-11.6x'),
        dict(method='Comparable Companies', case='Management', low=17.9, high=24.0, note='AV/EBITDA 9.4x-11.6x'),
        dict(method='DCF (Exit Multiple)', case='Street', low=19.0, high=25.1, note='WACC 10.9%-12.9%'),
        dict(method='DCF (Exit Multiple)', case='Management', low=20.2, high=27.0, note='WACC 10.9%-12.9%'),
        dict(method='Precedent Transactions', low=15.8, high=23.3, note='AV/EBITDA 8.5x-12.5x'),
        dict(method='52 Week High/Low', low=9.6, high=32.8, note='4/10/2025 to 4/10/2026')]
d.football_field(s, rows, d.left, d.top - 0.12, d.width, d.bottom - d.top + 0.12, current=16.32, target=21.22)
d.save(out)
print('wrote', out)
