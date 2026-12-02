#!/usr/bin/env python3
"""House-style checker. Flags the small slips that make a deck look "almost right".

Usage: python check_deck.py deck.pptx [--profile profile.json] [--skip 1,2]

Checks: fonts off the template, off-scale font sizes, missing or singular "Sources:",
missing takeaway, header date tags that disagree, shapes outside the margins,
chart gridlines / chart titles / single-series legends / y-axis rule / years without A or E,
charts linked to someone's local Excel file, leftover placeholder text, bullets ending in a
period, negative numbers written with a minus sign, and missing speaker notes (if required).
It does not replace looking at the rendered slides.
"""
import re, sys, json, argparse, collections
from pptx import Presentation
from lxml import etree

E = 914400
YEAR = re.compile(r'^(19|20)\d\d$')
PLACEHOLDER_JUNK = re.compile(r'\[(title|takeaway|insert|company name|presentation title|section title)[^\]]*\]|click to (add|edit)|lorem|ipsum|\bTBD\b|\bXX+\b', re.I)
DATE_TAG = re.compile(r'^(spring|fall|summer|winter) 20\d\d$', re.I)


def xml(el):
    return etree.tostring(el, encoding=str)


def check(deck, profile=None, skip=()):
    """Check a deck. Returns {slide number: [(type, message), ...]}."""
    prs = Presentation(deck)
    W, H = prs.slide_width / E, prs.slide_height / E
    prof = (json.load(open(profile)) if isinstance(profile, str) else profile) or {}
    skip = set(skip)

    # Allowed fonts: the profile font plus any font the template itself uses on masters/layouts.
    allowed = set()
    if prof.get('font'): allowed.add(prof['font'])
    allowed.update(prof.get('allowed_fonts', []))
    for m in prs.slide_masters:
        for owner in [m] + list(m.slide_layouts):
            allowed.update(re.findall(r'<a:latin typeface="([^"+][^"]*)"', xml(owner._element)))
    if not prof.get('font'):
        c = collections.Counter()
        for s in prs.slides: c.update(re.findall(r'<a:latin typeface="([^"+][^"]*)"', xml(s._element)))
        if c: allowed.add(c.most_common(1)[0][0])
    sizes = prof.get('sizes', {'title': 22, 'takeaway': 12, 'header': 12, 'body': 10, 'small': 8, 'source': 8, 'chart': 9})
    ok_sizes = set(float(v) for v in sizes.values()) | {7.0, 8.0, 9.0, 10.0}
    for m in prs.slide_masters:  # sizes the template's own layouts use (dividers, title slide) are fine too
        for l in m.slide_layouts:
            ok_sizes.update(int(z) / 100 for z in re.findall(r'<a:defRPr[^>]*\ssz="(\d+)"', xml(l._element)))
    big = max(sizes.values())
    margins = prof.get('margins', {'left': 0.25, 'right': 0.25})
    chart_rules = prof.get('chart', {})
    roles = prof.get('layouts', {}).get('roles', {})
    content_layout = prof.get('layouts', {}).get('content', '')

    issues = collections.defaultdict(list)
    tags = {}

    for n, s in enumerate(prs.slides, 1):
        if n in skip: continue
        add = lambda sev, msg: issues[n].append((sev, msg))
        sx = xml(s._element)
        texts = [(sh, sh.text_frame.text.strip()) for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
        alltext = ' '.join(t for _, t in texts)
        has_chart = any(sh.has_chart for sh in s.shapes)
        has_table = any(sh.has_table for sh in s.shapes)
        is_content = has_chart or has_table or len(texts) >= 5

        # fonts
        bad = collections.Counter(f for f in re.findall(r'<a:latin typeface="([^"+][^"]*)"', sx) if f not in allowed)
        for f, k in bad.items():
            add('FONT', f'"{f}" used {k}x; template font is {sorted(allowed)}')
        # sizes
        odd = collections.Counter()
        for z, txt in re.findall(r'<a:r>\s*<a:rPr[^>]*\ssz="(\d+)"[^>]*?(?:/>|>.*?</a:rPr>)\s*<a:t>([^<]*)</a:t>', sx, re.S):
            if not txt.strip(): continue  # spacer runs don't count
            v = int(z) / 100
            if v < 6: odd[f'{v:g}pt (too small to read)'] += 1
            elif v not in ok_sizes and v < big: odd[f'{v:g}pt (off the size scale)'] += 1
        for k, c in odd.items():
            add('SIZE', f'{c} run(s) at {k}; scale is {sorted(ok_sizes)}')
        # sources
        src_texts = [t for _, t in texts if re.match(r'sources?\s*:', t, re.I)]
        has_numbers = len(re.findall(r'\$\s?\d|\d%|\d\.\dx\b|\(\$?\w{2,3}\)', alltext)) >= 2
        if (has_chart or has_table or has_numbers) and not src_texts and n > 1:
            add('SOURCES', 'No "Sources:" line on a slide with data')
        for t in src_texts:
            if re.match(r'source\s*:', t, re.I):
                add('SOURCES', f'Uses "Source:"; house style is "Sources:" ({t[:50]})')
        # takeaway
        if content_layout and roles.get('takeaway') is not None:
            lname = s.slide_layout.name
            full_chart = any(sh.has_chart and sh.width * sh.height / E ** 2 > 18 for sh in s.shapes)
            if content_layout.split(':', 1)[1] == lname and len(texts) > 2 and not full_chart:
                # full-slide stock charts / valuation summaries may skip the takeaway (Crocs deck does)
                try:
                    ph = s.placeholders[roles['takeaway']]
                    if not ph.text_frame.text.strip(): add('TAKEAWAY', 'Takeaway line is empty')
                except KeyError:
                    add('TAKEAWAY', 'No takeaway line under the title')
        # date tag
        for _, t in texts:
            if DATE_TAG.match(t): tags[n] = t.upper()
        # placeholder junk
        for _, t in texts:
            m = PLACEHOLDER_JUNK.search(t)
            if m: add('LEFTOVER', f'Placeholder text left in: "{m.group(0)}"')
        # bounds
        for sh in s.shapes:
            if sh.left is None: continue
            if sh.is_placeholder and re.search(r'SLIDE_NUMBER|DATE|FOOTER', str(sh.placeholder_format.type)):
                continue  # template furniture; positioned by the template
            x, y, w, h = sh.left / E, sh.top / E, sh.width / E, sh.height / E
            if x >= W or y >= H or x + w <= 0 or y + h <= 0:
                continue  # parked fully off-canvas on purpose (notes, spare pieces)
            if x < -0.05 or y < -0.05 or x + w > W + 0.05 or y + h > H + 0.05:
                add('BOUNDS', f'"{sh.name}" runs off the slide')
            elif sh.shape_type != 13 and (x < margins['left'] - 0.1 or x + w > W - margins['right'] + 0.1) and w < W * 0.95:
                add('MARGIN', f'"{sh.name}" crosses the {margins["left"]}" side margin')
        # bullets ending with a period
        per = 0
        for sh in s.shapes:
            if not sh.has_text_frame: continue
            for p in sh.text_frame.paragraphs:
                t = ''.join(r.text for r in p.runs).strip()
                has_bu = p._p.pPr is not None and p._p.pPr.find('{http://schemas.openxmlformats.org/drawingml/2006/main}buChar') is not None
                if has_bu and len(t) > 15 and t.endswith('.') and not t.endswith('..'):
                    per += 1
        if per: add('BULLETS', f'{per} bullet(s) end with a period (house style: no periods)')
        # dotted boxes are for callouts only: flag any drawn around bullets or around a text block
        dashed = []
        for sh in s.shapes:
            if sh.left is None or not sh.has_text_frame: continue
            xs_ = xml(sh._element)
            if re.search(r'prstDash val="(?!solid)\w+"', xs_):
                if '<a:buChar' in xs_:
                    add('DOTTED', f'"{sh.name}": dotted box around bullet points; dotted boxes are for callouts only')
                elif not sh.text_frame.text.strip():
                    dashed.append(sh)
        for fr in dashed:   # an empty dotted frame drawn over a bullet list
            for sh in s.shapes:
                if sh is fr or not sh.has_text_frame or '<a:buChar' not in xml(sh._element): continue
                if fr.left <= sh.left and fr.top <= sh.top and fr.left + fr.width >= sh.left + sh.width - 1 and fr.top + fr.height >= sh.top + sh.height - 1:
                    add('DOTTED', f'"{fr.name}": dotted frame around a bullet list; dotted boxes are for callouts only')
        # negative numbers with a minus sign in tables
        for sh in s.shapes:
            if sh.has_table:
                cells = [c.text for r in sh.table.rows for c in r.cells]
                neg = [c for c in cells if re.fullmatch(r'\s*[-–]\s?\$?\d[\d,.]*[%x]?\s*', c)]
                if neg: add('NUMBERS', f'Negative numbers with a minus sign in a table ({neg[0]!r}); use parentheses')
        # charts
        for sh in s.shapes:
            if not sh.has_chart: continue
            ch = sh.chart
            cx = xml(ch._chartSpace)
            nm = sh.name
            if '<c:majorGridlines' in cx and not chart_rules.get('gridlines'):
                add('CHART', f'{nm}: has gridlines (house style: none)')
            if ch.has_title and ch.chart_title.has_text_frame and ch.chart_title.text_frame.text.strip():
                add('CHART', f'{nm}: chart title inside the chart; put it in the section header with units, e.g. "Revenue ($bn)"')
            try:
                nser = sum(len(list(p.series)) for p in ch.plots)
            except Exception:
                nser = 0
            is_pie = any(t in cx for t in ('<c:pieChart', '<c:doughnutChart'))
            if ch.has_legend and nser == 1 and not is_pie:
                add('CHART', f'{nm}: legend on a single-series chart')
            if is_pie and ch.has_legend:
                add('CHART', f'{nm}: pie/doughnut uses a legend; label each slice outside with its name and the value in the slice color')
            is_bar = '<c:barChart' in cx and '<c:lineChart' not in cx   # bar+line combos use axes, no labels
            if is_bar and '<c:showVal val="1"' not in cx:
                add('CHART', f'{nm}: bar chart without data labels')
            spacer = re.search(r'<c:ser>(?:(?!</c:ser>).)*?<c:spPr>\s*<a:noFill/>', cx, re.S) is not None
            if 'y_axis' in chart_rules and is_bar and not spacer:   # football fields keep their price axis
                va = re.search(r'<c:valAx>.*?</c:valAx>', cx, re.S)
                if va:
                    hidden = re.search(r'<c:delete(?: val="(1|true)")?\s*/>', va.group()) is not None or 'tickLblPos val="none"' in va.group()
                    if chart_rules['y_axis'] is False and not hidden:
                        add('CHART', f'{nm}: y-axis showing (template says no y-axis, labels above bars)')
                    if chart_rules['y_axis'] is True and hidden:
                        add('CHART', f'{nm}: y-axis hidden (template wants a y-axis)')
            try:
                cats = [str(c) for c in ch.plots[0].categories]
            except Exception:
                cats = []
            bare = [c for c in cats if YEAR.match(c.strip())]
            if bare and len(bare) >= 2:
                add('CHART', f'{nm}: years without A/E ({", ".join(bare[:3])}...); label historicals "A" and forecasts "E"')
            rels = sh.chart.part.rels
            for r in rels.values():
                if r.is_external and 'package' not in r.reltype:
                    add('LINK', f'{nm}: linked to an Excel file on someone\'s computer ({r.target_ref.split("/")[-1][:40]}); data edits break for others')
        # notes
        if prof.get('notes_required') and is_content:
            if not (s.has_notes_slide and s.notes_slide.notes_text_frame.text.strip()):
                add('NOTES', 'No speaker notes (template asks for notes on the key points)')

    if tags:
        common = collections.Counter(tags.values()).most_common(1)[0][0]
        for n, t in tags.items():
            if t != common: issues[n].append(('DATE TAG', f'Header says "{t}" but the rest of the deck says "{common}"'))
    return dict(issues)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('deck'); ap.add_argument('--profile'); ap.add_argument('--skip', default='')
    a = ap.parse_args()
    issues = check(a.deck, a.profile, {int(x) for x in a.skip.split(',') if x.strip()})
    total = sum(len(v) for v in issues.values())
    print(f'{a.deck}: {total} issue(s) on {len(issues)} slide(s)')
    for n in sorted(issues):
        print(f'\nSlide {n}')
        for sev, msg in issues[n]:
            print(f'  [{sev}] {msg}')
    summary = collections.Counter(sev for v in issues.values() for sev, _ in v)
    if summary: print('\nBy type:', dict(summary.most_common()))


if __name__ == '__main__':
    main()
