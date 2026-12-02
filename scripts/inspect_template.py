#!/usr/bin/env python3
"""Inspect an SIBC project template (.pptx/.potx) and write a draft profile.

Usage: python inspect_template.py template.pptx [--out profile.json]

Prints:
  1. Any formatting guide hidden off-canvas on the master/layouts (SIBC
     templates keep their own style rules there). READ IT: it beats house defaults.
  2. Every layout with its placeholders, positions and default sizes.
  3. Fonts and colors actually used on existing slides.
Writes a draft profile.json that sibc_build.py uses. Review and fix it by hand.
"""
import sys, re, json, argparse, collections, shutil, tempfile, os, zipfile
from pptx import Presentation
from lxml import etree

E = 914400

def load(path):
    if path.lower().endswith('.potx'):
        out = os.path.join(tempfile.mkdtemp(), 'template.pptx')
        with zipfile.ZipFile(path) as zin, zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zout:
            for it in zin.infolist():
                data = zin.read(it.filename)
                if it.filename == '[Content_Types].xml':
                    data = data.replace(b'presentationml.template.main+xml', b'presentationml.presentation.main+xml')
                zout.writestr(it, data)
        return Presentation(out)
    return Presentation(path)

def xml(el):
    return etree.tostring(el, encoding=str)

def first_size(el):
    m = re.search(r'<a:(?:defRPr|rPr)[^>]*\ssz="(\d+)"', xml(el))
    return int(m.group(1)) / 100 if m else None

def first_font(el):
    m = re.search(r'<a:latin typeface="([^"+][^"]*)"', xml(el))
    return m.group(1) if m else None

def role_guess(phs, H):
    """Guess which placeholder holds the title, takeaway, sources and date tag."""
    textual = ('BODY', 'TITLE', 'CENTER_TITLE')
    top = [d for d in phs if d['y'] < 1.3 and d['type'] in textual]
    r = {}
    big = sorted([d for d in top if (d['size'] or 0) >= 16 or d['type'] in ('TITLE', 'CENTER_TITLE')], key=lambda d: d['y'])
    if big: r['title'] = big[0]['idx']
    tag = [d for d in top if d['idx'] != r.get('title') and d['y'] < 0.3 and re.search(r'spring|fall|20\d\d', d['prompt'], re.I)]
    if tag: r['date_tag'] = tag[0]['idx']
    rest = sorted([d for d in top if d['idx'] not in r.values() and d['y'] > (big[0]['y'] if big else 0)], key=lambda d: d['y'])
    if rest: r['takeaway'] = rest[0]['idx']
    src = [d for d in phs if d['prompt'].lower().startswith('source')] or \
          [d for d in phs if d['y'] > H - 0.8 and d['type'] in ('BODY', 'DATE') and d['x'] < 3]
    if src: r['sources'] = src[0]['idx']
    return r

def main():
    ap = argparse.ArgumentParser(); ap.add_argument('template'); ap.add_argument('--out', default='profile.json')
    a = ap.parse_args()
    p = load(a.template)
    W, H = p.slide_width, p.slide_height
    ratio = W / H
    print(f'Slide size: {W/E:.2f}" x {H/E:.2f}"  ({"4:3" if abs(ratio-4/3)<.01 else "16:9" if abs(ratio-16/9)<.01 else "custom"})')

    guides, swatches = [], []
    for m in p.slide_masters:
        for owner in [m] + list(m.slide_layouts):
            for sh in owner.shapes:
                if sh.left is None: continue
                if not (sh.left < 0 or sh.top < 0 or sh.left >= W or sh.top >= H): continue
                t = sh.text_frame.text.strip() if sh.has_text_frame else ''
                if len(t) > 30 and t not in guides: guides.append(t)
                fm = re.search(r'<p:spPr>.*?<a:solidFill><a:(srgbClr|schemeClr) val="(\w+)"', xml(sh._element), re.S)
                if fm and len(t) <= 4:
                    num = int(t) if t.isdigit() else 99
                    swatches.append((num, fm.group(1), fm.group(2)))
    th = None
    for rel in p.slide_masters[0].part.rels.values():
        if rel.reltype.endswith('/theme'): th = rel.target_part.blob.decode('utf8', 'ignore')
    scheme = dict(re.findall(r'<a:(dk1|lt1|dk2|lt2|accent\d)>\s*<a:(?:srgbClr val|sysClr val="\w+" lastClr)="(\w{6})"', th or ''))
    alias = {'tx1': 'dk1', 'bg1': 'lt1', 'tx2': 'dk2', 'bg2': 'lt2'}
    sw = []
    for num, kind, val in sorted(set(swatches)):
        c = val if kind == 'srgbClr' else scheme.get(alias.get(val, val), '')
        if c and c.upper() not in sw: sw.append(c.upper())
    swatches = sw
    print('\n=== EMBEDDED FORMATTING GUIDE ===')
    print('\n---\n'.join(guides) if guides else '(none found: use house-style.md defaults and confirm key choices with the user)')
    if swatches: print('\nOff-canvas color swatches (numbered template palette, in order):', ', '.join(swatches))

    print('\n=== LAYOUTS ===')
    layouts = {}
    for mi, m in enumerate(p.slide_masters):
        for l in m.slide_layouts:
            key = f'{mi}:{l.name}'
            phs = []
            for ph in l.placeholders:
                if ph.left is None:  # position inherited from the master; not useful for role guessing
                    continue
                phs.append(dict(idx=ph.placeholder_format.idx, type=str(ph.placeholder_format.type).split(' ')[0],
                                x=round(ph.left/E, 2), y=round(ph.top/E, 2), w=round(ph.width/E, 2), h=round(ph.height/E, 2),
                                size=first_size(ph._element), font=first_font(ph._element),
                                prompt=(ph.text_frame.text[:40] if ph.has_text_frame else '')))
            layouts[key] = phs
            print(f'\n[{key}]')
            for d in phs: print('  ', d)
    used = collections.Counter(f'{list(p.slide_masters).index(s.slide_layout.slide_master)}:{s.slide_layout.name}' for s in p.slides)
    if used: print('\nLayouts used by existing slides:', used.most_common())

    fonts, fills, tcols = collections.Counter(), collections.Counter(), collections.Counter()
    for s in p.slides:
        x = xml(s._element)
        fonts.update(re.findall(r'<a:latin typeface="([^"+][^"]*)"', x))
        fills.update(c.upper() for c in re.findall(r'<p:spPr>(?:(?!</p:spPr>).)*?<a:solidFill><a:srgbClr val="(\w{6})"', x, re.S))
        tcols.update(c.upper() for c in re.findall(r'<a:rPr[^>]*>\s*<a:solidFill><a:srgbClr val="(\w{6})"', x))
    print('\n=== USED ON EXISTING SLIDES ===')
    print('Fonts:', fonts.most_common(6)); print('Shape fills:', fills.most_common(10)); print('Text colors:', tcols.most_common(8))

    minor = re.search(r'<a:minorFont>\s*<a:latin typeface="([^"]*)"', th).group(1) if th else 'Arial'
    accents = re.findall(r'<a:(accent\d)>\s*<a:srgbClr val="(\w{6})"', th) if th else []

    body_font = fonts.most_common(1)[0][0] if fonts else minor
    # Prefer what the team actually used; fall back to the numbered swatches, then theme accents.
    used_fills = [c for c, n in fills.most_common(10) if n >= 5]
    pal = used_fills or swatches or [c for _, c in accents]
    pal = [c for c in pal if c not in ('FFFFFF', '000000')]
    def _near(a_, b_):
        return sum((int(a_[i:i + 2], 16) - int(b_[i:i + 2], 16)) ** 2 for i in (0, 2, 4)) ** 0.5 < 60
    dedup = []
    for c_ in pal:   # near-identical shades would give two slices the same look
        if not any(_near(c_, k_) for k_ in dedup): dedup.append(c_)
    pal = dedup
    # Content layout: the most-used layout that has a title (and ideally a takeaway) placeholder.
    ranked = [k for k, _ in used.most_common()] + [k for k in layouts if k not in used]
    guesses = {k: role_guess(layouts[k], H/E) for k in ranked}
    content_layout = next((k for k in ranked if {'title', 'takeaway'} <= set(guesses[k])), None) \
        or next((k for k in ranked if 'title' in guesses[k]), ranked[0])
    roles = guesses[content_layout]
    tp = next((d for d in layouts[content_layout] if d['idx'] == roles.get('title')), None)
    left = tp['x'] if tp else 0.25
    prof = dict(
        template=os.path.basename(a.template), slide_w=round(W/E, 3), slide_h=round(H/E, 3),
        font=body_font,
        sizes=dict(title=22, takeaway=12, header=12, body=10, small=8, source=8, chart=9),
        bold=dict(title=True, takeaway=True, header=True),
        # Style applied to template placeholders. Empty = inherit the template's own look.
        role_style=dict(title={}, takeaway={}, sources=dict(size=8)),
        source_italic=False,
        palette=dict(primary=pal[0] if pal else '0F213F', secondary=pal[1] if len(pal) > 1 else '3AC3A4',
                     accent=pal[2] if len(pal) > 2 else '1D4FA3', series=pal[:6] or ['0F213F', '3AC3A4', '1D4FA3'],
                     light='E7E6E6', text='000000', takeaway=None),
        chart=dict(y_axis=False, y_ticks=6, gridlines=False, shade_estimates=True, number_format='#,##0.0'),
        bullet_space_after=6,     # learned from finished slides below when the template has any
        timeline_style='line',    # 'arrow' = Crocadialed filled arrow band; set by hand to match the template
        margins=dict(left=left, right=left, top=1.35, bottom=round(H/E - 0.62, 2)),
        layouts=dict(content=content_layout, roles=roles,
                     divider=next((k for k in layouts if re.search(r'section|divider', k, re.I)), None),
                     title=next((k for k in layouts if re.search(r':title$|title slide$', k, re.I)), None)),
        takeaway_box=None if 'takeaway' in roles or not tp else dict(x=tp['x'], y=round(tp['y'] + tp['h'] + 0.02, 2), w=round(W/E - 2*tp['x'], 2), h=0.45),
        date_tag=None,
        guide_text=guides[0] if guides else None,
    )
    # Read what we can straight from the embedded guide.
    g = (guides[0] if guides else '')
    gl = g.lower()
    def size_for(*labels):
        for lab in labels:
            m = re.search(lab + r'[^:\n]*:\s*[A-Za-z ]*?(\d+(?:\.\d+)?)\s*(?:pt)?\s*(?:[-\u2013]\s*(\d+))?', g, re.I)
            if m: return float(m.group(2) or m.group(1))
        return None
    for key, labels in (('title', ('slide title', 'slide name')), ('takeaway', ('takeaway',)),
                        ('header', ('subheading', r'titles \(headers\)', 'headers')),
                        ('body', ('body text', 'general text')), ('source', ('sources',))):
        v = size_for(*labels)
        if v: prof['sizes'][key] = v
    gm = re.search(r'graphs?:[^\n]*?(\d+)\s*pt', g, re.I)
    if gm: prof['sizes']['chart'] = float(gm.group(1))
    if re.search(r'no\s+y[- ]?axis', gl): prof['chart']['y_axis'] = False
    elif re.search(r'\d+\s+y[- ]?axis numbers|y[- ]?axis numbers', gl): prof['chart']['y_axis'] = True
    ym = re.search(r'(\d+)\s+y[- ]?axis numbers', gl)
    if ym: prof['chart']['y_ticks'] = int(ym.group(1))
    if re.search(r'sources?:[^\n]*italic', gl): prof['source_italic'] = True
    prof['notes_required'] = 'speaker notes' in gl
    if 'zeros' in gl and '- -' in g: prof['chart']['number_format'] = '#,##0.0;(#,##0.0);"- -"'
    elif 'parenthes' in gl: prof['chart']['number_format'] = '#,##0.0;(#,##0.0)'
    tag_ph = next((d for d in layouts[content_layout] if d['idx'] == roles.get('date_tag')), None)
    if tag_ph and re.search(r'(spring|fall) 20\d\d', tag_ph['prompt'], re.I):
        prof['date_tag'] = tag_ph['prompt'].strip().upper()

    # Learn how the team actually styled the title/takeaway/sources on existing slides.
    hexmap = {k: v.upper() for k, v in scheme.items()}
    hexmap.update({'tx1': hexmap.get('dk1', '000000'), 'bg1': hexmap.get('lt1', 'FFFFFF'),
                   'tx2': hexmap.get('dk2', '000000'), 'bg2': hexmap.get('lt2', 'FFFFFF')})
    for role in ('title', 'takeaway', 'sources'):
        idx = roles.get(role)
        if idx is None: continue
        c_sz, c_b, c_i, c_col = collections.Counter(), collections.Counter(), collections.Counter(), collections.Counter()
        for sl in p.slides:
            try: ph = sl.placeholders[idx]
            except KeyError: continue
            for m_ in re.finditer(r'<a:rPr([^>]*)(?:/>|>(.*?)</a:rPr>)', xml(ph._element), re.S):
                attrs, inner = m_.group(1), m_.group(2) or ''
                z = re.search(r'sz="(\d+)"', attrs); c_sz[int(z.group(1)) / 100 if z else None] += 1
                b = re.search(r'\sb="(\d)"', attrs); c_b[b.group(1) if b else None] += 1
                it = re.search(r'\si="(\d)"', attrs); c_i[it.group(1) if it else None] += 1
                col = re.search(r'<a:solidFill>\s*<a:(srgbClr|schemeClr) val="(\w+)"', inner)
                c_col[(col.group(2).upper() if col.group(1) == 'srgbClr' else hexmap.get(col.group(2))) if col else None] += 1
        st = {}
        if c_sz and c_sz.most_common(1)[0][0]: st['size'] = c_sz.most_common(1)[0][0]
        if c_b and c_b.most_common(1)[0][0]: st['bold'] = c_b.most_common(1)[0][0] == '1'
        if c_i and c_i.most_common(1)[0][0]: st['italic'] = c_i.most_common(1)[0][0] == '1'
        if c_col and c_col.most_common(1)[0][0]: st['color'] = c_col.most_common(1)[0][0]
        if role == 'sources': st.setdefault('size', 8)
        prof['role_style'][role] = st
    print('\nRole styling learned from existing slides:', prof['role_style'])

    # Learn the dotted/dashed box style the team used for callouts and takeaway boxes.
    dash_c = collections.Counter()
    for sl in p.slides:
        for m_ in re.finditer(r'<p:sp>(?:(?!</p:sp>).)*?</p:sp>', xml(sl._element), re.S):
            g_ = m_.group()
            dm = re.search(r'prstDash val="(\w+)"', g_)
            if not dm or dm.group(1) == 'solid' or '<a:t>' not in g_: continue
            ext = re.search(r'<a:ext cx="(\d+)" cy="(\d+)"', g_)
            if not ext or int(ext.group(1)) * int(ext.group(2)) / E ** 2 < 0.5: continue   # skip tiny growth boxes
            lw = re.search(r'<a:ln[^>]*w="(\d+)"', g_)
            lc = re.search(r'<a:ln[^>]*>(?:(?!</a:ln>).)*?<a:(srgbClr|schemeClr) val="(\w+)"', g_, re.S)
            col = (lc.group(2).upper() if lc.group(1) == 'srgbClr' else hexmap.get(lc.group(2), '000000')) if lc else '000000'
            dash_c[(dm.group(1), round(int(lw.group(1)) / 12700, 2) if lw else 1.0, col)] += 1
    if dash_c:
        (dsh, dw, dcol), _n = dash_c.most_common(1)[0]
        prof['dashed_box'] = dict(dash=dsh, width=dw, color=dcol)
        print(f'Dashed box style from finished slides: {dsh}, {dw}pt, {dcol} (used {_n}x)')

    # Learn where content starts and ends on finished slides (v1 assumed 1.35" for every template;
    # Deck_vFF starts at ~1.0", Crocadialed at ~1.28"). Never above the takeaway placeholder.
    tops, bots = [], []
    for sl in p.slides:
        phb = [(ph.top + ph.height) / E for ph in sl.placeholders if ph.top is not None and ph.top / E < 1.3
               and ph.has_text_frame and ph.text_frame.text.strip()]
        if not phb: continue
        lim = max(phb)
        cand = [sh.top / E for sh in sl.shapes if not sh.is_placeholder and sh.top is not None
                and lim - 0.05 <= sh.top / E < 2.2 and sh.width / E > 1.0]
        if len(cand) >= 2: tops.append(min(cand))
        bb = [(sh.top + sh.height) / E for sh in sl.shapes if not sh.is_placeholder and sh.top is not None
              and H / E - 2 < (sh.top + sh.height) / E < H / E - 0.3 and sh.width / E > 1.0]
        if bb: bots.append(max(bb))
    tk_ph = next((d for d in layouts[content_layout] if d['idx'] == roles.get('takeaway')), None)
    # one line of takeaway text plus a gap; the builder moves content down when a takeaway wraps
    tk_sz = (prof['role_style'].get('takeaway') or {}).get('size') or prof['sizes']['takeaway']
    floor = (tk_ph['y'] + tk_sz * 1.2 / 72 + 0.1) if tk_ph else 0.9
    if len(tops) >= 5:
        prof['margins']['top'] = round(max(sorted(tops)[len(tops) // 2], floor), 2)
    if len(bots) >= 5:
        prof['margins']['bottom'] = round(min(max(sorted(bots)[len(bots) // 2], H / E - 0.8), H / E - 0.55), 2)
    print(f"Content area from finished slides: top {prof['margins']['top']}\", bottom {prof['margins']['bottom']}\"")

    # Learn bullet spacing from finished slides (Morgan Stanley decks use 6pt after, Goldman decks 0pt).
    sa = collections.Counter()
    for sl in p.slides:
        for sh in sl.shapes:
            if not sh.has_text_frame: continue
            for para in sh.text_frame.paragraphs:
                pPr = para._p.pPr
                if pPr is None or pPr.find('{http://schemas.openxmlformats.org/drawingml/2006/main}buChar') is None or not para.text.strip():
                    continue
                m_ = re.search(r'<a:spcAft><a:spcPts val="(\d+)"', xml(pPr))
                sa[int(m_.group(1)) / 100 if m_ else None] += 1
    known = [(v, n) for v, n in sa.most_common() if v is not None]
    if known:
        prof['bullet_space_after'] = known[0][0]
        print(f'Bullet spacing from finished slides: {known[0][0]:g}pt after ({known[0][1]} of {sum(sa.values())} bullets)')

    # Learn the y-axis rule from the template's own bar charts (finished slides win over the guide).
    if True:
        shown = hidden = 0
        for sl in p.slides:
            for sh in sl.shapes:
                if not getattr(sh, 'has_chart', False) or not sh.has_chart: continue
                cx = xml(sh.chart._chartSpace)
                if '<c:barChart' not in cx: continue
                va = re.search(r'<c:valAx>.*?</c:valAx>', cx, re.S)
                if not va: continue
                if re.search(r'<c:delete(?: val="(1|true)")?\s*/>', va.group()) or 'tickLblPos val="none"' in va.group(): hidden += 1
                else: shown += 1
        if shown + hidden:
            finished = shown > hidden
            if re.search(r'y[- ]?axis', gl) and finished != prof['chart']['y_axis']:
                chart_conflict = f'bar chart y-axis: guide says {prof["chart"]["y_axis"]}, finished charts: shown {shown}, hidden {hidden}'
            else:
                chart_conflict = None
            prof['chart']['y_axis'] = finished
            print(f'Bar chart y-axis from existing charts: shown {shown}, hidden {hidden} -> y_axis={finished}')
        else:
            chart_conflict = None

    # Flag where the written guide and the finished slides disagree.
    conflicts = []
    for role, key in (('title', 'title'), ('takeaway', 'takeaway')):
        rs = prof['role_style'].get(role, {}).get('size')
        if guides and rs and abs(rs - prof['sizes'][key]) > 0.1:
            conflicts.append(f'{role}: guide says {prof["sizes"][key]:g}pt, finished slides use {rs:g}pt')
    src_i, src_pos = collections.Counter(), collections.Counter()
    for sl in p.slides:
        for sh in sl.shapes:
            if sh.has_text_frame and re.match(r'sources?\s*:', sh.text_frame.text.strip(), re.I) and sh.left is not None:
                r0 = next((r for para in sh.text_frame.paragraphs for r in para.runs if r.text.strip()), None)
                if r0 is not None: src_i[bool(r0.font.italic)] += 1
                src_pos[(round(sh.left / E * 20) / 20, round(sh.top / E * 20) / 20)] += 1
    if src_pos:
        (sx_, sy_), _ = src_pos.most_common(1)[0]
        prof['sources_pos'] = dict(x=sx_, y=sy_)   # where the team put the Sources line (clears the school logo)
    if src_i:
        slides_italic = src_i.most_common(1)[0][0]
        if guides and slides_italic != prof['source_italic']:
            conflicts.append(f'sources: guide says italic={prof["source_italic"]}, finished slides use italic={slides_italic}')
        prof['finished_slides'] = dict(source_italic=slides_italic)
        prof['source_italic'] = slides_italic   # finished slides win by default
    if chart_conflict: conflicts.append(chart_conflict)
    if conflicts:
        print('\n=== GUIDE vs FINISHED SLIDES ===')
        for c_ in conflicts: print('  ', c_)
        print('   Default: match the finished slides (placeholders already do via role_style;'
              ' set source_italic to match) and mention the conflict to the user.')
    # Two-series charts (Street vs. Management) need two clearly different colors.
    def _rgb3(hx): return tuple(int(hx[i:i + 2], 16) for i in (0, 2, 4))
    def _dist(a_, b_): return sum((p_ - q_) ** 2 for p_, q_ in zip(_rgb3(a_), _rgb3(b_))) ** 0.5
    prim = prof['palette']['primary']
    cands = [c_ for c_ in prof['palette']['series'] + [prof['palette'].get('accent', '')] + swatches if c_ and c_ != prim]
    far = [c_ for c_ in cands if _dist(prim, c_) > 150]
    prof['palette']['pair'] = [prim, far[0] if far else (cands[0] if cands else '7F7F7F')]
    print('Two-series pair colors:', prof['palette']['pair'])
    json.dump(prof, open(a.out, 'w'), indent=2)
    print(f'\nDraft profile written to {a.out}. Fix fonts, sizes, palette, chart rules and roles to match the guide before building.')

if __name__ == '__main__':
    main()
