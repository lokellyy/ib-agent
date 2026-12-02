#!/usr/bin/env python3
"""IB deck builder: builds slides inside a firm template in a measured house style (SIBC is the default profile).

Import it from a build script:

    import sys; sys.path.insert(0, '<skill>/scripts')
    from ib_build import Deck
    d = Deck('template.pptx', 'profile.json')
    s = d.content_slide('CROX Company Overview',
                        'Crocs is a leading footwear brand with a portfolio of brands across the industry',
                        sources=['Bloomberg', 'Company Filings'], notes='Key point: ...')
    (x1, w1), (x2, w2) = d.cols(2)
    y = d.header(s, 'Company Snapshot', x1, d.top, w1)
    d.bullets(s, ['One of the **largest footwear retailers** in the U.S.'], x1, y, w1, 1.6)
    y = d.header(s, 'Revenue ($bn)', x2, d.top, w2)
    d.chart(s, 'bar', ['2023A', '2024A', '2025E'], {'Revenue': [4.0, 4.1, 4.0]}, x2, y, w2, 2.0,
            name='CROX Revenue', number_format='0.0')
    d.save('out.pptx', chartbook='out_charts.xlsx')

All positions are in inches. The profile (from inspect_template.py) supplies the font,
sizes, palette, chart rules, margins and which placeholders hold the title/takeaway/sources.
"""
import copy, json, re, zipfile, tempfile, os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION, XL_TICK_MARK, XL_TICK_LABEL_POSITION
from pptx.oxml.ns import qn
from lxml import etree

E = 914400
ALIGN = {'l': PP_ALIGN.LEFT, 'c': PP_ALIGN.CENTER, 'r': PP_ALIGN.RIGHT}


def _rgb(h):
    return RGBColor.from_string(h.replace('#', '').upper())


def tint(hexcolor, amount=0.55):
    """Mix a color toward white. Used for estimate (E) years."""
    h = hexcolor.replace('#', '')
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    f = lambda c: int(c + (255 - c) * amount)
    return f'{f(r):02X}{f(g):02X}{f(b):02X}'


def _load(path):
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


def _strip_style(shape):
    """Drop the theme style reference so no theme shadow/glow sneaks onto the shape."""
    st = shape._element.find(qn('p:style'))
    if st is not None:
        shape._element.remove(st)


def _runs(paragraph, text, font, size, color='000000', bold=None, italic=None):
    """Add runs to a paragraph. **double asterisks** mark bold phrases."""
    parts = re.split(r'(\*\*[^*]+\*\*)', text)
    for part in parts:
        if not part:
            continue
        r = paragraph.add_run()
        is_b = part.startswith('**') and part.endswith('**')
        r.text = part[2:-2] if is_b else part
        f = r.font
        if font: f.name = font
        if size: f.size = Pt(size)
        f.bold = True if is_b else bold
        if italic is not None: f.italic = italic
        if color: f.color.rgb = _rgb(color)
    return paragraph


# ---------- text measurement (Liberation Sans has Arial's exact widths) ----------
_ASSETS = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'assets', 'fonts')
_FONT_FILES = {
    ('sans', False): '/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf',
    ('sans', True): '/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf',
    # Garamond decks: measure with the bundled EB Garamond (setup_fonts.py makes previews use it too)
    ('serif', False): os.path.join(_ASSETS, 'EBGaramond12-Regular.otf'),
    ('serif', True): os.path.join(_ASSETS, 'EBGaramond12-Bold.otf'),
}
# Arial has the same widths as Liberation Sans; use it where Liberation isn't installed (macOS, Windows)
_FALLBACK_FONTS = {
    ('sans', False): ['/System/Library/Fonts/Supplemental/Arial.ttf', '/Library/Fonts/Arial.ttf', 'C:/Windows/Fonts/arial.ttf'],
    ('sans', True): ['/System/Library/Fonts/Supplemental/Arial Bold.ttf', '/Library/Fonts/Arial Bold.ttf',
                     'C:/Windows/Fonts/arialbd.ttf'],
}
_SERIF = ('garamond', 'georgia', 'times', 'cambria', 'book antiqua', 'palatino', 'century')
_font_cache = {}


def _pil_font(name, bold):
    from PIL import ImageFont
    fam = 'serif' if any(k in (name or '').lower() for k in _SERIF) else 'sans'
    key = (fam, bool(bold))
    if key not in _font_cache:
        _font_cache[key] = None
        for path in [_FONT_FILES[key]] + _FALLBACK_FONTS.get(key, []):
            try:
                _font_cache[key] = ImageFont.truetype(path, 1000)
                break
            except Exception:
                continue
    return _font_cache[key]


def text_width(text, font, size, bold=False):
    """Width of a run in inches at the given point size."""
    f = _pil_font(font, bold)
    if f is None:
        return len(text) * size * 0.5 / 72
    narrow = 0.82 if 'narrow' in (font or '').lower() else 1.0
    # small safety margin for serif decks: the preview fakes bold Garamond from the regular weight
    serif_pad = 1.04 if any(k in (font or '').lower() for k in _SERIF) else 1.0
    return f.getlength(text) / 1000 * size / 72 * narrow * serif_pad


def count_lines(text, width, font, size):
    """Greedy word wrap of a paragraph with **bold** markup. Returns the number of lines."""
    words = []
    for part in re.split(r'(\*\*[^*]+\*\*)', text):
        if not part:
            continue
        b = part.startswith('**') and part.endswith('**')
        for w in (part[2:-2] if b else part).split(' '):
            if w:
                words.append((w, b))
    if not words:
        return 1
    space = text_width(' ', font, size)
    lines, cur = 1, 0.0
    for w, b in words:
        ww = text_width(w, font, size, b)
        if cur == 0:
            cur = ww
        elif cur + space + ww <= width:
            cur += space + ww
        else:
            lines += 1
            cur = ww
    return lines


# Calibrated against PowerPoint for Mac (v1.1): 96 real SIBC bullets rendered in the Crocadialed
# (Arial) and Deck_vFF (Garamond) templates. Line pitch is 1.20x the font size in both fonts; the
# font metrics match PowerPoint to 0.5%, so text wraps at 99% of the true width and the block gets
# a small fixed pad instead of v1's stacked margins (which left ~0.2" unused under every block).
LINE_PITCH = 1.20
WRAP = 0.99
TEXT_PAD = 0.03


def paragraphs_height(paras, width, font, size, space_after=0, line=None, indent=0.0):
    """Height in inches of a list of paragraphs wrapped to width (inches)."""
    line = LINE_PITCH if line is None else line
    h = 0.0
    for i, p in enumerate(paras):
        lvl, t = p if isinstance(p, tuple) else (0, p)
        n = count_lines(t, (width - indent - 0.2 * lvl) * WRAP, font, size)
        h += n * size * line / 72
        if i < len(paras) - 1:
            h += space_after / 72
    return h + TEXT_PAD


def fmt_value(v, fmt='#,##0.0'):
    """Format a number like an Excel format string (the common cases SIBC uses)."""
    if v is None:
        return ''
    pct = '%' in fmt
    val = v * 100 if pct else v
    m = re.search(r'0\.(0+)', fmt)
    dec = len(m.group(1)) if m else 0
    body = f'{abs(val):,.{dec}f}' if ',' in fmt else f'{abs(val):.{dec}f}'
    if '"- -"' in fmt and round(val, dec) == 0:
        return '- -'
    pre = '$' if '$' in fmt else ''
    suf = ('%' if pct else '') + ('x' if re.search(r'0x|0\\x|"x"', fmt) else '')
    out = f'{pre}{body}{suf}'
    return f'({out})' if val < 0 else out


ICONS = {   # short names -> react-icons (fa6). Any react-icons name (e.g. 'FaPlane') also works.
    'globe': 'FaGlobe', 'store': 'FaStore', 'chart': 'FaChartLine', 'growth': 'FaArrowTrendUp',
    'money': 'FaSackDollar', 'cash': 'FaMoneyBillTrendUp', 'coins': 'FaCoins', 'users': 'FaUsers',
    'people': 'FaUsers', 'handshake': 'FaHandshake', 'building': 'FaBuilding', 'bank': 'FaBuildingColumns',
    'shoe': 'FaShoePrints', 'truck': 'FaTruckFast', 'target': 'FaBullseye', 'idea': 'FaLightbulb',
    'star': 'FaStar', 'shield': 'FaShieldHalved', 'leaf': 'FaLeaf', 'cart': 'FaCartShopping',
    'factory': 'FaIndustry', 'plane': 'FaPlane', 'calendar': 'FaCalendarDays', 'flag': 'FaFlag',
    'trophy': 'FaTrophy', 'percent': 'FaPercent', 'scale': 'FaScaleBalanced', 'rocket': 'FaRocket',
    'map': 'FaMapLocationDot', 'location': 'FaLocationDot', 'leader': 'FaUserTie', 'mobile': 'FaMobileScreen',
    'running': 'FaPersonRunning', 'box': 'FaBoxOpen', 'gears': 'FaGears', 'tag': 'FaTag', 'pie': 'FaChartPie',
    'mountain': 'FaMountain', 'tennis': 'FaTableTennisPaddleBall', 'check': 'FaCircleCheck',
    'risk': 'FaTriangleExclamation',
}


def icon_png(name, cache_dir=None):
    """White glyph PNG for an icon name, rendered once with react-icons (node) and cached."""
    import subprocess
    rname = ICONS.get(name, name)
    cache_dir = cache_dir or os.path.join(tempfile.gettempdir(), 'sibc_icons')
    os.makedirs(cache_dir, exist_ok=True)
    out = os.path.join(cache_dir, rname + '.png')
    if not os.path.exists(out):
        js = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'icons.js')
        subprocess.run(['node', js, cache_dir, rname], capture_output=True, text=True)
    return out if os.path.exists(out) else None


class Deck:
    def __init__(self, template, profile, keep_slides=()):
        self.prs = _load(template)
        self.p = json.load(open(profile)) if isinstance(profile, str) else profile
        self.W, self.H = self.prs.slide_width / E, self.prs.slide_height / E
        m = self.p['margins']
        self.left, self.right, self.top, self.bottom = m['left'], self.W - m['right'], m['top'], m['bottom']
        self.font = self.p['font']
        self.sz = self.p['sizes']
        self.pal = self.p['palette']
        self.charts = []
        self.bullet_space_after = self.p.get('bullet_space_after', 6)
        self.cur_top = self.top   # content top for the current slide; lower when its takeaway wraps
        # Remember template slides; all are removed at save() except keep_slides (1-based).
        self._template_ids = [sid for i, sid in enumerate(self.prs.slides._sldIdLst, 1) if i not in keep_slides]

    def estimate_color(self, col):
        """Shade for estimate (E) bars: the template's own estimate color when the bars use the primary
        (Crocadialed: navy actuals, blue 1D4FA3 estimates; Deck_vFF: red BF0B0E, bright red EF3F43),
        otherwise the bar color mixed 35% toward white. v1 used 50% transparency."""
        est = self.pal.get('estimate')
        if est and col.upper() == str(self.pal['primary']).upper():
            return est
        return tint(col, 0.35)

    # ---------- layout helpers ----------
    @property
    def width(self):
        return self.right - self.left

    def cols(self, n=2, gap=0.24, x=None, w=None):
        """Split the content width into n equal columns. Returns [(x, w), ...]."""
        x = self.left if x is None else x
        w = self.width if w is None else w
        cw = (w - gap * (n - 1)) / n
        return [(round(x + i * (cw + gap), 3), round(cw, 3)) for i in range(n)]

    def _layout(self, key):
        mi, name = key.split(':', 1)
        m = self.prs.slide_masters[int(mi)]
        for l in m.slide_layouts:
            if l.name == name:
                return l
        raise KeyError(f'layout {key} not found')

    def _clone_ph(self, slide, layout, idx):
        """python-pptx skips date/footer/slide-number placeholders; copy one over by idx."""
        for ph in layout.placeholders:
            if ph.placeholder_format.idx == idx:
                el = copy.deepcopy(ph._element)
                slide.shapes._spTree.append(el)
                return slide.placeholders[idx]
        return None

    def _ph(self, slide, layout, idx):
        if idx is None:
            return None
        try:
            return slide.placeholders[idx]
        except KeyError:
            return self._clone_ph(slide, layout, idx)

    @staticmethod
    def _set_width(ph, width_in):
        """Widen a placeholder without moving it. A placeholder that inherits its position from the
        layout has no position of its own; setting only the width would reset it to the page corner."""
        l_, t_, h_ = ph.left, ph.top, ph.height          # inherited values, read before writing
        ph.left, ph.top, ph.height = l_, t_, h_
        ph.width = Inches(width_in)

    def _fill_ph(self, ph, text, style=None, flush=True):
        style = style or {}
        tf = ph.text_frame
        for p in list(tf.paragraphs)[1:]:
            p._p.getparent().remove(p._p)
        para = tf.paragraphs[0]
        for r in list(para.runs):
            r._r.getparent().remove(r._r)
        for fld in para._p.findall(qn('a:fld')):
            para._p.remove(fld)
        if flush:  # titles, takeaways and sources sit flush with the content edge, never hanging-indented
            pPr = para._p.get_or_add_pPr()
            pPr.set('marL', '0'); pPr.set('indent', '0')
            if pPr.find(qn('a:buNone')) is None:
                etree.SubElement(pPr, qn('a:buNone'))
        _runs(para, text, style.get('font'), style.get('size'), style.get('color'), style.get('bold'), style.get('italic'))

    def _add_slide_number(self, slide, layout):
        for ph in layout.placeholders:
            if 'SLIDE_NUMBER' in str(ph.placeholder_format.type):
                self._clone_ph(slide, layout, ph.placeholder_format.idx)

    def _drop_empty_placeholders(self, slide, used):
        for ph in list(slide.placeholders):
            t = str(ph.placeholder_format.type)
            if ph.placeholder_format.idx in used or 'SLIDE_NUMBER' in t:
                continue
            if ph.has_text_frame and not ph.text_frame.text.strip():
                ph._element.getparent().remove(ph._element)

    # ---------- slides ----------
    def content_slide(self, title, takeaway=None, sources=None, notes=None, layout=None):
        """A standard content slide: title, one-line takeaway, sources line, page number."""
        L = self.p['layouts']
        lay = self._layout(layout or L['content'])
        roles = L['roles'] if not layout or layout == L['content'] else self.p.get('layout_roles', {}).get(layout, L['roles'])
        s = self.prs.slides.add_slide(lay)
        self.cur_top = self.top
        rs = self.p.get('role_style', {})
        used = set()
        ph = self._ph(s, lay, roles.get('title'))
        if ph is not None:
            self._fill_ph(ph, title, rs.get('title')); used.add(roles['title'])
            tsz = (rs.get('title') or {}).get('size') or self.sz['title']
            need = text_width(title, self.font, tsz, True) + 0.25
            if need > ph.width / E:   # one line only: widen to the content width, else ask for a shorter title
                self._set_width(ph, min(need, self.right - ph.left / E))
                if need > self.right - ph.left / E:
                    print(f'[title] "{title[:50]}" is too long for one line; shorten it.')
        else:
            self.text(s, title, self.left, 0.3, self.width, 0.45, size=self.sz['title'], bold=True)
        if isinstance(takeaway, (list, tuple)):
            takeaway = self._pick_takeaway(list(takeaway), lay, roles)
        if takeaway:
            ph = self._ph(s, lay, roles.get('takeaway'))
            if ph is not None:
                self._fill_ph(ph, takeaway, rs.get('takeaway')); used.add(roles['takeaway'])
                # the takeaway runs the full content width
                full = self.right - ph.left / E
                if ph.width / E < full: self._set_width(ph, full)
                lph = next((p_ for p_ in lay.placeholders if p_.placeholder_format.idx == roles['takeaway']), None)
                tfont = (re.search(r'<a:latin typeface="([^"+][^"]*)"', etree.tostring(lph._element, encoding=str)).group(1)
                         if lph is not None and re.search(r'<a:latin typeface="([^"+][^"]*)"', etree.tostring(lph._element, encoding=str))
                         else self.font)
                tsz = (rs.get('takeaway') or {}).get('size') or self.sz['takeaway']
                used_w = text_width(takeaway.replace('**', ''), tfont, tsz, True) + 0.2
                if used_w < 0.75 * full:
                    print(f'[takeaway] slide {len(self.prs.slides) - len(self._template_ids)}: fills {used_w / full:.0%} of the line; '
                          f'write a fuller one-line takeaway (about {int(len(takeaway) * 0.9 * full / used_w)} characters).')
                elif used_w > 2 * full:
                    print(f'[takeaway] slide {len(self.prs.slides) - len(self._template_ids)}: runs past two lines; shorten it.')
                if used_w > full:   # a two-line takeaway pushes this slide's content down one line
                    self.cur_top = self.top + tsz * 1.2 / 72
            else:
                b = self.p.get('takeaway_box') or dict(x=self.left, y=0.75, w=self.width, h=0.45)
                self.text(s, takeaway, b['x'], b['y'], b['w'], b['h'], size=self.sz['takeaway'],
                          bold=self.p.get('bold', {}).get('takeaway', True), color=self.pal.get('takeaway') or '000000')
        if sources:
            src = 'Sources: ' + ', '.join(sources) if isinstance(sources, (list, tuple)) else sources
            if not src.lower().startswith('source'):
                src = 'Sources: ' + src
            src_style = dict(rs.get('sources', {}))
            if self.p.get('source_italic'): src_style['italic'] = True
            ph = self._ph(s, lay, roles.get('sources'))
            if ph is not None:
                self._fill_ph(ph, src, src_style); used.add(roles['sources'])
                sp = self.p.get('sources_pos')
                if sp:   # the spot the team actually used (clear of the school logo)
                    w_, h_ = ph.width, ph.height        # inherited size, read before moving
                    ph.left, ph.top = Inches(sp['x']), Inches(sp['y'])
                    ph.width, ph.height = w_, h_
                # keep sources on one line: stretch the box toward the page number if the template's is narrow
                want = Inches(max(ph.width / E, self.W - ph.left / E - 1.0))
                if ph.width < want:
                    ph.left, ph.top, ph.height = ph.left, ph.top, ph.height
                    ph.width = want
            else:
                sp = self.p.get('sources_pos') or dict(x=self.left + 1.0, y=self.H - 0.42)
                self.text(s, src, sp['x'], sp['y'], self.W - sp['x'] - 1.0, 0.25, size=self.sz['source'],
                          italic=self.p.get('source_italic', False))
        if self.p.get('date_tag') and roles.get('date_tag') is not None:
            ph = self._ph(s, lay, roles['date_tag'])
            if ph is not None:
                self._fill_ph(ph, self.p['date_tag']); used.add(roles['date_tag'])
        self._add_slide_number(s, lay)
        self._drop_empty_placeholders(s, used)
        if notes:
            s.notes_slide.notes_text_frame.text = notes
        return s

    def _pick_takeaway(self, options, lay, roles):
        """Given several versions of a takeaway, use the longest that fits on one line in this template."""
        lph = next((p_ for p_ in lay.placeholders if p_.placeholder_format.idx == roles.get('takeaway')), None)
        xml_ = etree.tostring(lph._element, encoding=str) if lph is not None else ''
        m_ = re.search(r'<a:latin typeface="([^"+][^"]*)"', xml_)
        tfont = m_.group(1) if m_ else self.font
        tsz = (self.p.get('role_style', {}).get('takeaway') or {}).get('size') or self.sz['takeaway']
        left = (lph.left / E) if lph is not None and lph.left is not None else self.left
        full = self.right - left - 0.2
        fits = [o for o in options if text_width(o.replace('**', ''), tfont, tsz, True) <= full * 0.98]
        return max(fits, key=len) if fits else min(options, key=len)

    def divider(self, text, layout=None, notes=None):
        """Section divider using the template's divider layout (e.g. 'II. Industry Overview')."""
        key = layout or self.p['layouts'].get('divider') or self.p['layouts']['content']
        lay = self._layout(key)
        s = self.prs.slides.add_slide(lay)
        body = [ph for ph in s.placeholders if ph.has_text_frame and 'SLIDE_NUMBER' not in str(ph.placeholder_format.type)]
        tag = self.p['layouts'].get('divider_roles', {}).get('date_tag')
        if tag is None:   # the small placeholder in the header strip is the date tag
            tag = next((ph.placeholder_format.idx for ph in lay.placeholders
                        if ph.top is not None and ph.top / E < 0.35 and ph.has_text_frame
                        and 'SLIDE_NUMBER' not in str(ph.placeholder_format.type)), None)
        target = None
        for ph in sorted(body, key=lambda p: -(p.width or 0) * (1 if (p.top or 0) / E > 1 else 0)):
            if ph.placeholder_format.idx != tag:
                target = ph; break
        used = set()
        if target is not None:
            self._fill_ph(target, text); used.add(target.placeholder_format.idx)
        else:
            self.box(s, text, 1.5, 2.9, self.W - 3.0, 1.2, style='fill', size=20, bold=True, align='c')
        if self.p.get('date_tag') and tag is not None:
            self._fill_ph(self._ph(s, lay, tag), self.p['date_tag']); used.add(tag)
        self._add_slide_number(s, lay)
        self._drop_empty_placeholders(s, used)
        if notes:
            s.notes_slide.notes_text_frame.text = notes
        return s

    # ---------- elements ----------
    def text(self, slide, text, x, y, w, h, size=None, bold=None, italic=None, color='000000', align='l',
             anchor='t', font=None, margin=0.04):
        """Plain text box. Text may be a string (\\n splits paragraphs) or a list of paragraphs."""
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        for side in ('left', 'right', 'top', 'bottom'):
            setattr(tf, f'margin_{side}', Inches(margin))
        tf.vertical_anchor = {'t': MSO_ANCHOR.TOP, 'm': MSO_ANCHOR.MIDDLE, 'b': MSO_ANCHOR.BOTTOM}[anchor]
        paras = text if isinstance(text, list) else str(text).split('\n')
        for i, t in enumerate(paras):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = ALIGN[align]
            _runs(p, t, font or self.font, size or self.sz['body'], color, bold, italic)
        return tb

    def header(self, slide, text, x, y, w, size=None, rule=True):
        """Section header: bold 12pt label with a thin 1pt rule under it. Returns the y where content starts."""
        tb = self.text(slide, text, x, y, w, 0.3, size=size or self.sz['header'], bold=True, anchor='b', margin=0.0)
        tb.text_frame.margin_left = Inches(self.p.get('inset', 0.1))
        if rule:
            ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y + 0.3), Inches(x + w), Inches(y + 0.3))
            _strip_style(ln)
            ln.line.color.rgb = _rgb('000000')
            ln.line.width = Pt(1)
        return round(y + 0.37, 3)

    def bullets_height(self, items, w, size=None, space_after=None):
        """Height the bullets() call would need, in inches (text box insets included)."""
        inset = self.p.get('inset', 0.1)
        sa = self.bullet_space_after if space_after is None else space_after
        return paragraphs_height(items, w - inset - 0.02, self.font, size or self.sz['body'], sa,
                                 indent=0.17) + 0.04

    def text_height(self, text, w, size=None, bold=False, margin=0.04):
        paras = text if isinstance(text, list) else str(text).split('\n')
        if bold:
            paras = [f'**{p}**' if p and '**' not in p else p for p in paras]
        return paragraphs_height(paras, w - 2 * margin, self.font, size or self.sz['body']) + 2 * margin

    def bullets(self, slide, items, x, y, w, h, size=None, space_after=None, color='000000'):
        """Bulleted list. Items are strings (level 0) or (level, text) tuples. **bold** the key phrase.
        House rule: no period at the end of a bullet, so trailing periods are stripped."""
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(self.p.get('inset', 0.1)); tf.margin_right = Inches(0.02)
        tf.margin_top = tf.margin_bottom = Inches(0.02)
        for i, it in enumerate(items):
            lvl, t = it if isinstance(it, tuple) else (0, it)
            t = t.rstrip()
            if t.endswith('.') and not t.endswith('..'):
                t = t[:-1]
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            pPr = p._p.get_or_add_pPr()
            indent = 0.17 + 0.2 * lvl
            pPr.set('marL', str(int(indent * E)))
            pPr.set('indent', str(int(-0.17 * E)))
            for tag in ('a:buNone', 'a:buChar', 'a:buFont'):
                for el in pPr.findall(qn(tag)):
                    pPr.remove(el)
            buFont = etree.SubElement(pPr, qn('a:buFont')); buFont.set('typeface', 'Arial')
            bu = etree.SubElement(pPr, qn('a:buChar')); bu.set('char', '•' if lvl == 0 else '–')
            p.space_after = Pt(self.bullet_space_after if space_after is None else space_after)
            _runs(p, t, self.font, size or self.sz['body'], color)
        return tb

    def box(self, slide, text, x, y, w, h, style='dashed', size=None, bold=False, align='c', color=None,
            fill=None, line=None, anchor='m'):
        """Callout / stat box.
        style='dashed'  -> black 1.5pt dashed outline, no fill (key stats, important callouts)
        style='outline' -> solid colored outline (annotation boxes next to charts)
        style='fill'    -> solid fill in the primary color with white bold text (labels, row headers)"""
        shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        _strip_style(shp)
        if style == 'fill':
            shp.fill.solid(); shp.fill.fore_color.rgb = _rgb(fill or self.pal['primary'])
            shp.line.fill.background()
            color = color or 'FFFFFF'
        else:
            if fill:
                shp.fill.solid(); shp.fill.fore_color.rgb = _rgb(fill)
            else:
                shp.fill.background()
            db = self.p.get('dashed_box') or dict(dash='dash', width=1.5, color='000000')
            shp.line.color.rgb = _rgb(line or (db['color'] if style == 'dashed' else self.pal['primary']))
            shp.line.width = Pt(db['width'] if style == 'dashed' else (0.75 if (line or '').upper() == '000000' else 1.25))
            if style == 'dashed':
                ln_ = shp.line._get_or_add_ln()
                for el in ln_.findall(qn('a:prstDash')): ln_.remove(el)
                pd = etree.SubElement(ln_, qn('a:prstDash')); pd.set('val', db['dash'])
                # schema order: prstDash comes after the fill
                fill_ = ln_.find(qn('a:solidFill'))
                if fill_ is not None: fill_.addnext(pd)
            color = color or '000000'
        tf = shp.text_frame
        tf.word_wrap = True
        for side in ('left', 'right', 'top', 'bottom'):
            setattr(tf, f'margin_{side}', Inches(0.06))
        tf.vertical_anchor = {'t': MSO_ANCHOR.TOP, 'm': MSO_ANCHOR.MIDDLE, 'b': MSO_ANCHOR.BOTTOM}[anchor]
        for i, t in enumerate(str(text).split('\n')):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = ALIGN[align]
            _runs(p, t, self.font, size or self.sz['body'], color, bold or None)
        return shp

    def arrow(self, slide, x1, y1, x2, y2, color='000000', width=1.0):
        c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        _strip_style(c)
        c.line.color.rgb = _rgb(color); c.line.width = Pt(width)
        tail = etree.SubElement(c.line._get_or_add_ln(), qn('a:tailEnd')); tail.set('type', 'triangle')
        return c

    def table(self, slide, header, rows, x, y, w, col_widths=None, row_h=0.26, size=None, header_fill=None,
              band=True, first_col_bold=True, num_align='r', body_fill=None):
        """Data table: primary-color header with white bold text, light gray body, labels left, numbers right."""
        nr, nc = len(rows) + (1 if header else 0), len(rows[0] if rows else header)
        gf = slide.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(w), Inches(row_h * nr))
        tbl = gf.table
        tblPr = tbl._tbl.tblPr
        tblPr.set('firstRow', '0'); tblPr.set('bandRow', '0')
        if col_widths:
            tot = sum(col_widths)
            for i, cw in enumerate(col_widths):
                tbl.columns[i].width = Inches(w * cw / tot)
        size = size or self.sz['body']
        allrows = ([header] if header else []) + rows
        for r, row in enumerate(allrows):
            tbl.rows[r].height = Inches(row_h)
            is_head = header and r == 0
            for c, val in enumerate(row):
                cell = tbl.cell(r, c)
                cell.margin_left = cell.margin_right = Inches(0.06)
                cell.margin_top = cell.margin_bottom = Inches(0.02)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.fill.solid()
                if is_head:
                    cell.fill.fore_color.rgb = _rgb(header_fill or self.pal['primary'])
                elif body_fill:
                    cell.fill.fore_color.rgb = _rgb(body_fill)
                else:
                    stripe = band and (r % 2 == (1 if header else 0))
                    cell.fill.fore_color.rgb = _rgb(self.pal.get('light', 'E7E6E6') if (stripe or not band) else 'F5F5F5')
                tf = cell.text_frame
                p = tf.paragraphs[0]
                txt = '' if val is None else str(val)
                numeric = bool(re.fullmatch(r'[\s$(\-–]*[\d.,]+[x%)]*\s*\w{0,4}|- -|n/a|NM', txt.replace('**', '')))
                p.font.size = Pt(size)   # empty cells keep the table's size, so padding rows stay the same height
                p.alignment = PP_ALIGN.CENTER if is_head else (ALIGN[num_align] if (c > 0 and numeric) else PP_ALIGN.LEFT)
                _runs(p, txt, self.font, size, 'FFFFFF' if is_head else '000000',
                      bold=True if (is_head or (c == 0 and first_col_bold)) else None)
        if header and len(header) > 1 and all(str(h) == '' for h in header[1:]):
            tbl.cell(0, 0).merge(tbl.cell(0, nc - 1))
            tbl.cell(0, 0).text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        return gf

    def stats_height(self, items, w, per_row=None, value_size=20, label_size=None):
        per_row = per_row or (len(items) if len(items) <= 4 else -(-len(items) // 2))
        lab = label_size or self.sz['body']
        cw = w / per_row
        rows = [items[i:i + per_row] for i in range(0, len(items), per_row)]
        h = 0
        for r in rows:
            nl = max(count_lines(str(l_), cw - 0.1, self.font, lab) for _, l_ in r)
            h += value_size * 1.15 / 72 + nl * lab * 1.2 / 72 + 0.08
        return h + 0.06 * (len(rows) - 1)

    def stat_row(self, slide, items, x, y, w, h=None, per_row=None, value_size=20, label_size=None, color=None):
        """Key metrics the Team Paris way: the number in 20pt bold in the brand color, a 10pt label
        under it, no box. items: [('$15.2bn', 'aggregate value'), ('32.1x', 'LTM AV/EBITDA'), ...]"""
        per_row = per_row or (len(items) if len(items) <= 4 else -(-len(items) // 2))
        lab = label_size or self.sz['body']; col = color or self.pal.get('stat') or self.pal['primary']
        cw = w / per_row
        rows = [items[i:i + per_row] for i in range(0, len(items), per_row)]
        need = self.stats_height(items, w, per_row, value_size, lab)
        gap_y = 0.06 + (max(h - need, 0) / max(len(rows), 1) if h else 0)
        yy = y + (max(h - need, 0) / 2 / max(len(rows), 1) if h else 0)
        for r in rows:
            nl = max(count_lines(str(l_), cw - 0.1, self.font, lab) for _, l_ in r)
            rh = value_size * 1.15 / 72 + nl * lab * 1.2 / 72 + 0.08
            for i, (val, label) in enumerate(r):
                tb = slide.shapes.add_textbox(Inches(x + i * cw), Inches(yy), Inches(cw), Inches(rh))
                tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.TOP
                for sd in ('left', 'right', 'top', 'bottom'): setattr(tf, f'margin_{sd}', Inches(0.02))
                p1 = tf.paragraphs[0]; p1.alignment = PP_ALIGN.CENTER
                _runs(p1, str(val), self.font, value_size, col, True)
                p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.CENTER
                _runs(p2, str(label), self.font, lab, '000000')
            yy += rh + gap_y
        return yy

    def metrics_height(self, items, per_row=2, row_h=0.27):
        return -(-len(items) // per_row) * row_h + 0.04

    def metrics_table(self, slide, items, x, y, w, h=None, per_row=2, row_h=0.27, size=None):
        """Key metrics as a compact table, two label/value pairs per row, in the house table style
        (light gray rows, label left, bold value right, a thin gap between the pairs).
        items: [('Aggregate Value', '$15.2bn'), ('LTM AV/EBITDA', '32.1x'), ...]"""
        size = size or self.sz['body']
        n_rows = -(-len(items) // per_row)
        if h: row_h = min(0.3, max(row_h, (h - 0.04) / n_rows))
        gap = 0.12
        pw = (w - gap * (per_row - 1)) / per_row
        for k, (lab, val) in enumerate(items):
            r, c = divmod(k, per_row)
            px, py = x + c * (pw + gap), y + r * row_h
            band = 'E7E6E6' if r % 2 == 0 else 'F2F2F2'
            cell = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(px), Inches(py), Inches(pw), Inches(row_h - 0.02))
            _strip_style(cell); cell.fill.solid(); cell.fill.fore_color.rgb = _rgb(band); cell.line.fill.background()
            tf = cell.text_frame; tf.word_wrap = False; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = Inches(0.08); tf.margin_right = Inches(0.08); tf.margin_top = tf.margin_bottom = Inches(0.0)
            p_ = tf.paragraphs[0]; p_.alignment = PP_ALIGN.LEFT
            # label left, value right: a right-aligned tab stop at the cell's inner width
            pPr = p_._p.get_or_add_pPr()
            tabs = etree.SubElement(pPr, qn('a:tabLst'))
            t_ = etree.SubElement(tabs, qn('a:tab')); t_.set('pos', str(int((pw - 0.16) * E))); t_.set('algn', 'r')
            _runs(p_, f'{lab}\t', self.font, size, '000000')
            _runs(p_, f'**{val}**', self.font, size, self.pal.get('stat') or self.pal['primary'])
        return y + n_rows * row_h

    def icons_height(self, items, w, size=None, d=0.34, gap=0.08):
        tx_w = w - d - 0.14
        return sum(max(d, paragraphs_height([t], tx_w, self.font, size or self.sz['body']) + 0.04)
                   for _, t in items) + gap * (len(items) - 1)

    def icon_list(self, slide, items, x, y, w, h=None, size=None, d=0.34, color=None):
        """Icon rows in place of bullets: a white icon in a brand-color circle, text beside it.
        items: [('globe', 'Sells in **~60 countries** through ...'), ('store', '...'), ...]
        Rows share out any extra height evenly so the list fills its block."""
        size = size or self.sz['body']; col = color or self.pal['primary']
        tx_w = w - d - 0.14
        need = [max(d, paragraphs_height([t], tx_w, self.font, size) + 0.04) for _, t in items]
        gap = 0.08
        if h is not None and len(items) > 1:
            gap = max(0.06, (h - sum(need)) / (len(items) - 1))
        yy = y
        for (icon, text), nh in zip(items, need):
            cy = yy + nh / 2
            c = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(cy - d / 2), Inches(d), Inches(d))
            _strip_style(c); c.fill.solid(); c.fill.fore_color.rgb = _rgb(col); c.line.fill.background()
            png = icon_png(icon)
            if png:
                g = d * 0.56
                slide.shapes.add_picture(png, Inches(x + (d - g) / 2), Inches(cy - g / 2), Inches(g), Inches(g))
            tb = self.text(slide, text, x + d + 0.1, yy, tx_w + 0.04, nh, size=size, anchor='m', margin=0.02)
            yy += nh + gap
        return yy

    # ---------- column layout ----------
    def stack(self, slide, x, w, blocks, y0=None, y1=None, gap=0.1):
        """Stack content blocks down one column so the column ends exactly at the bottom margin.

        Each block is a dict with an optional 'header' plus ONE content key:
          bullets=[...]                       height fits the text (never boxed)
          text='...' (size=, bold=)           height fits the text
          takeaway='...'                      dotted takeaway box, height fits the text
          icons=[('globe', '...'), ...]      icon rows instead of bullets (see ICONS)
          metrics=[('Aggregate Value', '$15.2bn'), ...]  key metrics table, two pairs per row
          stats=[('$15.2bn', 'aggregate value'), ...]   big numbers with labels, no boxes
          timeline=[('2010', 'Founded in **Zurich**'), ...]   timeline, height fits its text
          boxes=['AV: $6.4bn', ...], per_row=2  dashed stat boxes, 0.44" per row
          table=dict(header=[...], rows=[[...]], col_widths=[...])   rows stretch to fill if flex
          chart=dict(kind=..., categories=..., series=..., **chart_kwargs)   flexible
          draw=callable(slide, x, y, w, h)    custom content, flexible
        Options per block: flex (share of leftover height, default 1 for chart/draw/table, 0 otherwise),
        min_h (minimum content height), h (fixed content height).
        Prints a warning when the column is overfull or when fixed content leaves a gap: fill gaps
        with more substance (another bullet, a callout, a stat box, a bigger chart), never with space.
        Returns the list of content rectangles (x, y, w, h)."""
        y0 = self.cur_top if y0 is None else y0
        y1 = self.bottom if y1 is None else y1
        plan = []
        for b in blocks:
            hh = 0.37 if b.get('header') else 0.0
            if 'h' in b:
                need, flex = b['h'], b.get('flex', 0)
            elif 'bullets' in b:
                need = self.bullets_height(b['bullets'], w, b.get('size')) + 0.03   # slack before the next header
                if b.get('boxed'):
                    print('[stack] dotted boxes are for callouts only; drawing these bullets without a frame.')
                flex = b.get('flex', 0)
            elif 'text' in b:
                need, flex = self.text_height(b['text'], w, b.get('size'), b.get('bold', False)), b.get('flex', 0)
            elif 'takeaway' in b:
                need, flex = self.text_height(b['takeaway'], w - 0.12, b.get('size'), margin=0.06) + 0.04, b.get('flex', 0)
            elif 'icons' in b:
                need, flex = self.icons_height(b['icons'], w, b.get('size')), b.get('flex', 0)
            elif 'stats' in b:
                need, flex = self.stats_height(b['stats'], w, b.get('per_row')), b.get('flex', 0)
            elif 'metrics' in b:
                need, flex = self.metrics_height(b['metrics'], b.get('per_row', 2)), b.get('flex', 0)
            elif 'timeline' in b:
                need, flex = self.timeline_height(b['timeline'], w, b.get('style')), b.get('flex', 0)
            elif 'boxes' in b:
                per = b.get('per_row', 2)
                need, flex = 0.44 * -(-len(b['boxes']) // per) - 0.04, b.get('flex', 0)
            elif 'table' in b:
                t = b['table']
                nrows = len(t['rows']) + (1 if t.get('header') else 0)
                need, flex = nrows * t.get('row_h', 0.24) + 0.05, b.get('flex', 1)
            else:
                need, flex = b.get('min_h', 1.2), b.get('flex', 1)
            need = max(need, b.get('min_h', 0))
            plan.append([b, hh, need, flex])
        total = sum(hh + need for _, hh, need, _ in plan) + gap * (len(plan) - 1)
        spare = (y1 - y0) - total
        flex_total = sum(f for *_, f in plan)
        if spare < -0.02:
            print(f'[stack] slide {len(self.prs.slides) - len(self._template_ids)}: column at x={x:.2f} is '
                  f'{-spare:.2f}" overfull. Cut words or shrink a chart.')
        elif spare > 0.15 and flex_total == 0:
            print(f'[stack] slide {len(self.prs.slides) - len(self._template_ids)}: column at x={x:.2f} leaves '
                  f'{spare:.2f}" empty. Add substance (bullet, callout, stat box) or a flexible chart block.')
        rects, y = [], y0
        for b, hh, need, flex in plan:
            ch = need + (spare * flex / flex_total if flex_total and spare > 0 else 0)
            if b.get('header'):
                cy = self.header(slide, b['header'], x, y, w)
            else:
                cy = y
            cy -= 0.0
            if 'bullets' in b:
                self.bullets(slide, b['bullets'], x, cy, w, ch, size=b.get('size'))
            elif 'text' in b:
                self.text(slide, b['text'], x, cy, w, ch, size=b.get('size'), bold=b.get('bold'),
                          align=b.get('align', 'l'))
            elif 'timeline' in b:
                self.timeline(slide, x, cy, w, ch, b['timeline'], style=b.get('style'))
            elif 'metrics' in b:    # compact two-pair key metrics table
                self.metrics_table(slide, b['metrics'], x, cy + 0.02, w, per_row=b.get('per_row', 2))
            elif 'stats' in b:      # big numbers with labels, no boxes
                self.stat_row(slide, b['stats'], x, cy + 0.02, w, ch - 0.02, per_row=b.get('per_row'))
            elif 'icons' in b:      # icon rows in place of bullets
                self.icon_list(slide, b['icons'], x, cy + 0.02, w, ch - 0.02, size=b.get('size'))
            elif 'takeaway' in b:   # dotted takeaway box under or beside a chart
                self.box(slide, b['takeaway'], x, cy, w, ch, style='dashed', size=b.get('size'))
            elif 'boxes' in b:
                per = b.get('per_row', 2); gx = 0.3 if per == 2 else 0.15
                bw = (w - gx * (per - 1)) / per
                rows_n = -(-len(b['boxes']) // per)
                pitch = ch / rows_n
                for i, t in enumerate(b['boxes']):
                    self.box(slide, t, x + (i % per) * (bw + gx), cy + (i // per) * pitch, bw,
                             min(0.4, pitch - 0.06), style=b.get('style', 'dashed'), bold=True)
            elif 'table' in b:
                t = dict(b['table'])
                nrows = len(t['rows']) + (1 if t.get('header') else 0)
                t.setdefault('row_h', 0.24)
                if flex:
                    t['row_h'] = min(0.3, (ch - 0.05) / nrows)
                    if (ch - 0.05) / nrows > 0.33:
                        print(f'[stack] slide {len(self.prs.slides) - len(self._template_ids)}: table at x={x:.2f} would need '
                              f'rows over 0.3" to fill its space; add a row or two of useful metrics instead.')
                self.table(slide, t.pop('header', None), t.pop('rows'), x, cy + 0.05, w, **t)
            elif 'chart' in b:
                c = dict(b['chart'])
                self.chart(slide, c.pop('kind'), c.pop('categories'), c.pop('series'), x, cy, w, ch, **c)
            elif 'draw' in b:
                b['draw'](slide, x, cy, w, ch)
            rects.append((x, cy, w, ch))
            y = cy + ch + gap
        return rects

    def timeline_height(self, items, w, style=None):
        """Height a timeline needs: with logos about 1.9"; without, one date line plus the tallest description."""
        items = [dict(date=i[0], text=i[1] if len(i) > 1 else '', logo=i[2] if len(i) > 2 else None)
                 if isinstance(i, (tuple, list)) else dict(i) for i in items]
        st = style or self.p.get('timeline_style', 'line')
        if st in ('arrow_callouts', 'milestones'):
            bw, box_h = self._callout_box_size(items, w, st)
            return 2 * box_h + (0.9 if st == 'arrow_callouts' else 0.75)
        if st == 'arrow':
            size = self.sz['body']; pitch = w / len(items)
            lines = max(count_lines(it.get('text', ''), pitch - 0.1, self.font, size) for it in items)
            return 0.3 + 0.06 + lines * size * LINE_PITCH / 72 + 0.06 + (0.55 if any(it.get('logo') for it in items) else 0)
        if any(it.get('logo') for it in items):
            return 1.9
        size = self.sz['body']; pitch = w / len(items)
        lines = max(count_lines(it.get('text', '') if '**' in it.get('text', '') else f"**{it.get('text', '')}**",
                                pitch - 0.06, self.font, size) for it in items)
        return size * 1.25 / 72 + 0.25 + 0.13 + lines * size * 1.2 / 72 + 0.08

    def timeline(self, slide, x, y, w, h, items, color=None, style=None):
        """Timeline in the SIBC style: a thin horizontal line with short end caps, a dot for each
        event, and a short tick from each dot to its text and its logo. Text alternates above and
        below the line (date in italics, description in bold); a logo, if given, sits on the
        opposite side of the same dot.

        items: [('May 2018', 'Flutter **controlling acquisition** of FanDuel'), ...]
               or dicts: dict(date='May 2018', text='...', logo='fanduel.png', side='below')
        """
        col = color or self.pal['primary']
        items = [dict(date=i[0], text=i[1] if len(i) > 1 else '', logo=i[2] if len(i) > 2 else None)
                 if isinstance(i, (tuple, list)) else dict(i) for i in items]
        st = style or self.p.get('timeline_style', 'line')
        if st == 'arrow':
            return self._timeline_arrow(slide, x, y, w, h, items, col)
        if st in ('arrow_callouts', 'milestones'):
            return self._timeline_callouts(slide, x, y, w, h, items, col, st)
        n = len(items)
        size = self.sz['body']
        pitch = w / n
        ly = y + h / 2
        if not any(it.get('logo') for it in items):
            ly = y + size * 1.25 / 72 + 0.1 + 0.15    # one line of dates above, the rest below
        cap, tick, dot = 0.09, 0.1, 0.1
        def _line(x1, y1, x2, y2, wpt=1.5):
            ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
            _strip_style(ln); ln.line.color.rgb = _rgb(col); ln.line.width = Pt(wpt)
        _line(x, ly, x + w, ly)
        _line(x, ly - cap, x, ly + cap); _line(x + w, ly - cap, x + w, ly + cap)   # end caps
        has_logos = any(it.get('logo') for it in items)
        # text shares its side with the neighbors' logos, so it gets about one slot; with no logos
        # it can spread over the empty slots on its side
        tw = min(pitch * (1.18 if has_logos else 1.75), w)
        for i, it in enumerate(items):
            dx = x + pitch * (i + 0.5)
            if not has_logos and not it.get('side'):
                # no logos: use both sides of the line for every event (date above, text below)
                dt_tb = slide.shapes.add_textbox(Inches(dx - pitch / 2), Inches(y), Inches(pitch), Inches(ly - tick - dot / 2 - 0.03 - y))
                tf0 = dt_tb.text_frame; tf0.word_wrap = True; tf0.vertical_anchor = MSO_ANCHOR.BOTTOM
                for sd in ('left', 'right', 'top', 'bottom'): setattr(tf0, f'margin_{sd}', Inches(0.02))
                p0 = tf0.paragraphs[0]; p0.alignment = PP_ALIGN.CENTER
                _runs(p0, it.get('date', ''), self.font, size, col, True, True)
                _line(dx, ly - tick - dot / 2, dx, ly + tick + dot / 2, 1.0)
                dt = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(dx - dot / 2), Inches(ly - dot / 2), Inches(dot), Inches(dot))
                _strip_style(dt); dt.fill.solid(); dt.fill.fore_color.rgb = _rgb(col); dt.line.fill.background()
                tb = slide.shapes.add_textbox(Inches(dx - pitch / 2), Inches(ly + tick + dot / 2 + 0.03), Inches(pitch),
                                              Inches(y + h - (ly + tick + dot / 2 + 0.03)))
                tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.TOP
                for sd in ('left', 'right', 'top', 'bottom'): setattr(tf, f'margin_{sd}', Inches(0.02))
                p_ = tf.paragraphs[0]; p_.alignment = PP_ALIGN.CENTER
                _runs(p_, it['text'] if '**' in it.get('text', '') else f"**{it.get('text', '')}**", self.font, size, '000000')
                continue
            side = it.get('side') or ('below' if i % 2 == 0 else 'above')
            # ticks from the dot toward the text and the logo
            _line(dx, ly - tick - dot / 2, dx, ly + tick + dot / 2, 1.0)
            dt = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(dx - dot / 2), Inches(ly - dot / 2), Inches(dot), Inches(dot))
            _strip_style(dt); dt.fill.solid(); dt.fill.fore_color.rgb = _rgb(col); dt.line.fill.background()
            bx = min(max(dx - tw / 2, x), x + w - tw)
            paras = []
            if side == 'below':
                paras = [('d', it.get('date', ''))] + ([('t', it['text'])] if it.get('text') else [])
                ty, th, anchor = ly + tick + dot / 2 + 0.03, y + h - (ly + tick + dot / 2 + 0.03), MSO_ANCHOR.TOP
            else:
                paras = ([('t', it['text'])] if it.get('text') else []) + [('d', it.get('date', ''))]
                ty, th, anchor = y, ly - tick - dot / 2 - 0.03 - y, MSO_ANCHOR.BOTTOM
            tb = slide.shapes.add_textbox(Inches(bx), Inches(ty), Inches(tw), Inches(max(th, 0.2)))
            tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
            for sd in ('left', 'right', 'top', 'bottom'): setattr(tf, f'margin_{sd}', Inches(0.02))
            for k, (kind, t) in enumerate(paras):
                p_ = tf.paragraphs[0] if k == 0 else tf.add_paragraph(); p_.alignment = PP_ALIGN.CENTER
                if kind == 'd':
                    _runs(p_, t, self.font, size, '000000', None, True)          # date in italics
                else:
                    _runs(p_, t if '**' in t else f'**{t}**', self.font, size, '000000')   # bold description
            if it.get('logo'):
                from PIL import Image as _Im
                try:
                    iw, ih = _Im.open(it['logo']).size
                except Exception:
                    iw, ih = 3, 1
                box_h = (h / 2 - tick - dot / 2 - 0.12) * 0.8; box_w = pitch * 0.72
                sc = min(box_w / iw, box_h / ih)
                pw_, ph__ = iw * sc, ih * sc
                half = h / 2 - tick - dot / 2 - 0.05
                py_ = (ly + tick + dot / 2 + 0.05 + (half - ph__) / 2) if side == 'above' \
                    else (ly - tick - dot / 2 - 0.05 - half + (half - ph__) / 2)
                slide.shapes.add_picture(it['logo'], Inches(dx - pw_ / 2), Inches(py_), Inches(pw_), Inches(ph__))
        return y + h

    TIMELINE_STYLES = ('line', 'arrow', 'arrow_callouts', 'milestones')

    def _callout_text(self, it, st):
        t = it.get('text', '')
        if it.get('title'):
            return f"**{it['title']}**: {t}" if st == 'arrow_callouts' else f"**{it['title']}**\n{t}"
        return t if '**' in t or st == 'milestones' else t

    def _callout_box_size(self, items, w, st):
        """Box width and the tallest box for the callout timelines (events alternate sides, so each
        box can span about two event slots)."""
        n = len(items)
        head = 0.4 if st == 'arrow_callouts' else 0.2
        slot = (w - head) / max((n + 1) // 2, 1)      # events alternate sides; each side splits the width evenly
        bw = min(slot - 0.12, 2.8)
        size = self.sz['body']
        extra = (size * 1.2 / 72 + 0.04) if st == 'milestones' else 0   # date line inside the box's side
        box_h = max(self.text_height(self._callout_text(it, st), bw - 0.16, size, margin=0.07) + 0.06 for it in items)
        return bw, box_h + extra

    def _timeline_callouts(self, slide, x, y, w, h, items, col, st):
        """Two callout timelines from the reference decks. Events alternate below / above the band:
        'arrow_callouts' (Deck_vFF s8): a thick notched arrow in the brand color with the dates in white
        italic bold, dashed boxes ("Title: text") joined to their date by a short rule.
        'milestones' (Team Aray s7): a thin arrow line with a filled dot per event, the date on one side
        of the dot and a rounded dashed box (bold title over text) on the other."""
        n, size = len(items), self.sz['body']
        head = 0.4 if st == 'arrow_callouts' else 0.2
        pitch = (w - head) / n
        bw, box_h = self._callout_box_size(items, w, st)
        mid = y + h / 2
        n_side = {0: (n + 1) // 2, 1: n // 2}

        def slot_x(i):
            """Left edge of event i's box: its side's width split evenly, box centered in its slot and
            nudged toward its date (the date always stays inside the box's span)."""
            side, j = i % 2, i // 2
            sw = (w - head) / max(n_side[side], 1)
            cx = x + pitch * (i + 0.5)
            lo, hi = x + j * sw + 0.06, x + (j + 1) * sw - 0.06 - bw
            return min(max(cx - bw / 2, lo), max(hi, lo))
        db = self.p.get('dashed_box') or dict(dash='dash', width=1.5, color='000000')

        def dashed(shape_type, bx, by, bh, text):
            shp = slide.shapes.add_shape(shape_type, Inches(bx), Inches(by), Inches(bw), Inches(bh))
            _strip_style(shp); shp.fill.background()
            shp.line.color.rgb = _rgb(db['color'] if st == 'arrow_callouts' else col)
            shp.line.width = Pt(db['width'] if st == 'arrow_callouts' else 1.5)
            shp.line.dash_style = MSO_LINE_DASH_STYLE.DASH
            if shape_type == MSO_SHAPE.ROUNDED_RECTANGLE:
                shp.adjustments[0] = 0.12
            tf = shp.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.TOP
            for sd in ('left', 'right', 'top', 'bottom'): setattr(tf, f'margin_{sd}', Inches(0.07))
            for k, t in enumerate(str(text).split('\n')):
                p_ = tf.paragraphs[0] if k == 0 else tf.add_paragraph(); p_.alignment = PP_ALIGN.CENTER
                _runs(p_, t, self.font, size, '000000')

        def rule(x1, y1, x2, y2, wpt=1.5, c='000000'):
            ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
            _strip_style(ln); ln.line.color.rgb = _rgb(c); ln.line.width = Pt(wpt)

        if st == 'arrow_callouts':
            bh = 0.5
            band = slide.shapes.add_shape(MSO_SHAPE.NOTCHED_RIGHT_ARROW, Inches(x), Inches(mid - bh / 2 - 0.12),
                                          Inches(w), Inches(bh + 0.24))
            _strip_style(band); band.fill.solid(); band.fill.fore_color.rgb = _rgb(col); band.line.fill.background()
            band.adjustments[0] = bh / (bh + 0.24); band.adjustments[1] = 0.6
            gap = (h - bh - 2 * box_h) / 2       # connector length on each side
            for i, it in enumerate(items):
                cx = x + 0.15 + pitch * (i + 0.5)
                tb = self.text(slide, it.get('date', ''), cx - pitch / 2, mid - bh / 2, pitch, bh, size=size + 1,
                               bold=True, italic=True, color='FFFFFF', align='c', anchor='m', margin=0.02)
                bx = slot_x(i)
                if i % 2 == 0:   # below
                    rule(cx, mid + bh / 2, cx, mid + bh / 2 + gap)
                    dashed(MSO_SHAPE.RECTANGLE, bx, mid + bh / 2 + gap, box_h, self._callout_text(it, st))
                else:            # above
                    rule(cx, mid - bh / 2 - gap, cx, mid - bh / 2)
                    dashed(MSO_SHAPE.RECTANGLE, bx, mid - bh / 2 - gap - box_h, box_h, self._callout_text(it, st))
        else:
            dot = 0.22
            ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(mid), Inches(x + w), Inches(mid))
            _strip_style(ln); ln.line.color.rgb = _rgb(col); ln.line.width = Pt(4)
            etree.SubElement(ln.line._get_or_add_ln(), qn('a:tailEnd')).set('type', 'triangle')
            date_h = size * 1.2 / 72 + 0.04
            for i, it in enumerate(items):
                cx = x + pitch * (i + 0.5)
                d_ = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - dot / 2), Inches(mid - dot / 2), Inches(dot), Inches(dot))
                _strip_style(d_); d_.fill.solid(); d_.fill.fore_color.rgb = _rgb(self.pal.get('accent') or col)
                d_.line.color.rgb = _rgb('FFFFFF'); d_.line.width = Pt(1)
                bx = slot_x(i)
                above = i % 2 == 0
                # date sits between the dot and its own box, so it never collides with a neighbor's box
                dy = mid - dot / 2 - 0.02 - date_h if above else mid + dot / 2 + 0.02
                self.text(slide, it.get('date', ''), cx - pitch / 2, dy, pitch, date_h, size=size + 1, bold=True,
                          align='c', anchor='b' if above else 't', margin=0.0)
                bh_ = box_h - date_h
                by = dy - 0.04 - bh_ if above else dy + date_h + 0.04
                dashed(MSO_SHAPE.ROUNDED_RECTANGLE, bx, by, bh_, self._callout_text(it, st))
        return y + h

    def _timeline_arrow(self, slide, x, y, w, h, items, col):
        """Crocadialed style: a filled arrow band in the brand color with the dates in white, each
        event's description centered under its date, logos (if given) under the text."""
        n, size = len(items), self.sz['body']
        pitch = w / n
        band = slide.shapes.add_shape(MSO_SHAPE.PENTAGON, Inches(x), Inches(y), Inches(w), Inches(0.3))
        _strip_style(band); band.fill.solid(); band.fill.fore_color.rgb = _rgb(col); band.line.fill.background()
        band.adjustments[0] = 0.35
        has_logos = any(it.get('logo') for it in items)
        for i, it in enumerate(items):
            cx = x + pitch * i
            self.text(slide, it.get('date', ''), cx, y, pitch, 0.3, size=size, bold=True, color='FFFFFF', align='c',
                      anchor='m', margin=0.02)
            text_h = max(h - 0.36 - (0.55 if has_logos else 0), 0.25)
            if it.get('text'):
                self.text(slide, it['text'], cx + 0.03, y + 0.36, pitch - 0.06, text_h, size=size, align='c', margin=0.02)
            if it.get('logo'):
                from PIL import Image as _Im
                try:
                    iw, ih = _Im.open(it['logo']).size
                except Exception:
                    iw, ih = 3, 1
                sc = min((pitch * 0.7) / iw, 0.5 / ih)
                slide.shapes.add_picture(it['logo'], Inches(cx + (pitch - iw * sc) / 2), Inches(y + h - 0.52),
                                         Inches(iw * sc), Inches(ih * sc))
        return y + h

    def chart_with_callouts(self, slide, x, y, w, h, chart, callouts, split=None, style='dashed', callout_w=None):
        """A chart with a column of compact dotted callouts beside it. Each callout is sized to its
        text (not stretched), the group is centered on the chart, and the chart gets the rest of
        the width. chart: dict(kind=..., categories=..., series=..., **kwargs)"""
        c = dict(chart)
        size = self.sz['body']
        if callout_w is None:
            longest = max(text_width(t.replace('**', ''), self.font, size) for t in callouts)
            callout_w = min(max(1.25, longest / 2.6 + 0.2), w * 0.36)   # about 2 to 4 lines each
        if split is not None:
            callout_w = w * (1 - split) - 0.08
        hs = [self.text_height(t, callout_w - 0.12, size, margin=0.06) + 0.08 for t in callouts]
        gap = 0.12
        total = sum(hs) + gap * (len(hs) - 1)
        if total > h:
            gap = max(0.05, (h - sum(hs)) / max(len(hs) - 1, 1))
            total = sum(hs) + gap * (len(hs) - 1)
        chart_w = w - callout_w - 0.1
        self.chart(slide, c.pop('kind'), c.pop('categories'), c.pop('series'), x, y, chart_w, h, **c)
        cx = x + w - callout_w
        yy = y + max(0, (h - total) / 2)
        for t, bh in zip(callouts, hs):
            self.box(slide, t, cx, yy, callout_w, bh, style=style, size=size)
            yy += bh + gap

    def summary_rows(self, slide, rows, x=None, y=None, w=None, h=None, label_w=1.7, size=None):
        """Executive summary: a filled label box per row with bullets beside it, rows sized to their
        text and stretched together so the block ends at the bottom margin.
        rows: [('Company Overview', ['...', '...']), ...]"""
        x = self.left if x is None else x; y = self.cur_top if y is None else y
        w = self.width if w is None else w; h = (self.bottom - y) if h is None else h
        bw = w - label_w - 0.12; gap = 0.08
        size = size or self.sz['body']; sp = 6
        bsa = self.bullet_space_after
        for size_try, sp_try in ((size, bsa), (size, min(bsa, 3)), (max(size - 1, 8), min(bsa, 3))):   # tighten, then 9pt
            need = [max(self.bullets_height(b, bw, size_try, sp_try), 0.5) for _, b in rows]
            spare = h - sum(need) - gap * (len(rows) - 1)
            size, sp = size_try, sp_try
            if spare >= -0.02: break
        if spare < -0.02:
            print(f'[summary_rows] {-spare:.2f}" overfull even at {size}pt. Cut words or drop a bullet.')
        extra = max(spare, 0) / len(rows)
        yy = y
        for (label, pts), nd in zip(rows, need):
            rh = nd + extra
            self.box(slide, label, x, yy, label_w, rh, style='fill', bold=True, size=size or self.sz['body'])
            tb = self.bullets(slide, pts, x + label_w + 0.12, yy, bw, rh, size=size, space_after=sp)
            tb.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            yy += rh + gap
        if spare > 0.6:
            print(f'[summary_rows] {spare:.2f}" of padding spread across rows. Add a bullet to the thinnest rows.')

    # ---------- charts ----------
    def chart(self, slide, kind, categories, series, x, y, w, h, name=None, number_format=None,
              legend=None, colors=None, line_series=None, line_format='0.0%', stacked=False,
              shade_estimates=None, y_axis=None, label_size=None, gap_width=None, hidden_series=None,
              point_labels=None, axis_min=None, axis_max=None, growth=None, cagr=None, divider_after=None,
              center_text=None, pie_show='value', cagr_arrows=True, line_color=None, pie_labels=None):
        """Native, editable PowerPoint chart (data lives in an embedded Excel sheet) plus a matching
        sheet in the Excel chart book written at save().

        kind: 'bar' (vertical columns), 'hbar' (horizontal bars), 'line', 'doughnut', 'pie'
        series: {'Revenue': [..], 'EBITDA': [..]} (ordered)
        line_series: names of series to draw as a line on a secondary axis (bar + line combo)
        """
        cfg = self.p['chart']
        number_format = number_format or cfg.get('number_format', '#,##0.0')
        shade = cfg.get('shade_estimates', True) if shade_estimates is None else shade_estimates
        y_axis = cfg.get('y_axis', False) if y_axis is None else y_axis
        colors = colors or self.pal['series']
        line_series = line_series or []
        hidden_series = hidden_series or []   # invisible spacer series (football fields, waterfalls)
        point_labels = point_labels or {}     # {series: [custom label per point]}
        bar_names = [n for n in series if n not in line_series]

        if kind in ('doughnut', 'pie'):
            labels = pie_labels or self.p.get('pie_labels', {}).get(kind) or ('legend' if kind == 'doughnut' else 'outside')
            fmt_ = number_format if number_format != cfg.get('number_format') else None
            if labels == 'legend':
                return self._pie_legend(slide, kind, categories, list(series.values())[0], x, y, w, h, name=name,
                                        colors=colors, fmt=fmt_, label_size=label_size, center_text=center_text)
            return self._pie(slide, kind, categories, list(series.values())[0], x, y, w, h, name=name,
                             colors=colors, fmt=fmt_, label_size=label_size, center_text=center_text, show=pie_show)
        if gap_width is None:
            gap_width = 120 if len(bar_names) > 1 and not stacked else (150 if line_series else 100)
        cd = CategoryChartData(number_format=number_format)
        cd.categories = categories
        for n in bar_names + list(line_series):
            cd.add_series(n, series[n], number_format=line_format if n in line_series else number_format)
        ctype = {
            'bar': XL_CHART_TYPE.COLUMN_STACKED if stacked else XL_CHART_TYPE.COLUMN_CLUSTERED,
            'hbar': XL_CHART_TYPE.BAR_STACKED if stacked else XL_CHART_TYPE.BAR_CLUSTERED,
            'line': XL_CHART_TYPE.LINE,
            'doughnut': XL_CHART_TYPE.DOUGHNUT,
            'pie': XL_CHART_TYPE.PIE,
        }[kind]
        gf = slide.shapes.add_chart(ctype, Inches(x), Inches(y), Inches(w), Inches(h), cd)
        ch = gf.chart
        ch.has_title = False
        ch.font.name = self.font
        ch.font.size = Pt(label_size or self.sz['chart'])
        ch.font.color.rgb = _rgb('000000')
        plot = ch.plots[0]

        if True:
            if kind in ('bar', 'hbar'):
                plot.gap_width = gap_width
                plot.overlap = 100 if stacked else (-27 if len(bar_names) > 1 else 0)
            vis = [n for n in series if n not in hidden_series]
            for i, ser in enumerate(plot.series):
                sname = list(series)[i] if i < len(series) else ''
                col = colors[vis.index(sname) % len(colors)] if sname in vis else colors[0]
                if sname in hidden_series:
                    ser.format.fill.background(); ser.format.line.fill.background()
                    continue
                if kind == 'line':
                    ser.format.line.color.rgb = _rgb(col); ser.format.line.width = Pt(2.25)
                    ser.smooth = False
                    from pptx.enum.chart import XL_MARKER_STYLE
                    ser.marker.style = XL_MARKER_STYLE.NONE
                else:
                    ser.format.fill.solid(); ser.format.fill.fore_color.rgb = _rgb(col)
                    ser.format.line.fill.background()   # no bar outlines
                    if shade and not stacked and len(bar_names) == 1:   # paired Street/Mgmt bars stay solid
                        ecol = self.estimate_color(col)
                        for j, c in enumerate(categories):
                            if str(c).strip().upper().endswith('E'):
                                pt = ser.points[j]   # estimates: a solid, slightly different shade (v1.1)
                                pt.format.fill.solid(); pt.format.fill.fore_color.rgb = _rgb(ecol)
            plot.has_data_labels = True
            dl = plot.data_labels
            dl.number_format = number_format; dl.number_format_is_linked = False
            dl.font.size = Pt(label_size or self.sz['chart']); dl.font.bold = False
            dl.font.color.rgb = _rgb('FFFFFF' if stacked else '000000')
            dl.position = (XL_LABEL_POSITION.CENTER if stacked else
                           XL_LABEL_POSITION.ABOVE if kind == 'line' else XL_LABEL_POSITION.OUTSIDE_END)
            for i, ser in enumerate(plot.series):
                sname = list(series)[i] if i < len(series) else ''
                if sname in hidden_series:
                    dls = ser._element.get_or_add_dLbls()
                    for tag in list(dls): dls.remove(tag)
                    etree.SubElement(dls, qn('c:delete')).set('val', '1')
                for j, lab in enumerate(point_labels.get(sname, [])):
                    if lab is None: continue
                    dlab = ser.points[j].data_label
                    dlab.has_text_frame = True
                    dlab.text_frame.text = str(lab)
                    for r in dlab.text_frame.paragraphs[0].runs:
                        r.font.size = Pt(label_size or self.sz['chart']); r.font.name = self.font
                        r.font.color.rgb = _rgb('FFFFFF' if stacked else '000000'); r.font.bold = True
            if stacked and not hidden_series:   # no labels on slivers too thin to read (Crocs FCF chart)
                tot = [sum(abs(series[nm][j] or 0) for nm in bar_names) for j in range(len(categories))]
                big_ = max(tot) if tot else 0
                for i, ser in enumerate(plot.series):
                    vals_ = series[list(series)[i]]
                    if not any(v is not None and abs(v) < 0.12 * big_ for v in vals_):
                        continue
                    sdl = ser.data_labels   # series-level labels must repeat the chart-level settings
                    sdl.show_value = True; sdl.number_format = number_format; sdl.number_format_is_linked = False
                    sdl.position = XL_LABEL_POSITION.CENTER
                    sdl.font.size = Pt(label_size or self.sz['chart']); sdl.font.color.rgb = _rgb('FFFFFF')
                    for j, v in enumerate(vals_):
                        if v is not None and abs(v) < 0.12 * big_:
                            dls = ser._element.get_or_add_dLbls()
                            dLbl = dls._insert_dLbl_in_sequence(j) if hasattr(dls, '_insert_dLbl_in_sequence') else None
                            if dLbl is None:
                                dLbl = etree.Element(qn('c:dLbl'))
                                etree.SubElement(dLbl, qn('c:idx')).set('val', str(j))
                                dls.insert(0, dLbl)
                            for c_ in list(dLbl):
                                if c_.tag != qn('c:idx'): dLbl.remove(c_)
                            etree.SubElement(dLbl, qn('c:delete')).set('val', '1')
            va, ca = ch.value_axis, ch.category_axis
            if axis_min is not None: va.minimum_scale = axis_min
            if axis_max is not None: va.maximum_scale = axis_max
            va.has_major_gridlines = bool(cfg.get('gridlines', False))
            va.has_minor_gridlines = False
            ca.has_major_gridlines = False
            ca.major_tick_mark = XL_TICK_MARK.NONE
            ca.tick_labels.font.size = Pt(label_size or self.sz['chart'])
            ca.format.line.color.rgb = _rgb('000000'); ca.format.line.width = Pt(0.75)
            ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
            if y_axis:
                va.visible = True
                va.tick_labels.number_format = number_format; va.tick_labels.number_format_is_linked = False
                va.format.line.fill.background()
                va.major_tick_mark = XL_TICK_MARK.NONE
                vals = [v for sv in series.values() for v in sv if v is not None and not isinstance(sv, str)]
                if vals and not stacked:
                    hi = max(vals); lo = min(0, min(vals))
                    step = _nice_step((hi - lo) / max(cfg.get('y_ticks', 6) - 1, 1))
                    va.major_unit = step
                    va.maximum_scale = step * (int(hi / step) + 1)
            else:
                va.visible = False
            n_series = len([n for n in series if n not in hidden_series])
            show_leg = (n_series > 1) if legend is None else legend
            ch.has_legend = show_leg
            if show_leg:
                ch.legend.position = XL_LEGEND_POSITION.BOTTOM
                ch.legend.include_in_layout = False
                ch.legend.font.size = Pt(label_size or self.sz['chart'])
            if line_series:
                self._combo_style(slide, ch, categories, series, bar_names, line_series, x, y, w, h, colors,
                                  number_format, line_format, label_size or self.sz['chart'], gap_width,
                                  cagr_arrows, line_color, legend)
        if (kind in ('bar', 'line') and not line_series and not hidden_series and not (growth or cagr or divider_after is not None)
                and not y_axis and not point_labels):
            # fill the section: plot from the top edge down to the category labels (and legend)
            ch_ = gf.chart
            leg_h = 0.3 if ch_.has_legend else 0
            ph_ = 1 - 0.02 - (0.26 + leg_h) / h
            self._manual_plot(ch_, 0.01, 0.02, 0.98, max(ph_, 0.4))
            vals_ = [v for nm in bar_names for v in series[nm] if v is not None]
            if vals_ and kind == 'bar' and axis_max is None:
                hi_ = (max(sum((series[nm][j] or 0) for nm in bar_names if (series[nm][j] or 0) > 0) for j in range(len(categories)))
                       if stacked else max(vals_))
                lo_ = min(0, min(vals_))
                if hi_ > 0:
                    gf.chart.value_axis.maximum_scale = hi_ * 1.12      # just enough room for the labels
                    gf.chart.value_axis.minimum_scale = lo_ * 1.15 if lo_ < 0 else 0
        if kind == 'bar' and (growth or cagr or divider_after is not None):
            self._bar_annotations(slide, gf.chart, categories, series, bar_names, x, y, w, h, colors,
                                  gap_width, growth or {}, cagr or {}, divider_after, stacked)
        self.charts.append(dict(slide=len(self.prs.slides) - len(self._template_ids), name=name or f'Chart {len(self.charts) + 1}', kind=kind,
                                categories=list(categories), series={k: list(v) for k, v in series.items()},
                                line_series=list(line_series), number_format=number_format, colors=colors,
                                stacked=stacked))
        return gf

    def _combo_style(self, slide, ch, categories, series, bar_names, line_series, x, y, w, h, colors,
                     number_format, line_format, size, gap, cagr_arrows, line_color, legend):
        """Revenue + margin combo in the SIBC reference style: value axis on the left and margin axis on
        the right (zero shown as a dash), no data labels, a thick gray margin line running through the
        bars, actual bars solid and estimate bars lighter, and CAGR arrows over the actual and the
        estimate years."""
        import math
        plot = ch.plots[0]
        plot.has_data_labels = False
        bars = [max((series[nm][j] or 0) for nm in bar_names) for j in range(len(categories))]
        margins = [series[line_series[0]][j] for j in range(len(categories))]
        n = len(categories)
        # --- CAGR segments: actual years, and estimates measured from the last actual year
        a_idx = [j for j, c in enumerate(categories) if str(c).strip().upper().endswith('A')]
        e_idx = [j for j, c in enumerate(categories) if str(c).strip().upper().endswith('E')]
        segs = []
        if cagr_arrows:
            def cagr(v0, v1, yrs): return (v1 / v0) ** (1 / yrs) - 1 if v0 and v1 and v0 > 0 and v1 > 0 and yrs > 0 else None
            custom = list(cagr_arrows) if isinstance(cagr_arrows, (list, tuple)) else None
            if len(a_idx) >= 2:
                g = cagr(bars[a_idx[0]], bars[a_idx[-1]], a_idx[-1] - a_idx[0])
                if g is not None: segs.append((a_idx[0], a_idx[-1], f'{g * 100:.1f}% CAGR', 'actual'))
            if len(e_idx) >= 2:
                base = a_idx[-1] if a_idx else e_idx[0]
                g = cagr(bars[base], bars[e_idx[-1]], e_idx[-1] - base)
                if g is not None: segs.append((e_idx[0], e_idx[-1], f'{g * 100:.1f}% CAGR', 'estimate'))
            if custom:
                segs = [(s0, s1, custom[k] if k < len(custom) else t, kind) for k, (s0, s1, t, kind) in enumerate(segs)]
        va = ch.value_axis
        base_fmt = number_format.split(';')[0]
        axis_fmt = f'{base_fmt};({base_fmt});"-"'
        top_bar = max(bars) if bars else 1
        right_w = text_width('100%', self.font, size) + 0.12
        leg_h = 0.3 if legend else 0
        py, ph_ = 0.03, 1 - 0.03 - (0.3 + leg_h) / h
        lab_h = self.sz['body'] * 1.2 / 72
        lift = 0.09
        import math

        def _geom(pmax, step):
            left_w = max(text_width(fmt_value(v, base_fmt), self.font, size) for v in (pmax, pmax - step)) + 0.12
            px, pw = left_w / w, 1 - (left_w + right_w) / w
            cw = w * pw / n
            X = lambda j: x + w * px + cw * (j + 0.5)
            Y = lambda v: y + h * (py + ph_ * (1 - v / pmax))
            return px, pw, cw, X, Y

        def _label_box(x0, y0, x1, y1, label):
            """Rotated label sitting right on top of the arrow: returns (cx, cy, tw, th, angle, top_y)."""
            dx_, dy_ = x1 - x0, y1 - y0
            L = max((dx_ ** 2 + dy_ ** 2) ** 0.5, 1e-6)
            ux, uy = dx_ / L, dy_ / L
            nx, ny = uy, -ux                                   # perpendicular, pointing up
            tw = text_width(label, self.font, self.sz['body']) + 0.12
            th = lab_h
            mx, my = (x0 + x1) / 2, (y0 + y1) / 2
            cx_, cy_ = mx + nx * (th / 2 + 0.035), my + ny * (th / 2 + 0.035)   # a hair of clearance above the arrow
            corners = [cy_ + sx_ * uy * tw / 2 + sy_ * ny * th / 2 for sx_ in (-1, 1) for sy_ in (-1, 1)]
            return cx_, cy_, tw, th, math.degrees(math.atan2(dy_, dx_)), min(corners)

        def _arrows(pmax, step):
            """Arrow endpoints per segment (bar center to bar center), or None if something won't fit."""
            px, pw, cw, X, Y = _geom(pmax, step)
            plot_top = y + h * py
            out = []
            for s0, s1, label, kind in segs:
                x0, x1 = X(s0), X(s1)
                y0, y1 = Y(bars[s0]) - lift, Y(bars[s1]) - lift
                for j in range(s0, s1 + 1):              # stay above every bar underneath
                    t = (X(j) - x0) / (x1 - x0) if x1 > x0 else 0
                    ly = y0 + (y1 - y0) * t
                    need = Y(bars[j]) - 0.08
                    if ly > need:
                        y0 -= ly - need; y1 -= ly - need
                top_y = _label_box(x0, y0, x1, y1, label)[5]
                if top_y < plot_top - 0.02 or min(y0, y1) < plot_top + 0.03:
                    return None
                out.append((x0, y0, x1, y1, label, kind))
            return out

        # --- primary (left) axis: as little headroom as the CAGR arrows allow (Crocs/reference: ~20%)
        import math
        def _step4(raw):   # axis steps like the reference chart: 1, 2, 2.5, 4, 5 x 10^n
            mag = 10 ** math.floor(math.log10(raw)) if raw > 0 else 1
            for m_ in (1, 2, 2.5, 4, 5, 10):
                if raw <= m_ * mag: return m_ * mag
            return 10 * mag
        head, arrows = 1.04, None
        for _ in range(40):
            step = _step4(top_bar * head / 4)
            pmax = step * math.ceil(top_bar * head / step)
            arrows = _arrows(pmax, step) if segs else []
            if arrows is not None: break
            head += 0.03
        px, pw, cw, X, Y = _geom(pmax, step)
        self._manual_plot(ch, px, py, pw, ph_)
        va.visible = True
        va.minimum_scale = 0; va.maximum_scale = pmax; va.major_unit = step
        va.tick_labels.number_format = axis_fmt; va.tick_labels.number_format_is_linked = False
        va.tick_labels.font.size = Pt(size)
        va.format.line.fill.background(); va.major_tick_mark = XL_TICK_MARK.NONE
        va.has_major_gridlines = False
        ca = ch.category_axis
        ca.format.line.fill.background()
        ch.has_legend = bool(legend)
        if legend:
            ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False
        # --- secondary (right) axis: the line runs through every bar tall enough to hold it
        mvals = [m for m in margins if m is not None]
        smax_need = max(mvals) * 1.08
        for j, m in enumerate(margins):
            if m is None or bars[j] <= 0 or bars[j] / pmax < 0.35: continue   # very short bars: line may pass over
            smax_need = max(smax_need, m / (0.9 * bars[j] / pmax))   # point within the top 10% of its bar at most
        # percent axis in round steps like the reference (10% steps up to 100%, 5% for low margins)
        sstep = 0.05 if smax_need <= 0.3 else (0.1 if smax_need <= 1.0 else _nice_step(smax_need / 6))
        smax = sstep * math.ceil(round(smax_need / sstep, 6))
        _to_combo(ch, len(bar_names), colors, line_format, size, smin=0, smax=smax, show_axis=True,
                  sec_step=sstep, line_color=line_color or 'A6A6A6')
        # --- CAGR arrows, bar center to bar center, with the label rotated to sit right on top
        for x0, y0, x1, y1, label, kind in arrows or []:
            col = colors[0] if kind == 'actual' else self.estimate_color(colors[0])
            ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x0), Inches(y0), Inches(x1), Inches(y1))
            _strip_style(ln); ln.line.color.rgb = _rgb(col); ln.line.width = Pt(1.5)
            tail = etree.SubElement(ln.line._get_or_add_ln(), qn('a:tailEnd')); tail.set('type', 'triangle')
            cx_, cy_, tw, th, ang, _ = _label_box(x0, y0, x1, y1, label)
            tb = self.text(slide, label, cx_ - tw / 2, cy_ - th / 2, tw, th, size=self.sz['body'], color=col,
                           align='c', anchor='m', margin=0.0)
            tb.text_frame.word_wrap = False
            tb.rotation = ang

    def _bar_annotations(self, slide, ch, categories, series, bar_names, x, y, w, h, colors, gap, growth, cagr,
                         divider_after, stacked):
        """Crocs slide 23 details: dashed rounded growth boxes over each bar, CAGR labels in series
        colors at the top left, and a dashed line between actuals and projections."""
        n_cat, n_ser = len(categories), (1 if stacked else len(bar_names))
        rows = len([k for k in growth if growth[k]])
        top_band = 0.3 * rows + (0.1 if rows else 0)
        px, pw = 0.02, 0.96
        leg_h = 0.28 if ch.has_legend else 0
        ph_ = (h - top_band - 0.25 - leg_h) / h
        py = top_band / h
        self._manual_plot(ch, px, py, pw, ph_)
        vals = [v for nm in bar_names for v in series[nm] if v is not None]
        va = ch.value_axis
        va.minimum_scale = min(0, min(vals)); va.maximum_scale = max(vals) * 1.18   # room for labels
        cw = w * pw / n_cat
        ovl = -0.27 if n_ser > 1 else 0.0
        bw = cw / (n_ser - (n_ser - 1) * ovl + gap / 100)
        def bar_cx(i, j):
            left = x + w * px + i * cw + (gap / 100) * bw / 2
            return left + j * bw * (1 - ovl) + bw / 2
        r = 0
        for j, nm in enumerate(bar_names):
            labs = growth.get(nm)
            if not labs: continue
            col = colors[j % len(colors)]
            by = y + 0.02 + r * 0.3
            for i, lab in enumerate(labs):
                if lab in (None, ''): continue
                bx_w = max(0.52, text_width(str(lab), self.font, self.sz['body'], True) + 0.16)
                shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(bar_cx(i, j if n_ser > 1 else 0) - bx_w / 2),
                                             Inches(by), Inches(bx_w), Inches(0.26))
                _strip_style(shp); shp.fill.background()
                shp.line.color.rgb = _rgb(col); shp.line.width = Pt(1.5); shp.line.dash_style = MSO_LINE_DASH_STYLE.DASH
                tf = shp.text_frame
                for side in ('left', 'right', 'top', 'bottom'): setattr(tf, f'margin_{side}', Inches(0.02))
                tf.vertical_anchor = MSO_ANCHOR.MIDDLE
                p_ = tf.paragraphs[0]; p_.alignment = PP_ALIGN.CENTER
                _runs(p_, str(lab), self.font, self.sz['body'], '000000', True)
            r += 1
        if cagr:
            lines = [(t, colors[bar_names.index(nm) % len(colors)] if nm in bar_names else '000000') for nm, t in cagr.items()]
            cw_ = max(text_width(t, self.font, self.sz['body'], True) for t, _ in lines) + 0.1
            first = min([i for nm in growth for i, v in enumerate(growth[nm] or []) if v not in (None, '')] or [n_cat])
            room = x + w * px + first * cw + (gap / 100) * bw / 2 - 0.3 - (x + w * px)
            if first < n_cat and cw_ > room + 0.25:
                print(f'[chart] CAGR text is {cw_:.2f}" wide but only {max(room, 0):.2f}" is free left of the first growth box; shorten it (e.g. "CAGR: 3.4%").')
            tb = slide.shapes.add_textbox(Inches(x + w * px), Inches(y + 0.02), Inches(cw_), Inches(0.2 * len(lines) + 0.05))
            tf = tb.text_frame; tf.word_wrap = True
            for side in ('left', 'right', 'top', 'bottom'): setattr(tf, f'margin_{side}', Inches(0.0))
            for k, (t, col) in enumerate(lines):
                p_ = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
                _runs(p_, t, self.font, self.sz['body'], col, True)
        if divider_after is not None:
            dx = x + w * px + (divider_after + 1) * cw
            ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(dx), Inches(y), Inches(dx), Inches(y + h * (py + ph_)))
            _strip_style(ln); ln.line.color.rgb = _rgb('7E91AC'); ln.line.width = Pt(1.5); ln.line.dash_style = MSO_LINE_DASH_STYLE.DASH

    def _pie(self, slide, kind, categories, values, x, y, w, h, name=None, colors=None, fmt=None,
             label_size=None, center_text=None, show='value'):
        """Pie or doughnut with labels outside each slice: category name in black, the value below it
        in bold in the slice's own color, white lines between slices, no legend. The chart and its
        labels are grouped so they move together."""
        colors = colors or self.pal['series']
        size = label_size or self.sz['body']
        total = sum(v for v in values if v) or 1
        if fmt is None:
            fmt = '0%' if all(0 <= v <= 1 for v in values) and abs(total - 1) < 0.02 else '#,##0'
        def val_txt(v):
            if show == 'percent': return fmt_value(v / total, '0%')
            if show == 'both': return f'{fmt_value(v, fmt)} ({fmt_value(v / total, "0%")})'
            return fmt_value(v, fmt)
        line_h = size * 1.2 / 72
        max_lw = min(1.2, w * 0.24)
        labs = []
        for c_, v in zip(categories, values):
            vt = val_txt(v)
            longest_word = max((text_width(wd, self.font, size) for wd in str(c_).split()), default=0)
            cw_ = min(max(max_lw, longest_word * 1.15 + 0.1),
                      max(text_width(str(c_), self.font, size), text_width(vt, self.font, size, True)) * 1.12 + 0.1)
            nl = count_lines(str(c_), cw_ - 0.04, self.font, size) + 1
            labs.append(dict(cat=str(c_), val=vt, w=cw_, h=nl * line_h + 0.04))
        import math
        def _layout(rot):
            acc, mids = 0.0, []
            for i in range(len(labs)):
                frac = (values[i] or 0) / total
                mids.append(rot + (acc + frac / 2) * 2 * math.pi); acc += frac
            tops = [l_['h'] for l_, m in zip(labs, mids) if math.cos(m) > 0.8]
            bots = [l_['h'] for l_, m in zip(labs, mids) if math.cos(m) < -0.8]
            rights = [l_['w'] for l_, m in zip(labs, mids) if math.sin(m) > 0.3]
            lefts = [l_['w'] for l_, m in zip(labs, mids) if math.sin(m) < -0.3]
            top_h = max(tops) if tops else 0; bot_h = max(bots) if bots else 0
            rw = max(rights) if rights else 0; lw = max(lefts) if lefts else 0
            D_h = h - top_h - bot_h - (0.16 if tops else 0) - (0.16 if bots else 0) - 0.04
            D_w = w - rw - lw - (0.16 if rights else 0) - (0.16 if lefts else 0) - 0.04
            return min(D_h, D_w), mids, tops, bots, rights, lefts, top_h, bot_h, rw, lw
        # rotate the pie to whichever start angle gives the biggest circle (labels go where there is room)
        best_rot, best = 0, None
        for deg in range(0, 360, 10):
            res = _layout(math.radians(deg))
            if best is None or res[0] > best[0] + 0.02:
                best_rot, best = deg, res
        D, mids, tops, bots, rights, lefts, top_h, bot_h, rw, lw = best
        for l_, m in zip(labs, mids): l_['mid'] = m
        D = max(0.8, D)
        # center the circle in the room its labels leave
        cx = x + lw + (0.16 if lefts else 0) + (w - lw - rw - (0.16 if lefts else 0) - (0.16 if rights else 0)) / 2
        cy = y + top_h + (0.16 if tops else 0) + (h - top_h - bot_h - (0.16 if tops else 0) - (0.16 if bots else 0)) / 2
        grp = slide.shapes.add_group_shape()
        cd = CategoryChartData(number_format=fmt)
        cd.categories = categories
        cd.add_series(name or 'Series 1', values, number_format=fmt)
        gf = grp.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT if kind == 'doughnut' else XL_CHART_TYPE.PIE,
                                  Inches(cx - D / 2), Inches(cy - D / 2), Inches(D), Inches(D), cd)
        ch = gf.chart
        ch.has_title = False; ch.has_legend = False
        ch.font.name = self.font; ch.font.size = Pt(size)
        plot = ch.plots[0]; plot.has_data_labels = False
        ser = plot.series[0]
        for i in range(len(categories)):
            pt = ser.points[i]
            pt.format.fill.solid(); pt.format.fill.fore_color.rgb = _rgb(colors[i % len(colors)])
            pt.format.line.color.rgb = _rgb('FFFFFF'); pt.format.line.width = Pt(1.5)
        if kind == 'doughnut':
            hole = ch._chartSpace.find('.//' + qn('c:holeSize'))
            if hole is not None: hole.set('val', '55')
        self._manual_plot(ch, 0.0, 0.0, 1.0, 1.0)
        fsa = plot._element.find(qn('c:firstSliceAng'))
        if fsa is None:
            fsa = etree.SubElement(plot._element, qn('c:firstSliceAng'))
            hole_el = plot._element.find(qn('c:holeSize'))
            if hole_el is not None: hole_el.addprevious(fsa)
        fsa.set('val', str(best_rot))
        # label positions: slices run clockwise from the start angle
        R = D / 2
        right, left = [], []
        for i, l_ in enumerate(labs):
            mid = l_['mid']
            sx, sy = math.sin(mid), -math.cos(mid)
            ax_, ay_ = cx + (R + 0.12) * sx, cy + (R + 0.12) * sy
            l_.update(ax=ax_, ay=ay_, sx=sx, sy=sy, color=colors[i % len(colors)])
            (right if sx >= 0 else left).append(l_)
        for side in (right, left):
            for l_ in side:
                if abs(l_['sx']) < 0.3:          # near the top or bottom: centered over/under the slice
                    l_['bx'] = l_['ax'] - l_['w'] / 2; l_['align'] = 'c'
                    l_['by'] = l_['ay'] - l_['h'] if l_['sy'] < 0 else l_['ay']
                else:
                    l_['bx'] = l_['ax'] if l_['sx'] > 0 else l_['ax'] - l_['w']
                    l_['align'] = 'l' if l_['sx'] > 0 else 'r'
                    l_['by'] = l_['ay'] - l_['h'] / 2
            side.sort(key=lambda l_: l_['by'])
            for k in range(1, len(side)):     # push overlapping labels apart
                prev, cur = side[k - 1], side[k]
                if cur['by'] < prev['by'] + prev['h'] + 0.02 and cur['bx'] < prev['bx'] + prev['w'] and prev['bx'] < cur['bx'] + cur['w']:
                    cur['by'] = prev['by'] + prev['h'] + 0.02
        GAP = 0.11   # minimum clear space between any label and the circle

        def _clear_circle(l_):
            # distance from the circle's center to the label box, pushed out until it clears R + GAP
            for _ in range(40):
                nx = min(max(cx, l_['bx']), l_['bx'] + l_['w']); ny = min(max(cy, l_['by']), l_['by'] + l_['h'])
                if ((nx - cx) ** 2 + (ny - cy) ** 2) ** 0.5 >= R + GAP:
                    return
                if l_['align'] == 'c':
                    l_['by'] += -0.03 if l_['sy'] < 0 else 0.03
                else:
                    l_['bx'] += 0.03 if l_['sx'] > 0 else -0.03
        for side in (right, left):   # keep every label inside the block
            over = max([l_['by'] + l_['h'] - (y + h) for l_ in side] + [0])
            for l_ in side: l_['by'] -= over
            for k in range(len(side)):
                side[k]['by'] = max(side[k]['by'], y if k == 0 else side[k - 1]['by'] + side[k - 1]['h'] + 0.02)
        for l_ in labs:
            _clear_circle(l_)
            l_['bx'] = min(max(l_['bx'], x), x + w - l_['w'])
            tb = grp.shapes.add_textbox(Inches(l_['bx']), Inches(l_['by']), Inches(l_['w']), Inches(l_['h']))
            tf = tb.text_frame; tf.word_wrap = True
            for side in ('left', 'right', 'top', 'bottom'): setattr(tf, f'margin_{side}', Inches(0.02))
            p1 = tf.paragraphs[0]; p1.alignment = ALIGN[l_['align']]
            _runs(p1, l_['cat'], self.font, size, '000000')
            p2 = tf.add_paragraph(); p2.alignment = ALIGN[l_['align']]
            _runs(p2, l_['val'], self.font, size, l_['color'], True)
        need_ct = center_text and kind == 'doughnut'
        ct_size = size
        if need_ct:
            # the text block must fit inside the hole's circle, not just its width
            r_hole = D * 0.55 / 2
            lines_ = str(center_text).split('\n')
            ct_size = None
            for sz_try in (size, size - 1, size - 2):
                th = len(lines_) * sz_try * 1.2 / 72
                if th / 2 >= r_hole - 0.04: continue
                chord = 2 * (max(r_hole ** 2 - (th / 2) ** 2, 0)) ** 0.5 - 0.1
                if max(text_width(t.replace('**', ''), self.font, sz_try, True) for t in lines_) <= chord:
                    ct_size = sz_try; break
            if ct_size is None:
                print(f'[pie] "{name}": center text does not fit inside the hole ({D:.2f}" chart); left out. Give the chart more room or shorten it.')
                need_ct = False
        if need_ct:
            tw = D * 0.55 * 0.92
            tb = grp.shapes.add_textbox(Inches(cx - tw / 2), Inches(cy - 0.3), Inches(tw), Inches(0.6))
            tf = tb.text_frame; tf.word_wrap = False; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            for side in ('left', 'right', 'top', 'bottom'): setattr(tf, f'margin_{side}', Inches(0.0))
            for k, t in enumerate(str(center_text).split('\n')):
                p_ = tf.paragraphs[0] if k == 0 else tf.add_paragraph(); p_.alignment = PP_ALIGN.CENTER
                _runs(p_, t, self.font, ct_size, '000000')
        self.charts.append(dict(slide=len(self.prs.slides) - len(self._template_ids), name=name or f'Chart {len(self.charts) + 1}',
                                kind=kind, categories=list(categories), series={name or 'Series 1': list(values)},
                                line_series=[], number_format=fmt, colors=colors, stacked=False))
        return gf

    def _pie_legend(self, slide, kind, categories, values, x, y, w, h, name=None, colors=None, fmt=None,
                    label_size=None, center_text=None):
        """Doughnut or pie the way the Crocadialed and Deck_vFF overviews draw it: a legend on the
        left (colored square + category), percentages inside the slices in white, an optional
        total in the hole, and the circle as tall as the block allows. Grouped so it moves as one."""
        colors = colors or self.pal['series']
        size = label_size or self.sz['chart']
        total = sum(v for v in values if v) or 1
        leg_w = min(max(text_width(str(c), self.font, size) for c in categories) + 0.3, w * 0.42)
        D = max(0.8, min(h - 0.04, w - leg_w - 0.12))
        grp = slide.shapes.add_group_shape()
        # circle sits just right of the legend (as in Crocadialed s6), not floating in the middle
        cx, cy = x + leg_w + 0.12 + D / 2, y + h / 2
        cd = CategoryChartData(number_format='0%')
        cd.categories = categories
        cd.add_series(name or 'Series 1', values, number_format=fmt or '#,##0.0')
        gf = grp.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT if kind == 'doughnut' else XL_CHART_TYPE.PIE,
                                  Inches(cx - D / 2), Inches(cy - D / 2), Inches(D), Inches(D), cd)
        ch = gf.chart
        ch.has_title = False; ch.has_legend = False
        ch.font.name = self.font; ch.font.size = Pt(size)
        plot = ch.plots[0]
        ser = plot.series[0]
        for i in range(len(categories)):
            pt = ser.points[i]
            pt.format.fill.solid(); pt.format.fill.fore_color.rgb = _rgb(colors[i % len(colors)])
            pt.format.line.color.rgb = _rgb('FFFFFF'); pt.format.line.width = Pt(1.5)
        if kind == 'doughnut':
            hole = ch._chartSpace.find('.//' + qn('c:holeSize'))
            if hole is not None: hole.set('val', '50')
        self._manual_plot(ch, 0.0, 0.0, 1.0, 1.0)
        dl = ser.data_labels   # series-level, so hiding a sliver's label doesn't reset the others
        dl.show_value = False; dl.show_percentage = True; dl.show_category_name = False
        dl.number_format = '0%'; dl.number_format_is_linked = False
        dl.font.size = Pt(size); dl.font.bold = True; dl.font.color.rgb = _rgb('FFFFFF')
        dls = ser._element.get_or_add_dLbls()
        for j in reversed(range(len(values))):   # slivers too thin to hold a label
            v = values[j]
            if not v or v / total < 0.05:
                dLbl = etree.Element(qn('c:dLbl'))
                etree.SubElement(dLbl, qn('c:idx')).set('val', str(j))
                etree.SubElement(dLbl, qn('c:delete')).set('val', '1')
                dls.insert(0, dLbl)
        # legend: one row per category, colored square in the slice color
        row_h = size * 1.6 / 72
        lh = row_h * len(categories)
        tb = grp.shapes.add_textbox(Inches(x), Inches(cy - lh / 2), Inches(leg_w), Inches(lh))
        tf = tb.text_frame; tf.word_wrap = True
        for sd in ('left', 'right', 'top', 'bottom'): setattr(tf, f'margin_{sd}', Inches(0.0))
        for i, c_ in enumerate(categories):
            p_ = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p_.space_after = Pt(size * 0.6)
            _runs(p_, '\u25A0 ', self.font, size, colors[i % len(colors)])
            _runs(p_, str(c_), self.font, size, '000000')
        if center_text and kind == 'doughnut':
            r_hole = D * 0.50 / 2
            lines_ = str(center_text).split('\n')
            ct = None
            for sz_try in (size + 1, size, size - 1):
                th = len(lines_) * sz_try * 1.2 / 72
                if th / 2 >= r_hole - 0.03: continue
                chord = 2 * (max(r_hole ** 2 - (th / 2) ** 2, 0)) ** 0.5 - 0.08
                if max(text_width(t_.replace('**', ''), self.font, sz_try, True) for t_ in lines_) <= chord:
                    ct = sz_try; break
            if ct is None:
                print(f'[pie] "{name}": center text does not fit inside the hole ({D:.2f}" chart); left out. Give the chart more room or shorten it.')
            else:
                tw_ = D * 0.5
                tb = grp.shapes.add_textbox(Inches(cx - tw_ / 2), Inches(cy - 0.3), Inches(tw_), Inches(0.6))
                tf = tb.text_frame; tf.word_wrap = False; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
                for sd in ('left', 'right', 'top', 'bottom'): setattr(tf, f'margin_{sd}', Inches(0.0))
                for k, t_ in enumerate(lines_):
                    p_ = tf.paragraphs[0] if k == 0 else tf.add_paragraph(); p_.alignment = PP_ALIGN.CENTER
                    _runs(p_, t_, self.font, ct, '000000')
        self.charts.append(dict(slide=len(self.prs.slides) - len(self._template_ids), name=name or f'Chart {len(self.charts) + 1}',
                                kind=kind, categories=list(categories), series={name or 'Series 1': list(values)},
                                line_series=[], number_format=fmt or '0%', colors=colors, stacked=False))
        return gf

    def football_field(self, slide, rows, x, y, w, h, current=None, target=None, current_label='Current Price',
                       target_label='Target Price', name='Football Field', fmt='$#,##0.0', band=True,
                       label_w=None, side_w=None, case_colors=None, titles=None):
        """Valuation summary / football field, filling the whole rect (x, y, w, h).

        rows: list of dicts, top to bottom:
            dict(method='Comparable Companies', case='Street', low=17.4, high=22.2,
                 note='AV/EBITDA 9.4x-11.6x NTM EBITDA of $198.9', comment='EV/LTM EBITDA 12.5x-18.3x')
          (tuples (method, low, high) also work). Consecutive rows with the same method form a group:
          the method name is printed once in bold, each row shows its case and note in small text.
        Bars are colored by case (first case primary, second secondary, no case gray).
        Right column: a legend of cases if there are 2+, else the per-method comments if given.
        band=True draws the Morgan Stanley style gray title band; band=False uses section headers
        (Goldman style: Methodology | Valuation Range | Comments).
        current / target: dashed reference lines with label boxes above the bars."""
        R = [dict(method=r[0], low=r[1], high=r[2]) if isinstance(r, (tuple, list)) else dict(r) for r in rows]
        n = len(R)
        cases = []
        for r in R:
            if r.get('case') and r['case'] not in cases: cases.append(r['case'])
        pal = case_colors or {}
        auto = [self.pal['primary'], self.pal['secondary'], self.pal.get('accent', '1D4FA3')]
        for i, c_ in enumerate(cases): pal.setdefault(c_, auto[i % 3])
        colors = [r.get('color') or pal.get(r.get('case'), 'A9B0B1' if cases else self.pal['primary']) for r in R]
        has_comments = any(r.get('comment') for r in R)
        right_kind = ('legend+comments' if has_comments else 'legend') if len(cases) > 1 else ('comments' if has_comments else None)
        label_w = label_w or w * 0.30
        side_w = side_w if side_w is not None else (w * 0.14 if right_kind == 'legend' else w * 0.22 if right_kind else 0)
        chart_x = x + label_w
        chart_w = w - label_w - (side_w + 0.1 if side_w else 0)
        tt = titles or ['Valuation Methodology', 'Implied Share Price', 'Legend' if right_kind and right_kind.startswith('legend') else 'Comments']
        if band:
            bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(0.3))
            _strip_style(bar); bar.fill.solid(); bar.fill.fore_color.rgb = _rgb('D9D9D9')
            bar.line.color.rgb = _rgb('7F7F7F'); bar.line.width = Pt(0.75)
            self.text(slide, tt[0], x + 0.05, y, label_w, 0.3, size=self.sz['header'], bold=True, anchor='m')
            self.text(slide, tt[1], chart_x, y, chart_w, 0.3, size=self.sz['header'], bold=True, anchor='m', align='c')
            if side_w: self.text(slide, tt[2], x + w - side_w, y, side_w, 0.3, size=self.sz['header'], bold=True, anchor='m', align='c')
            top = y + 0.4
        else:
            self.header(slide, tt[0], x, y, label_w - 0.1)
            self.header(slide, tt[1], chart_x, y, chart_w)
            if side_w: self.header(slide, tt[2], x + w - side_w, y, side_w)
            top = y + 0.42
        refs = [(v, lab) for v, lab in ((current, current_label), (target, target_label)) if v is not None]
        ref_h = 0.36 if refs else 0
        cy0, ch_h = top + ref_h + 0.05, y + h - (top + ref_h + 0.05)
        lows = [r['low'] for r in R]; highs = [r['high'] for r in R]
        lo = min(lows + [v for v, _ in refs]); hi = max(highs + [v for v, _ in refs])
        step = _nice_step((hi - lo) / 8)
        amin = step * ((lo - (hi - lo) * 0.11) // step)
        padw = (hi - lo) * 0.14
        amax = step * -(-(hi + padw * 1.05) // step)
        pyfmt = lambda v: fmt.replace('#,##0.00', f'{v:,.2f}').replace('#,##0.0', f'{v:,.1f}').replace('#,##0', f'{v:,.0f}')
        cats = [f'{r["method"]} {r.get("case", "")}'.strip() for r in R][::-1]
        gf = self.chart(slide, 'hbar', cats, {'Low': lows[::-1], 'Range': [hh - ll for hh, ll in zip(highs, lows)][::-1],
                                             'Pad': [padw] * n}, chart_x, cy0, chart_w, ch_h, name=name,
                        number_format=fmt, stacked=True, hidden_series=['Low', 'Pad'], legend=False, y_axis=True,
                        colors=[colors[0]], axis_min=amin, axis_max=amax, gap_width=110, shade_estimates=False)
        ch = gf.chart; plot = ch.plots[0]
        ch.value_axis.major_unit = step
        ch.value_axis.tick_labels.number_format = re.sub(r'\.0+', '', fmt)   # whole dollars on the axis
        ch.value_axis.tick_labels.number_format_is_linked = False
        ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.NONE
        rng = plot.series[1]
        for j, c_ in enumerate(colors[::-1]):
            pt = rng.points[j]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = _rgb(c_)
        rdl = rng._element.get_or_add_dLbls()
        for c_ in list(rdl): rdl.remove(c_)
        etree.SubElement(rdl, qn('c:delete')).set('val', '1')
        for si, vals, pos in ((0, lows[::-1], XL_LABEL_POSITION.INSIDE_END), (2, highs[::-1], XL_LABEL_POSITION.INSIDE_BASE)):
            ser = plot.series[si]; dls = ser._element.get_or_add_dLbls()
            for c_ in list(dls): dls.remove(c_)
            for j, v in enumerate(vals):
                dlab = ser.points[j].data_label; dlab.has_text_frame = True; dlab.text_frame.text = pyfmt(v)
                dlab.position = pos
                for r_ in dlab.text_frame.paragraphs[0].runs:
                    r_.font.size = Pt(self.sz['chart']); r_.font.name = self.font; r_.font.color.rgb = _rgb('000000')
            for tag, val in (('showLegendKey', '0'), ('showVal', '0'), ('showCatName', '0'), ('showSerName', '0'),
                             ('showPercent', '0'), ('showBubbleSize', '0')):
                etree.SubElement(dls, qn(f'c:{tag}')).set('val', val)
        px, pw, py, ph_ = 0.02, 0.96, 0.0, 0.93
        self._manual_plot(ch, px, py, pw, ph_)
        X = lambda v: chart_x + chart_w * (px + pw * (v - amin) / (amax - amin))
        pitch = ch_h * ph_ / n
        rowc = lambda r_: cy0 + ch_h * py + pitch * (r_ + 0.5)
        # left labels: method name once per group (bold, underlined), then the case and note per row
        prev = None
        for r_, row in enumerate(R):
            paras = []
            if row['method'] != prev:
                paras.append(('m', row['method']))
            detail = ': '.join(t for t in (row.get('case'), row.get('note')) if t)
            if detail: paras.append(('d', detail))
            prev = row['method']
            tb = slide.shapes.add_textbox(Inches(x), Inches(rowc(r_) - pitch / 2), Inches(label_w - 0.05), Inches(pitch))
            tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = Inches(0.05); tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0.0)
            for k, (kind, t) in enumerate(paras):
                p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
                r = p.add_run(); r.text = t; r.font.name = self.font; r.font.color.rgb = _rgb('000000')
                if kind == 'm':
                    r.font.size = Pt(self.sz['body']); r.font.bold = True; r.font.underline = True
                else:
                    r.font.size = Pt(self.sz['small'])
        # reference lines with label boxes
        lab_rects = []
        for k, (v, lab) in enumerate(sorted(refs)):
            lx = X(v)
            txt = f'{lab}: {pyfmt(v)}'
            bw = text_width(txt, self.font, self.sz['body'], True) + 0.3
            bx = min(max(lx - bw / 2, chart_x), chart_x + chart_w - bw)
            if lab_rects and bx < lab_rects[-1][0] + lab_rects[-1][1] + 0.1:
                # two labels would collide: left one ends at its line, right one starts at its line
                px0_, pw0_, lx0_ = lab_rects[-1]
                nb = max(chart_x, lx0_ + 0.15 - pw0_)
                lab_rects[-1] = (nb, pw0_, lx0_)
                bx = max(lx - 0.15, nb + pw0_ + 0.1)
            lab_rects.append((bx, bw, lx))
        for (bx, bw, lx), (v, lab) in zip(lab_rects, sorted(refs)):
            ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(lx), Inches(top + ref_h - 0.04), Inches(lx), Inches(cy0 + ch_h * (py + ph_)))
            _strip_style(ln); ln.line.color.rgb = _rgb('7F7F7F'); ln.line.width = Pt(1.25); ln.line.dash_style = MSO_LINE_DASH_STYLE.DASH
            self.box(slide, f'{lab}: {pyfmt(v)}', bx, top, bw, ref_h - 0.04, style='fill', fill='D9D9D9', color='000000',
                     bold=True, size=self.sz['body'])
        # right column
        sx = x + w - side_w
        if right_kind and right_kind.startswith('legend'):
            for k, c_ in enumerate(cases):
                self.box(slide, c_, sx + 0.05, top + k * 0.36, side_w - 0.1, 0.34, style='fill', fill=pal[c_], bold=True)
        if right_kind and right_kind.endswith('comments'):
            groups, start = [], 0
            for r_ in range(1, n + 1):
                if r_ == n or R[r_]['method'] != R[start]['method']:
                    groups.append((start, r_ - 1)); start = r_
            for g0, g1 in groups:
                com = [R[i].get('comment') for i in range(g0, g1 + 1) if R[i].get('comment')]
                if not com: continue
                gy = max(rowc(g0) - pitch / 2, top + 0.36 * len(cases) + 0.05 if right_kind.startswith('legend') else 0)
                gh = rowc(g1) + pitch / 2 - gy
                if gh < 0.2: continue
                tb = self.bullets(slide, [c_ for c_ in com], sx, gy, side_w, gh, size=self.sz['small'] + 1, space_after=2)
                tb.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        self.charts[-1]['series'] = {'Low': lows, 'High': highs}
        self.charts[-1]['categories'] = [f'{r["method"]} {r.get("case", "")}'.strip() for r in R]
        self.charts[-1]['kind'] = 'hbar'
        return gf

    def _manual_plot(self, ch, px, py, pw, ph_):
        plotArea = ch._chartSpace.find('.//' + qn('c:plotArea'))
        lay = plotArea.find(qn('c:layout'))
        if lay is None:
            lay = etree.Element(qn('c:layout')); plotArea.insert(0, lay)
        for c_ in list(lay): lay.remove(c_)
        ml = etree.SubElement(lay, qn('c:manualLayout'))
        for tag, val in (('layoutTarget', 'inner'), ('xMode', 'edge'), ('yMode', 'edge'),
                         ('x', px), ('y', py), ('w', pw), ('h', ph_)):
            etree.SubElement(ml, qn(f'c:{tag}')).set('val', str(val))

    def waterfall(self, slide, steps, x, y, w, h, name='Waterfall', fmt='0.0', totals=None,
                  up_color=None, down_color='C00000', total_color=None):
        """Bridge chart (e.g. market cap -> + debt -> - cash -> aggregate value).
        steps: [(label, value), ...]; values are deltas except the ones listed in totals
        (default: first and last), which are drawn from zero. Labels sit above each bar."""
        totals = set(totals if totals is not None else (0, len(steps) - 1))
        base, top, cols, labs, run = [], [], [], [], 0.0
        for i, (lab, v) in enumerate(steps):
            if i in totals:
                run = v; base.append(0); top.append(v); cols.append(total_color or self.pal['primary'])
            else:
                lo_, hi_ = sorted((run, run + v)); base.append(lo_); top.append(hi_); run += v
                cols.append((up_color or self.pal['secondary']) if v >= 0 else down_color)
            txt = f'{abs(v):,.1f}' if fmt == '0.0' else f'{abs(v):,.0f}'
            labs.append(f'({txt})' if v < 0 and i not in totals else txt)
        cats = [st[0] for st in steps]
        span = [t - b for t, b in zip(top, base)]
        pad = max(top) * 0.12   # invisible room above each bar that carries its label
        gf = self.chart(slide, 'bar', cats, {'Base': base, 'Value': span, 'Pad': [pad] * len(steps)}, x, y, w, h,
                        name=name, number_format=fmt, stacked=True, hidden_series=['Base', 'Pad'], legend=False,
                        colors=[cols[0]], shade_estimates=False, gap_width=50,
                        axis_min=min(0, min(base)), axis_max=max(top) + pad * 1.4)
        plot = gf.chart.plots[0]
        val_s, pad_s = plot.series[1], plot.series[2]
        vdl = val_s._element.get_or_add_dLbls()
        for c_ in list(vdl): vdl.remove(c_)
        etree.SubElement(vdl, qn('c:delete')).set('val', '1')
        for j, c_ in enumerate(cols):
            pt = val_s.points[j]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = _rgb(c_)
        pdl = pad_s._element.get_or_add_dLbls()
        for c_ in list(pdl): pdl.remove(c_)
        for j in range(len(steps)):
            dl = pad_s.points[j].data_label; dl.has_text_frame = True; dl.text_frame.text = labs[j]
            dl.position = XL_LABEL_POSITION.INSIDE_BASE
            for r in dl.text_frame.paragraphs[0].runs:
                r.font.size = Pt(self.sz['chart']); r.font.name = self.font; r.font.color.rgb = _rgb('000000')
        for tag, val in (('showLegendKey', '0'), ('showVal', '0'), ('showCatName', '0'), ('showSerName', '0'),
                         ('showPercent', '0'), ('showBubbleSize', '0')):
            etree.SubElement(pdl, qn(f'c:{tag}')).set('val', val)
        self.charts[-1]['series'] = {'Value': [st[1] for st in steps]}
        return gf

    def stock_chart(self, slide, dates, prices, x, y, w, h, events=(), name='Share Price', fmt='$#,##0',
                    color=None, box_w=1.6, stats=None, stats_w=2.4, label_months=6, size=None):
        """Annotated stock chart filling the whole rect, the way the Crocs deck does it.

        dates: datetime.date per point (use DAILY closes, 3 to 5 years) or text labels.
        events: [(date_or_index, 'Crocs **all-time high** driven by ...', 'above'|'below'|'auto'), ...]
          6 to 8 events, 2 to 5 lines each. Boxes place themselves in open space next to the line,
          clear of each other and of the stats table, and a thin line ties each to its date.
        stats: [('Current Price (4/10/2026)', '$99.77'), ('52 Week High', '$122.84'), ...] for the
          Trading Statistics table in the top right."""
        import datetime as _dt, bisect
        n = len(prices)
        is_date = isinstance(dates[0], (_dt.date, _dt.datetime))
        size = size or self.sz['body']
        lo, hi = min(prices), max(prices)
        amin = 0 if lo < 0.45 * hi else None
        span0 = hi - (amin if amin is not None else lo)
        step = _nice_step(span0 * 1.2 / 9)
        if amin is None: amin = step * ((lo - span0 * 0.1) // step)
        amax = step * -(-(hi + (hi - amin) * 0.08) // step)
        col = color or self.pal['secondary']
        px, pw, py, ph_ = 0.075, 0.915, 0.015, 0.915
        if is_date:
            _span = max((dates[-1] - dates[0]).days, 1)
            xs = [x + w * (px + pw * (d - dates[0]).days / _span) for d in dates]
        else:
            xs = [x + w * (px + pw * i / max(n - 1, 1)) for i in range(n)]
        plot_l, plot_r, plot_t, plot_b = x + w * px, x + w * (px + pw), y + h * py, y + h * (py + ph_)
        stats_rect = None
        if stats:
            lw_ = max(text_width(str(a_), self.font, size) for a_, _ in stats) + 0.2
            vw_ = max(text_width(str(b_), self.font, size) for _, b_ in stats) + 0.2
            stats_w = max(stats_w, lw_ + vw_)
            sh_ = 0.25 * (len(stats) + 1)
            # pick a corner the line stays out of; add headroom above the line if none is clear
            for _try in range(12):
                Yt = lambda v: y + h * (py + ph_ * (1 - (v - amin) / (amax - amin)))
                def _clear(bx, by, bw, bh):
                    i0 = bisect.bisect_left(xs, bx - 0.06); i1 = bisect.bisect_right(xs, bx + bw + 0.06)
                    seg = prices[i0:i1]
                    return not seg or Yt(min(seg)) < by - 0.1 or Yt(max(seg)) > by + bh + 0.1
                corners = [(plot_r - stats_w, plot_t)]   # always top right, as in the Crocs deck
                ok = [c_ for c_ in corners if _clear(c_[0], c_[1], stats_w, sh_)]
                if ok:
                    stats_rect = (ok[0][0], ok[0][1], stats_w, sh_); break
                amax += step
            if stats_rect is None:
                stats_rect = (plot_r - stats_w, plot_t, stats_w, sh_)
        cd = CategoryChartData(number_format=fmt)
        cd.categories = dates
        cd.add_series(name, prices, number_format=fmt)
        gf = slide.shapes.add_chart(XL_CHART_TYPE.LINE, Inches(x), Inches(y), Inches(w), Inches(h), cd)
        ch = gf.chart
        ch.has_title = False; ch.has_legend = False
        ch.font.name = self.font; ch.font.size = Pt(self.sz['chart']); ch.font.color.rgb = _rgb('000000')
        ser = ch.plots[0].series[0]
        ser.format.line.color.rgb = _rgb(col); ser.format.line.width = Pt(1.75 if n > 200 else 2.25); ser.smooth = False
        from pptx.enum.chart import XL_MARKER_STYLE
        ser.marker.style = XL_MARKER_STYLE.NONE
        va, ca = ch.value_axis, ch.category_axis
        va.has_major_gridlines = False; va.minimum_scale = amin; va.maximum_scale = amax; va.major_unit = step
        va.tick_labels.number_format = fmt; va.tick_labels.number_format_is_linked = False
        va.format.line.fill.background(); va.major_tick_mark = XL_TICK_MARK.NONE
        ca.format.line.color.rgb = _rgb('000000'); ca.format.line.width = Pt(0.75)
        ca.major_tick_mark = XL_TICK_MARK.NONE; ca.tick_labels.font.size = Pt(self.sz['chart'])
        cax = ch._chartSpace.find('.//' + qn('c:dateAx')) if is_date else None
        if cax is not None:
            ca.tick_labels.number_format = 'mmm-yy'; ca.tick_labels.number_format_is_linked = False
            for tag in ('c:baseTimeUnit', 'c:majorUnit', 'c:majorTimeUnit'):
                for el in cax.findall(qn(tag)): cax.remove(el)
            anchor = cax.find(qn('c:lblOffset'))
            els = []
            for tag, val in (('baseTimeUnit', 'days'), ('majorUnit', str(label_months)), ('majorTimeUnit', 'months')):
                el = etree.Element(qn(f'c:{tag}')); el.set('val', val); els.append(el)
            for el in reversed(els):
                anchor.addnext(el)
            # pin the axis to the first and last dates so the line spans edge to edge
            serial = lambda d: (d - _dt.date(1899, 12, 30)).days if isinstance(d, _dt.date) and not isinstance(d, _dt.datetime) \
                else (d.date() - _dt.date(1899, 12, 30)).days
            sc = cax.find(qn('c:scaling'))
            for tag in ('c:max', 'c:min'):
                for el in sc.findall(qn(tag)): sc.remove(el)
            orient = sc.find(qn('c:orientation'))
            mx = etree.Element(qn('c:max')); mx.set('val', str(serial(dates[-1])))
            mn = etree.Element(qn('c:min')); mn.set('val', str(serial(dates[0])))
            orient.addnext(mx); mx.addnext(mn)
            vax = ch._chartSpace.find('.//' + qn('c:valAx'))
            cb = vax.find(qn('c:crossBetween'))
            if cb is None: cb = etree.SubElement(vax, qn('c:crossBetween'))
            cb.set('val', 'midCat')
        else:
            cx_ = ch._chartSpace.find('.//' + qn('c:catAx'))
            skip = max(1, n // 9)
            anchor = cx_.find(qn('c:noMultiLvlLbl'))
            for tag in ('tickLblSkip', 'tickMarkSkip'):
                el = etree.Element(qn(f'c:{tag}')); el.set('val', str(skip))
                (anchor.addprevious(el) if anchor is not None else cx_.append(el))
            vax = ch._chartSpace.find('.//' + qn('c:valAx'))
            cb = vax.find(qn('c:crossBetween'))
            if cb is None: cb = etree.SubElement(vax, qn('c:crossBetween'))
            cb.set('val', 'midCat')
        self._manual_plot(ch, px, py, pw, ph_)
        Y = lambda v: y + h * (py + ph_ * (1 - (v - amin) / (amax - amin)))
        placed = []
        if stats:
            sx_, sy_, sw_, sh_ = stats_rect
            self.table(slide, ['Trading Statistics', ''], [list(r) for r in stats], sx_, sy_, sw_,
                       col_widths=[lw_, vw_], row_h=0.25, size=size, first_col_bold=False, body_fill='FFFFFF')
            placed.append(stats_rect)
        def clear_of_line(bx, by, bw, bh):
            i0 = bisect.bisect_left(xs, bx - 0.1); i1 = bisect.bisect_right(xs, bx + bw + 0.1)
            seg = prices[i0:i1]
            if not seg: return True
            top_y, bot_y = Y(max(seg)), Y(min(seg))
            return bot_y < by - 0.12 or top_y > by + bh + 0.12
        wires = []   # connector segments already drawn

        def _seg_hits(rect, seg, m=0.05):
            bx, by, bw, bh = rect; (ax, ay), (bx2, by2) = seg
            for k in range(21):
                t = k / 20; qx, qy = ax + (bx2 - ax) * t, ay + (by2 - ay) * t
                if bx - m < qx < bx + bw + m and by - m < qy < by + bh + m:
                    return True
            return False

        def overlaps(r_):
            bx, by, bw, bh = r_
            if any(bx < px2 + pw2 + 0.08 and px2 < bx + bw + 0.08 and by < py2 + ph2 + 0.08 and py2 < by + bh + 0.08
                   for px2, py2, pw2, ph2 in placed):
                return True
            return any(_seg_hits(r_, sg) for sg in wires)
        def _idx(key):
            if is_date and not isinstance(key, int):
                return min(range(n), key=lambda i: abs((dates[i] - key).days))
            return int(key)
        evs = sorted(((_idx(ev[0]),) + tuple((list(ev) + ['auto'])[1:3]) for ev in events), key=lambda e: e[0])

        def _seg_cross(p1, p2, p3, p4):
            def o(a_, b_, c_): return (b_[0] - a_[0]) * (c_[1] - a_[1]) - (b_[1] - a_[1]) * (c_[0] - a_[0])
            d1, d2, d3, d4 = o(p3, p4, p1), o(p3, p4, p2), o(p1, p2, p3), o(p1, p2, p4)
            return (d1 > 0) != (d2 > 0) and (d3 > 0) != (d4 > 0)

        def _wire_for(r_, px0, py0):
            bx, by, bw, bh = r_
            ex = min(max(px0, bx + 0.08), bx + bw - 0.08)
            ey = by + bh if by + bh <= py0 else by
            return (ex, ey), (px0, py0)

        box_w0 = box_w
        for idx, note, pref in evs:
          px0, py0 = xs[idx], Y(prices[idx])
          best = None
          for box_w in (box_w0, box_w0 * 0.82, box_w0 * 1.2):   # same font, different box shapes
            bh = self.text_height(note, box_w, size, margin=0.05) + 0.04
            best, best_cost = None, None
            # candidate boxes: straddling the date (a straight line down/up) or nudged a little sideways
            offs = [k * 0.1 for k in range(0, int(box_w / 0.1) + 1)]
            for side in ('above', 'below'):
                for off in offs + [-0.3, -0.6, box_w + 0.2, box_w + 0.5]:
                    bx = px0 - box_w + 0.1 + off if off >= 0 and off <= box_w else (px0 + 0.3 if off > box_w else px0 - box_w + off)
                    bx = min(max(bx, plot_l + 0.05), plot_r - box_w)
                    i0 = bisect.bisect_left(xs, bx - 0.1); i1 = bisect.bisect_right(xs, bx + box_w + 0.1)
                    seg = prices[i0:i1] or [prices[idx]]
                    if side == 'above':
                        lim_hi = Y(max(seg)) - 0.16 - bh          # lowest allowed top edge
                        if lim_hi < plot_t: continue
                        ideal = plot_t + (lim_hi - plot_t) * 0.5    # middle of the open space above the line
                        ys = [plot_t + k * 0.08 for k in range(int((lim_hi - plot_t) / 0.08) + 1)]
                    else:
                        lim_lo = Y(min(seg)) + 0.16                 # highest allowed top edge
                        bottom_max = plot_b - 0.05 - bh
                        if lim_lo > bottom_max: continue
                        ideal = lim_lo + (bottom_max - lim_lo) * 0.5
                        ys = [lim_lo + k * 0.08 for k in range(int((bottom_max - lim_lo) / 0.08) + 1)]
                    for by in ys:
                        r_ = (bx, by, box_w, bh)
                        if overlaps(r_) or not clear_of_line(*r_): continue
                        wire = _wire_for(r_, px0, py0)
                        if any(_seg_hits(pr, wire, 0.03) for pr in placed): continue
                        if any(_seg_cross(wire[0], wire[1], w_[0], w_[1]) for w_ in wires): continue
                        hoff = max(0.0, bx + 0.08 - px0, px0 - (bx + box_w - 0.08))   # 0 = straight line
                        cost = abs((by + bh / 2) - (ideal + bh / 2)) + 4 * hoff + (0.15 if side != pref and pref in ('above', 'below') else 0)
                        if best_cost is None or cost < best_cost:
                            best, best_cost = (r_, wire), cost
            if best is not None:
                break
          if best is None:
              print(f'[stock_chart] no clean spot for the event at {dates[idx]} (box would cover the line, another box, '
                    f'or cross another callout line); left it out. Shorten it or drop a nearby event.')
              continue
          (bx, by, bw_, bh_), wire = best
          placed.append((bx, by, bw_, bh_)); wires.append(wire)
          self.box(slide, note, bx, by, bw_, bh_, style='outline', line='000000', fill='FFFFFF', size=size)
          (ex, ey), _ = wire
          ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(ex), Inches(ey), Inches(px0), Inches(py0))
          _strip_style(ln); ln.line.color.rgb = _rgb(col); ln.line.width = Pt(1.0)
        box_w = box_w0
        self.charts.append(dict(slide=len(self.prs.slides) - len(self._template_ids), name=name, kind='line',
                                categories=[d.isoformat() if is_date else d for d in dates], series={name: list(prices)},
                                line_series=[], number_format=fmt, colors=[col], stacked=False))
        return gf

    # ---------- save ----------
    # ---------- deal and valuation tables (v1.2) ----------
    def sensitivity_table(self, slide, row_vals, col_vals, grid, x, y, w, row_fmt='0.0%', col_fmt='0.0%',
                          fmt='$#,##0.00', corner='WACC', base=None, row_h=0.26, size=None):
        """Two-way sensitivity grid (e.g. WACC down, growth across). The base case cell (default: the center)
        is shaded with a light tint of the primary color and set in bold, so the eye finds it first."""
        header = [corner] + [fmt_value(c, col_fmt) for c in col_vals]
        rows = [[fmt_value(r, row_fmt)] + [fmt_value(v, fmt) for v in line] for r, line in zip(row_vals, grid)]
        gf = self.table(slide, header, rows, x, y, w, col_widths=[1.15] + [1] * len(col_vals), row_h=row_h, size=size)
        bi, bj = base if base is not None else (len(row_vals) // 2, len(col_vals) // 2)
        cell = gf.table.cell(bi + 1, bj + 1)
        cell.fill.solid()
        cell.fill.fore_color.rgb = _rgb(tint(self.pal['primary'], 0.75))
        for r in cell.text_frame.paragraphs[0].runs:
            r.font.bold = True
        return gf

    def sources_uses(self, slide, sources, uses, x, y, w, fmt='#,##0.0', unit='$mm', row_h=0.26, size=None, gap=0.2):
        """Sources and uses side by side. sources / uses: [(label, amount), ...]. Each table gets a % of total
        column and a bold total row; the shorter one is padded so the totals line up. Returns the height."""
        n = max(len(sources), len(uses))

        def rows(items):
            tot = sum(v for _, v in items) or 1
            out = [[lab, fmt_value(v, fmt), fmt_value(v / tot, '0.0%')] for lab, v in items]
            out += [['', '', '']] * (n - len(items))
            return out + [['**Total**', f'**{fmt_value(tot, fmt)}**', '**100.0%**']]
        cw = (w - gap) / 2
        for i, (title, items) in enumerate((('Sources', sources), ('Uses', uses))):
            self.table(slide, [title, f'Amount ({unit})', '% of Total'], rows(items), x + i * (cw + gap), y, cw,
                       col_widths=[2.0, 1.1, 0.9], row_h=row_h, size=size)
        if abs(sum(v for _, v in sources) - sum(v for _, v in uses)) > 0.05:
            print('[sources_uses] sources and uses do not match; check the numbers')
        return row_h * (n + 2)

    def ownership(self, slide, holders, x, y, w, h, fmt='#,##0.0', name='Pro Forma Ownership', split=0.55):
        """Pro forma ownership: a doughnut of each holder's share with a table of shares and % beside it.
        holders: [('Acquirer shareholders', 255.1), ('Target shareholders', 24.7)] (shares in millions)."""
        tot = sum(v for _, v in holders)
        cw = w * split
        self.chart(slide, 'doughnut', [n for n, _ in holders], {'Ownership': [v / tot for _, v in holders]}, x, y, cw, h,
                   name=name, number_format='0.0%')
        rows = [[n, fmt_value(v, fmt), fmt_value(v / tot, '0.0%')] for n, v in holders]
        rows.append(['**Pro Forma Total**', f'**{fmt_value(tot, fmt)}**', '**100.0%**'])
        tw = w - cw - 0.15
        rh = 0.28
        self.table(slide, ['Holder', 'Shares (mm)', '% Owned'], rows, x + cw + 0.15, y + max(0, (h - rh * (len(rows) + 1)) / 2),
                   tw, col_widths=[1.7, 0.9, 0.8], row_h=rh)

    def precedents_table(self, slide, deals, x, y, w, row_h=0.24, size=None, fmt='#,##0'):
        """Precedent transactions. deals: dicts with date, target, acquirer, ev, ev_revenue, ev_ebitda and an
        optional status ('Terminated ...'). Adds Mean and Median rows over closed deals; terminated deals are
        marked * and left out of the stats. Returns (height, footnote or None)."""
        import statistics
        rows, closed = [], []
        for dl in deals:
            term = 'terminat' in str(dl.get('status', '')).lower()
            date = dl['date'].strftime('%b-%y') if hasattr(dl['date'], 'strftime') else str(dl['date'])
            rows.append([date, dl['target'] + ('*' if term else ''), dl['acquirer'], fmt_value(dl['ev'], fmt),
                         fmt_value(dl['ev_revenue'], '0.0x'), fmt_value(dl['ev_ebitda'], '0.0x')])
            if not term:
                closed.append(dl)
        for lab, f in (('Mean', statistics.mean), ('Median', statistics.median)):
            rows.append([f'**{lab}**', '', '', '', f'**{fmt_value(f([d_["ev_revenue"] for d_ in closed]), "0.0x")}**',
                         f'**{fmt_value(f([d_["ev_ebitda"] for d_ in closed]), "0.0x")}**'])
        self.table(slide, ['Date', 'Target', 'Acquirer', 'EV ($mm)', 'EV / LTM Rev.', 'EV / LTM EBITDA'], rows, x, y, w,
                   col_widths=[0.8, 2.0, 2.0, 1.0, 1.1, 1.2], row_h=row_h, size=size, first_col_bold=False)
        note = '* Terminated; excluded from mean and median' if len(closed) < len(deals) else None
        return row_h * (len(rows) + 1), note

    def sotp_bridge(self, slide, parts, x, y, w, h, net_debt, name='Sum of the Parts', fmt='#,##0'):
        """Sum-of-the-parts build: each business's value stacks up to enterprise value, then net debt comes off
        to equity value. parts: [('Equipment', 5880), ('Services', 5910)]; net_debt: positive for debt."""
        ev = sum(v for _, v in parts)
        steps = list(parts) + [('Enterprise Value', ev), ('Net Debt' if net_debt >= 0 else 'Net Cash', -net_debt),
                               ('Equity Value', ev - net_debt)]
        n = len(parts)
        return self.waterfall(slide, steps, x, y, w, h, name=name, fmt=fmt, totals=[0, n, n + 2])

    def _remove_template_slides(self):
        lst = self.prs.slides._sldIdLst
        for sid in self._template_ids:
            self.prs.part.drop_rel(sid.rId)
            lst.remove(sid)

    def save(self, path, chartbook=None):
        self._remove_template_slides()
        self._template_ids = []
        self.prs.save(path)
        if chartbook and self.charts:
            write_chartbook(self.charts, chartbook, self.font, self.p)
        return path


def _nice_step(raw):
    import math
    if raw <= 0:
        return 1
    mag = 10 ** math.floor(math.log10(raw))
    for m in (1, 2, 2.5, 5, 10):
        if raw <= m * mag:
            return m * mag
    return 10 * mag


def _to_combo(chart, n_bar, colors, line_format, size, smin=None, smax=None, label_pos=None, show_axis=False,
              sec_step=None, line_color=None):
    """Move the trailing series of a clustered column chart into a line chart on a secondary axis."""
    cs = chart._chartSpace
    plotArea = cs.find('.//' + qn('c:plotArea'))
    bar = plotArea.find(qn('c:barChart'))
    sers = bar.findall(qn('c:ser'))
    line_sers = sers[n_bar:]
    ax_ids = [a.get('val') for a in bar.findall(qn('c:axId'))]
    C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
    A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
    lc = etree.Element(qn('c:lineChart'))
    etree.SubElement(lc, qn('c:grouping')).set('val', 'standard')
    etree.SubElement(lc, qn('c:varyColors')).set('val', '0')
    for k, s in enumerate(line_sers):
        bar.remove(s)
        for tag in ('c:invertIfNegative', 'c:dPt'):
            for el in s.findall(qn(tag)):
                s.remove(el)
        col = line_color or colors[(n_bar + k) % len(colors)]
        spPr = s.find(qn('c:spPr'))
        if spPr is not None:
            s.remove(spPr)
        spPr = etree.fromstring(
            f'<c:spPr xmlns:c="{C}" xmlns:a="{A}"><a:ln w="{38100 if show_axis else 28575}" cap="rnd"><a:solidFill><a:srgbClr val="{col}"/></a:solidFill>'
            f'<a:round/></a:ln></c:spPr>')
        # spPr must come right after c:tx
        tx = s.find(qn('c:tx'))
        (tx.addnext(spPr) if tx is not None else s.insert(2, spPr))
        marker = etree.fromstring(
            f'<c:marker xmlns:c="{C}"><c:symbol val="none"/></c:marker>') if show_axis else etree.fromstring(
            f'<c:marker xmlns:c="{C}" xmlns:a="{A}"><c:symbol val="circle"/><c:size val="5"/><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
            f'<a:ln w="19050"><a:solidFill><a:srgbClr val="{col}"/></a:solidFill></a:ln></c:spPr></c:marker>')
        spPr.addnext(marker)
        dl = s.find(qn('c:dLbls'))
        if dl is not None:
            s.remove(dl)
        dls = etree.fromstring(
            f'<c:dLbls xmlns:c="{C}" xmlns:a="{A}"><c:numFmt formatCode="{line_format}" sourceLinked="0"/><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="6350"><a:solidFill><a:srgbClr val="{col}"/></a:solidFill></a:ln></c:spPr>'
            f'<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="{int(size*100)}" b="1"><a:solidFill><a:srgbClr val="{col}"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>'
            f'<c:dLblPos val="t"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>')
        if show_axis:   # the right-hand axis carries the numbers: no labels on the line
            dls = etree.fromstring(f'<c:dLbls xmlns:c="{C}"><c:delete val="1"/></c:dLbls>')
        marker.addnext(dls)
        # per-point label side (above or below the line), chosen to stay clear of the bar labels
        if label_pos and k == 0:
            sp_xml = etree.tostring(dls.find(qn('c:spPr'))).decode()
            tx_xml = etree.tostring(dls.find(qn('c:txPr'))).decode()
            for j, pside in reversed(list(enumerate(label_pos))):
                if pside == 't': continue
                pt = etree.fromstring(
                    f'<c:dLbl xmlns:c="{C}" xmlns:a="{A}"><c:idx val="{j}"/><c:numFmt formatCode="{line_format}" sourceLinked="0"/>'
                    f'{sp_xml}{tx_xml}<c:dLblPos val="b"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/>'
                    f'<c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbl>')
                dls.insert(0, pt)
        sm = s.find(qn('c:smooth'))
        if sm is None:
            sm = etree.SubElement(s, qn('c:smooth'))
        sm.set('val', '0')
        lc.append(s)
    etree.SubElement(lc, qn('c:marker')).set('val', '1')
    etree.SubElement(lc, qn('c:axId')).set('val', '90001')
    etree.SubElement(lc, qn('c:axId')).set('val', '90002')
    bar.addnext(lc)
    # secondary axes: hidden category axis + hidden value axis on the right
    last_ax = plotArea.findall(qn('c:valAx'))[-1]
    cat2 = etree.fromstring(
        f'<c:catAx xmlns:c="{C}"><c:axId val="90001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/>'
        f'<c:axPos val="b"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
        f'<c:crossAx val="90002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>')
    smx = f'<c:max val="{smax}"/>' if smax is not None else ''
    smn = f'<c:min val="{smin if smin is not None else 0}"/>'
    fmt2 = (line_format.split(';')[0].replace('0.0%', '0%') + ';;"-"') if show_axis else line_format
    lbl2 = 'nextTo' if show_axis else 'none'
    unit2 = f'<c:majorUnit val="{sec_step}"/>' if (show_axis and sec_step) else ''
    tx2 = (f'<c:txPr xmlns:a="{A}"><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="{int(size * 100)}"><a:solidFill><a:srgbClr val="000000"/></a:solidFill>'
           f'</a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>') if show_axis else ''
    val2 = etree.fromstring(
        f'<c:valAx xmlns:c="{C}"><c:axId val="90002"/><c:scaling><c:orientation val="minMax"/>{smx}{smn}</c:scaling><c:delete val="0"/>'
        f'<c:axPos val="r"/><c:numFmt formatCode="{fmt2.replace(chr(34), "&quot;")}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/>'
        f'<c:tickLblPos val="{lbl2}"/><c:spPr xmlns:a="{A}"><a:ln><a:noFill/></a:ln></c:spPr>{tx2}<c:crossAx val="90001"/><c:crosses val="max"/><c:crossBetween val="between"/>{unit2}</c:valAx>')
    last_ax.addnext(cat2)
    cat2.addnext(val2)


def write_chartbook(charts, path, font, profile):
    """Excel-first record of every chart: one sheet per chart with the data and a matching Excel chart."""
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, LineChart, PieChart, DoughnutChart, Reference
    from openpyxl.chart.label import DataLabelList
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = Workbook()
    idx = wb.active; idx.title = 'Index'
    idx.append(['#', 'Slide', 'Chart', 'Sheet'])
    for c in idx[1]:
        c.font = Font(name=font, bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor=profile['palette']['primary'])
    for i, c in enumerate(charts, 1):
        sheet = re.sub(r'[\[\]:*?/\\]', '', f'{i:02d} {c["name"]}')[:31]
        ws = wb.create_sheet(sheet)
        idx.append([i, c['slide'], c['name'], sheet])
        ws.append([''] + list(c['series'].keys()))
        for j, cat in enumerate(c['categories']):
            ws.append([cat] + [c['series'][k][j] for k in c['series']])
        for cell in ws[1]:
            cell.font = Font(name=font, bold=True, color='FFFFFF'); cell.fill = PatternFill('solid', fgColor=profile['palette']['primary'])
            cell.alignment = Alignment(horizontal='center')
        excel_fmt = c['number_format']
        for row in ws.iter_rows(min_row=2, min_col=2):
            for cell in row:
                name = ws.cell(1, cell.column).value
                cell.number_format = '0.0%' if name in c['line_series'] else excel_fmt
                cell.font = Font(name=font)
        ws.column_dimensions['A'].width = 14
        for ci in range(2, len(c['series']) + 2):
            ws.column_dimensions[chr(64 + ci)].width = max(12, len(str(ws.cell(1, ci).value)) + 2)
        n = len(c['categories']); k = len(c['series'])
        cats = Reference(ws, min_col=1, min_row=2, max_row=n + 1)
        bar_cols = [i + 2 for i, nm in enumerate(c['series']) if nm not in c['line_series']]
        if c['kind'] in ('pie', 'doughnut'):
            ch = DoughnutChart() if c['kind'] == 'doughnut' else PieChart()
            ch.add_data(Reference(ws, min_col=2, min_row=1, max_row=n + 1), titles_from_data=True)
            ch.set_categories(cats)
            from openpyxl.chart.series import DataPoint
            for j in range(n):
                pt = DataPoint(idx=j); pt.graphicalProperties.solidFill = c['colors'][j % len(c['colors'])]
                ch.series[0].dPt.append(pt)
            ch.dataLabels = DataLabelList(showPercent=True, showVal=False, showCatName=False, showSerName=False, showLegendKey=False)
            for row in ws.iter_rows(min_row=2, min_col=2, max_col=2):
                for cell in row:
                    if isinstance(cell.value, (int, float)) and abs(cell.value) <= 1: cell.number_format = '0%'
        else:
            ch = LineChart() if c['kind'] == 'line' else BarChart()
            if c['kind'] == 'hbar': ch.type = 'bar'
            if c['kind'] in ('bar', 'hbar'):
                ch.grouping = 'stacked' if c['stacked'] else 'clustered'
                if c['stacked']: ch.overlap = 100
                ch.gapWidth = 60
            for col in bar_cols:
                ch.add_data(Reference(ws, min_col=col, min_row=1, max_row=n + 1), titles_from_data=True)
            ch.set_categories(cats)
            for s_i, s in enumerate(ch.series):
                colr = c['colors'][s_i % len(c['colors'])]
                if c['kind'] == 'line':
                    s.graphicalProperties.line.solidFill = colr; s.graphicalProperties.line.width = 28575; s.smooth = False
                else:
                    s.graphicalProperties.solidFill = colr
            ch.y_axis.majorGridlines = None
            ch.y_axis.delete = not profile['chart'].get('y_axis', False)
            ch.x_axis.delete = False
            ch.dataLabels = DataLabelList(showVal=True, showCatName=False, showSerName=False, showLegendKey=False, showPercent=False)
            if c['line_series']:
                lc = LineChart()
                for nm in c['line_series']:
                    col = list(c['series']).index(nm) + 2
                    lc.add_data(Reference(ws, min_col=col, min_row=1, max_row=n + 1), titles_from_data=True)
                lc.y_axis.axId = 200; lc.y_axis.delete = False; lc.y_axis.crosses = 'max'; lc.y_axis.majorGridlines = None; lc.y_axis.tickLblPos = 'none'
                lc.dataLabels = DataLabelList(showVal=True, showCatName=False, showSerName=False, showLegendKey=False, showPercent=False)
                for s in lc.series:
                    s.graphicalProperties.line.solidFill = c['colors'][(len(bar_cols)) % len(c['colors'])]
                ch += lc
        ch.title = None
        ch.legend.position = 'b' if k > 1 or c['kind'] in ('pie', 'doughnut') else ch.legend.position
        if k == 1 and c['kind'] not in ('pie', 'doughnut'):
            ch.legend = None
        ch.width, ch.height = 16, 8
        ws.add_chart(ch, f'{chr(66 + k + 1)}2')
    idx.column_dimensions['C'].width = 40; idx.column_dimensions['D'].width = 32
    wb.save(path)
    return path
