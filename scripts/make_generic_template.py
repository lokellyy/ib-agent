#!/usr/bin/env python3
"""Build the generic IB template (assets/templates/generic-ib.pptx).

Used when the user has no firm template, and by the tests so they run without the private
reference decks. A plain bank-style 4:3 page: Arial, navy title rule, takeaway line, sources line
and page number in the footer.

Usage: python scripts/make_generic_template.py [out.pptx]
"""
import os
import re
import sys

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

E = 914400
HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_OUT = os.path.join(HERE, '..', 'assets', 'templates', 'generic-ib.pptx')

NAVY, BLUE, SLATE, SKY, GRAY, LIGHT = '0B2D5B', '2E75B6', '7F8FA6', '9DC3E6', 'A6A6A6', 'F2F2F2'
NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')


def emu(inches):
    return int(round(inches * E))


def _xfrm(x, y, w, h):
    return f'<a:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/><a:ext cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm>'


def placeholder(sid, name, ph, x, y, w, h, size, bold=False, color='000000', align='l', anchor='t', prompt=''):
    algn = {'l': 'l', 'r': 'r', 'c': 'ctr'}[align]
    b = ' b="1"' if bold else ' b="0"'
    return etree.fromstring(f'''<p:sp {NS}>
  <p:nvSpPr><p:cNvPr id="{sid}" name="{name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
    <p:nvPr>{ph}</p:nvPr></p:nvSpPr>
  <p:spPr>{_xfrm(x, y, w, h)}</p:spPr>
  <p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="{anchor}"><a:normAutofit/></a:bodyPr>
    <a:lstStyle><a:lvl1pPr marL="0" indent="0" algn="{algn}"><a:buNone/>
      <a:defRPr sz="{int(size * 100)}"{b}><a:solidFill><a:srgbClr val="{color}"/></a:solidFill>
      <a:latin typeface="Arial"/><a:cs typeface="Arial"/></a:defRPr></a:lvl1pPr></a:lstStyle>
    <a:p><a:r><a:rPr lang="en-US"/><a:t>{prompt}</a:t></a:r></a:p></p:txBody></p:sp>''')


def rule(sid, name, x, y, w, color, width_pt):
    return etree.fromstring(f'''<p:cxnSp {NS}>
  <p:nvCxnSpPr><p:cNvPr id="{sid}" name="{name}"/><p:cNvCxnSpPr/><p:nvPr userDrawn="1"/></p:nvCxnSpPr>
  <p:spPr>{_xfrm(x, y, w, 0)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom>
    <a:ln w="{int(width_pt * 12700)}"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:ln></p:spPr></p:cxnSp>''')


def slide_number(sid, x, y, w, h):
    el = placeholder(sid, 'Slide Number', '<p:ph type="sldNum" sz="quarter" idx="12"/>', x, y, w, h, 8, align='r',
                     anchor='ctr')
    p = el.find('.//' + qn('a:p'))
    for r in p.findall(qn('a:r')):
        p.remove(r)
    fld = etree.SubElement(p, qn('a:fld'), id='{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}', type='slidenum')
    etree.SubElement(fld, qn('a:rPr'), lang='en-US')
    etree.SubElement(fld, qn('a:t')).text = '‹#›'
    return el


def reset_tree(layout):
    tree = layout.shapes._spTree
    for sh in list(tree):
        if sh.tag in (qn('p:sp'), qn('p:cxnSp'), qn('p:pic'), qn('p:grpSp'), qn('p:graphicFrame')):
            tree.remove(sh)
    return tree


def set_theme(prs):
    for rel in prs.slide_masters[0].part.rels.values():
        if rel.reltype.endswith('/theme'):
            part = rel.target_part
            xml = part.blob.decode('utf8')
            xml = re.sub(r'(<a:(?:majorFont|minorFont)>\s*<a:latin typeface=")[^"]*', r'\1Arial', xml)
            colors = dict(dk2=NAVY, lt2=LIGHT, accent1=NAVY, accent2=BLUE, accent3=SLATE, accent4=SKY,
                          accent5=GRAY, accent6='C9A227')
            for k, v in colors.items():
                xml = re.sub(rf'(<a:{k}>\s*)<a:(?:srgbClr|sysClr)[^/]*/>', rf'\1<a:srgbClr val="{v}"/>', xml)
            xml = re.sub(r'<a:clrScheme name="[^"]*"', '<a:clrScheme name="Generic IB"', xml)
            part._blob = xml.encode('utf8')


def build(out=DEFAULT_OUT):
    prs = Presentation()   # python-pptx default: 10" x 7.5" (4:3)
    set_theme(prs)
    layouts = prs.slide_layouts

    # Content layout: title, takeaway, navy rule, footer rule, sources, page number
    lay = layouts[5]
    lay.name = 'IB Content'
    tree = reset_tree(lay)
    tree.append(placeholder(2, 'Title', '<p:ph type="title"/>', 0.3, 0.16, 9.4, 0.44, 20, bold=True, anchor='b',
                            prompt='Slide Title'))
    tree.append(placeholder(3, 'Takeaway', '<p:ph type="body" sz="quarter" idx="13"/>', 0.3, 0.66, 9.4, 0.38, 11,
                            bold=True, color=NAVY, prompt='One-sentence takeaway'))
    tree.append(rule(4, 'Title Rule', 0.3, 1.09, 9.4, NAVY, 1.5))
    tree.append(rule(5, 'Footer Rule', 0.3, 6.98, 9.4, GRAY, 0.75))
    tree.append(placeholder(6, 'Sources', '<p:ph type="body" sz="quarter" idx="14"/>', 0.3, 7.04, 8.2, 0.24, 8,
                            prompt='Sources: Company Filings', anchor='ctr'))
    tree.append(slide_number(7, 8.9, 7.04, 0.8, 0.24))

    # Section divider: a navy band with the section name in white
    div = layouts[2]
    div.name = 'IB Divider'
    tree = reset_tree(div)
    band = etree.fromstring(f'''<p:sp {NS}><p:nvSpPr><p:cNvPr id="2" name="Band"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr>
      <p:spPr>{_xfrm(0, 2.9, 10, 1.4)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
      <a:solidFill><a:srgbClr val="{NAVY}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>
      <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>''')
    tree.append(band)
    tree.append(placeholder(3, 'Section', '<p:ph type="title"/>', 0.6, 3.05, 8.8, 1.1, 24, bold=True,
                            color='FFFFFF', anchor='ctr', prompt='I. Section Name'))
    tree.append(slide_number(4, 8.9, 7.04, 0.8, 0.24))

    # Title slide: project name, subtitle, navy rule
    ttl = layouts[0]
    ttl.name = 'IB Title'
    tree = reset_tree(ttl)
    tree.append(placeholder(2, 'Title', '<p:ph type="ctrTitle"/>', 0.6, 2.6, 8.8, 0.9, 30, bold=True, color=NAVY,
                            anchor='b', prompt='Project Name'))
    tree.append(rule(3, 'Title Rule', 0.6, 3.62, 8.8, NAVY, 2.0))
    tree.append(placeholder(4, 'Subtitle', '<p:ph type="subTitle" idx="1"/>', 0.6, 3.75, 8.8, 0.8, 14,
                            prompt='Discussion Materials | Month Year'))

    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    prs.save(out)
    return out


def main():
    print(build(sys.argv[1] if len(sys.argv) > 1 else DEFAULT_OUT))


if __name__ == '__main__':
    main()
