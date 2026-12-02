"""Builder v1.1 changes (see CHANGELOG.md). Run: python -m pytest tests -q
Uses the reference decks as templates; skipped if they aren't present."""
import json, os, sys
import pytest
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(ROOT, 'scripts'))
import ib_build as sibc_build  # noqa: E402
from pptx.oxml.ns import qn  # noqa: E402

DECKS = os.path.join(ROOT, 'references', 'decks')
MS = (os.path.join(DECKS, 'Crocadialed_Deck.pptx'), os.path.join(DECKS, 'profiles', 'Crocadialed_Deck.profile.json'))
GS = (os.path.join(DECKS, 'Deck_vFF.pptx'), os.path.join(DECKS, 'profiles', 'Deck_vFF.profile.json'))
need_decks = pytest.mark.skipif(not os.path.exists(MS[0]), reason='reference decks not present')


def test_calibrated_line_height():
    # one 10pt line: 1.20 x size pitch plus the fixed pad (was x1.17-1.21, x1.03, +0.02)
    h = sibc_build.paragraphs_height(['Short line'], 4.0, 'Arial', 10)
    assert abs(h - (10 * 1.2 / 72 + sibc_build.TEXT_PAD)) < 1e-9


@need_decks
def test_sources_placeholder_keeps_its_size():
    d = sibc_build.Deck(*MS)
    s = d.content_slide('Test', 'A takeaway that is long enough to be a real one for the checker', sources=['Company Filings'])
    src = next(ph for ph in s.placeholders if ph.has_text_frame and ph.text_frame.text.startswith('Sources'))
    xfrm = src._element.spPr.find(qn('a:xfrm'))
    assert xfrm is not None and xfrm.find(qn('a:ext')) is not None and src.width / 914400 > 5


@need_decks
def test_bullet_spacing_follows_template():
    for tpl, want in ((MS, 6), (GS, 0)):
        d = sibc_build.Deck(*tpl)
        s = d.content_slide('Test', 'A takeaway')
        tb = d.bullets(s, ['one', 'two'], d.left, d.top, 4, 1)
        assert tb.text_frame.paragraphs[0].space_after.pt == want


@need_decks
def test_doughnut_defaults_to_legend_layout():
    d = sibc_build.Deck(*MS)
    s = d.content_slide('Test', 'A takeaway')
    d.chart(s, 'doughnut', ['U.S.', 'China', 'Other'], {'Share': [0.6, 0.3, 0.1]}, d.left, d.top, 4.5, 2.0)
    grp = [sh for sh in s.shapes if sh.shape_type == 6][-1]
    assert any(sh.has_text_frame and '■' in sh.text_frame.text for sh in grp.shapes)   # legend squares
    ch = next(sh for sh in grp.shapes if getattr(sh, 'has_chart', False) and sh.has_chart).chart
    assert ch.plots[0].series[0].data_labels.show_percentage


@need_decks
def test_arrow_timeline_from_profile():
    d = sibc_build.Deck(*MS)           # Crocadialed profile sets timeline_style = arrow
    s = d.content_slide('Test', 'A takeaway')
    d.stack(s, d.left, 4.5, [dict(header='Timeline', timeline=[('2006', 'A'), ('2007', 'B'), ('2022', 'C')])])
    assert any(sh.shape_type == 1 and 'homePlate' in sh._element.xml for sh in s.shapes)


@need_decks
def test_two_line_takeaway_moves_content_down():
    d = sibc_build.Deck(*GS)
    d.content_slide('Test', 'A takeaway')
    one = d.cur_top
    d.content_slide('Test', ' '.join(['A much longer takeaway that keeps going'] * 6))
    assert d.cur_top > one


@need_decks
def test_inspector_learns_content_area_and_spacing(tmp_path):
    import subprocess
    out = tmp_path / 'p.json'
    subprocess.run([sys.executable, os.path.join(ROOT, 'scripts', 'inspect_template.py'), GS[0], '--out', str(out)],
                   capture_output=True, check=True)
    p = json.load(open(out))
    assert p['bullet_space_after'] == 0
    assert 0.9 <= p['margins']['top'] <= 1.1                        # Deck_vFF content starts near 1.0"
    series = p['palette']['series']
    assert 'EF3E43' not in series or 'EF3F43' not in series         # near-duplicate reds collapsed


@need_decks
@pytest.mark.parametrize('style', sibc_build.Deck.TIMELINE_STYLES)
def test_every_timeline_style_draws_without_overlapping_boxes(style):
    d = sibc_build.Deck(*MS)
    s = d.content_slide('Test', 'A takeaway')
    ev = [dict(date=str(2000 + i), title=f'Event {i}', text='Something happened that matters to the story') for i in range(5)]
    before = len(s.shapes)
    d.stack(s, d.left, 4.6, [dict(header='Timeline', timeline=ev, style=style, flex=1)])
    assert len(s.shapes) > before + 5
    boxes = [(sh.left, sh.top, sh.width, sh.height) for sh in s.shapes
             if sh.shape_type == 1 and 'prstDash' in sh._element.xml and sh.has_text_frame and sh.text_frame.text.strip()]
    for i, a in enumerate(boxes):
        for b in boxes[i + 1:]:
            overlap = a[0] < b[0] + b[2] and b[0] < a[0] + a[2] and a[1] < b[1] + b[3] and b[1] < a[1] + a[3]
            assert not overlap, f'{style}: callout boxes overlap'
