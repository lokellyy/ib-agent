#!/usr/bin/env python3
"""Measure white space on rendered slides.

Usage: python whitespace.py slide-1.jpg [slide-2.jpg ...] [--chart 3,5] [--profile profile.json] [--top 1.3] [--bottom 6.9] [--json]
  --profile takes the content area (margins top/bottom/left/right) from the template profile, so
  templates whose content starts higher (Deck_vFF: 0.98") are scored on their real content area.
  --chart lists slide numbers (1-based, in the order given) that are full-slide charts
  (stock chart, football field); they get the lighter chart target.

Splits the content area (between the takeaway and the footer) into 0.1" cells, marks a cell
blank if it has no ink, and reports per slide:
  fill     share of cells with ink
  hole     the largest empty rectangle, in inches (w x h) and square inches
  bottom   empty space between the lowest content and the bottom of the content area
Past SIBC decks: see references/house-style.md section 12 for the targets.
"""
import sys, json, argparse
from PIL import Image

def largest_blank_rect(grid, min_side=10):
    """Largest rectangle of True cells whose sides are both at least min_side cells (1" by default),
    so ragged line ends and thin gutters don't count as empty areas. Returns (area, w, h, x, y)."""
    if not grid: return (0, 0, 0, 0, 0)
    cols = len(grid[0]); heights = [0] * cols; best = (0, 0, 0, 0, 0)
    for r, row in enumerate(grid):
        for c in range(cols):
            heights[c] = heights[c] + 1 if row[c] else 0
        stack = []
        for c in range(cols + 1):
            h = heights[c] if c < cols else 0
            start = c
            while stack and stack[-1][1] >= h:
                s, sh = stack.pop()
                area = sh * (c - s)
                if area > best[0] and sh >= min_side and (c - s) >= min_side:
                    best = (area, c - s, sh, s, r - sh + 1)
                start = s
            stack.append((start, h))
    return best

def measure(path, top=1.3, bottom=6.9, left=0.15, right=0.15, thresh=238):
    im = Image.open(path).convert('L')
    W, H = im.size
    ppi = W / 10.0 if abs(W / H - 4 / 3) < 0.02 else W / 13.333
    slide_w = W / ppi
    cell = max(1, int(round(ppi * 0.1)))
    x0, x1 = int(left * ppi), int((slide_w - right) * ppi)
    y0, y1 = int(top * ppi), int(bottom * ppi)
    px = im.load()
    grid = []
    for y in range(y0, y1 - cell + 1, cell):
        row = []
        for x in range(x0, x1 - cell + 1, cell):
            blank = True
            for yy in range(y, y + cell):
                for xx in range(x, x + cell):
                    if px[xx, yy] < thresh: blank = False; break
                if not blank: break
            row.append(blank)
        grid.append(row)
    total = sum(len(r) for r in grid)
    ink = sum(1 for r in grid for v in r if not v)
    area, w, h, cx, cy = largest_blank_rect(grid)
    last_ink = max((i for i, r in enumerate(grid) if not all(r)), default=-1)
    return dict(slide=path, fill=round(ink / total, 3), hole_w=round(w * 0.1, 1), hole_h=round(h * 0.1, 1),
                hole_sqin=round(area * 0.01, 2), hole_at=(round(left + cx * 0.1, 1), round(top + cy * 0.1, 1)),
                bottom_gap=round((len(grid) - 1 - last_ink) * 0.1, 1))

def main():
    ap = argparse.ArgumentParser(); ap.add_argument('images', nargs='+')
    ap.add_argument('--top', type=float, default=1.3); ap.add_argument('--bottom', type=float, default=6.9)
    ap.add_argument('--json', action='store_true'); ap.add_argument('--chart', default='')
    ap.add_argument('--profile', default=None)
    a = ap.parse_args()
    charts = {int(c) for c in a.chart.split(',') if c.strip()}
    top, bottom, left, right = a.top, a.bottom, 0.15, 0.15
    if a.profile:
        import json as _j
        m_ = _j.load(open(a.profile))['margins']
        top, bottom, left, right = m_['top'] - 0.05, m_['bottom'] + 0.02, max(m_['left'] - 0.1, 0.05), max(m_['right'] - 0.1, 0.05)
    res = [measure(p, top, bottom, left, right) for p in a.images]
    if a.json: print(json.dumps(res)); return
    # Targets = as dense as the better half of past SIBC slides (156 content slides measured).
    # Measured on 156 past content slides: grid slides fill a median 56% (largest 1"+ gap ~1.1 sq in);
    # full-slide charts fill a median 38%. Targets sit at the typical past slide.
    TARGET = {'grid': dict(fill=0.50, hole=2.5, bottom=0.2), 'chart': dict(fill=0.33, hole=4.0, bottom=0.2)}
    bad = 0
    for i, r in enumerate(res, 1):
        kind = 'chart' if i in charts else 'grid'
        t = TARGET[kind]; flag = []
        # Wasted space = an empty patch or an empty bottom band. Low fill alone is only a warning,
        # since charts carry some natural white space inside them.
        if r['hole_sqin'] > t['hole']: flag.append(f"EMPTY AREA over {t['hole']} sq in at {r['hole_at']}")
        if r['bottom_gap'] > t['bottom']: flag.append('EMPTY BOTTOM')
        warn = [f"light (fill under {t['fill']:.0%}): add substance if the slide looks thin"] if r['fill'] < t['fill'] else []
        bad += bool(flag)
        status = ' / '.join(flag) if flag else ('OK' + (', ' + warn[0] if warn else ''))
        print(f"{r['slide']} [{kind}]: fill {r['fill']:.0%} | largest hole {r['hole_w']}x{r['hole_h']}in "
              f"({r['hole_sqin']} sq in) | bottom gap {r['bottom_gap']}in  {status}")
    print(f"\n{bad} slide(s) waste space and need rework." if bad else "\nNo slide wastes space.")


if __name__ == '__main__':
    main()
