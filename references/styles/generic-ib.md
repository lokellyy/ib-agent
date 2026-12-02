# Style profile: Generic IB

A clean bank-style deck for when the user has no firm template and the work is not an SIBC
project. Everything in `references/house-style.md` still applies (anatomy, writing, numbers,
charts, density). This file says what the generic template looks like and how a pitch book is
ordered.

## Template and profile

- Template: `assets/templates/generic-ib.pptx` (rebuild with `python scripts/make_generic_template.py`).
- Profile: `assets/templates/generic-ib.profile.json`.

```python
from ib_build import Deck
d = Deck('assets/templates/generic-ib.pptx', 'assets/templates/generic-ib.profile.json')
```

Tell the user once that the deck uses the generic look, not their firm's branding.

## Look

| Element | Generic IB |
|---|---|
| Page | 4:3 (10" x 7.5"), 0.3" side margins |
| Font | Arial throughout |
| Title | 20pt bold black, top left |
| Takeaway | 11pt bold navy, one line (two at most), under the title |
| Title rule | 1.5pt navy line across the page under the takeaway; content starts at 1.2" |
| Footer | thin gray rule at 6.98", sources 8pt regular bottom left, page number bottom right |
| Divider | navy band across the middle with the section name in white bold |
| Palette | navy 0B2D5B (primary), blue 2E75B6, slate 7F8FA6, sky 9DC3E6, gold C9A227 (sparingly), gray A6A6A6 |
| Two-series pairs | navy and sky blue |
| Dotted callouts | 1pt navy dash |
| Charts | 9pt labels, no value axis on bars, negatives in parentheses |
| Bullets | 4pt after each bullet |
| Speaker notes | required on every content slide |

## Numbers

- One decimal on $ figures, percentages and multiples in tables and labels ($4.2bn, 21.0%, 11.2x).
- Negatives in parentheses, thousands separators always, units in the section header.
- Dollar amounts in millions on backup tables ($mm), billions on summary slides ($bn).

## Standard storyline (sell-side or strategic pitch book)

1. Title slide (project name, "Discussion Materials", month and year)
2. Executive summary (situation, key numbers, recommendation in one page)
3. Company overview (snapshot, key financials, revenue mix, management, timeline)
4. Annotated stock chart and shareholder base
5. Industry overview and trends
6. Valuation: football field, trading comps, precedent transactions, DCF, LBO where relevant
7. Strategic alternatives or buyer universe, each with pros and cons
8. Transaction considerations: sources and uses, pro forma ownership, accretion / dilution
9. Recommendation and next steps
10. Appendix: model output, WACC, full comps and precedent tables, sensitivity tables

A buy-side or financing pitch drops section 7 and puts the transaction section right after
valuation.
