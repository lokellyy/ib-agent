# IB Slide Agent

An AI agent skill that builds investment banking slides and decks the way a strong analyst would: right layout, tight writing, clean numbers, and charts that follow house style, inside whatever firm template you give it.

It started as a tool for Notre Dame SIBC (Student International Business Council) strategic advisory projects, trained on five real SIBC decks. The goal now is a general investment banking agent that handles both the **deck** and the **model** behind it.

## What it does today (v1.1)

- **Learns any template.** `inspect_template.py` reads a .pptx or .potx and pulls out its layouts, colors, fonts, margins, and spacing into a profile.
- **Builds slides inside that template.** `ib_build.py` has a `Deck` class with recipes for company overviews, football fields, stock charts, comps tables, DCF summaries, timelines, doughnut and bar charts, icon lists, and recommendation slides.
- **Checks the work.** `check_deck.py` flags house-style problems (takeaways, number formats, sources, fonts). `whitespace.py` measures empty space against real decks.
- **Knows the style rules.** `references/house-style.md` and `references/slide-patterns.md` hold the writing, number, and chart rules, measured from real decks.

It is packaged as a Claude skill (`SKILL.md`), so an agent reads the rules, inspects the template, builds the deck, and checks it.

## Quick start

```bash
python -m venv .venv && source .venv/bin/activate
pip install -e ".[test]"                            # or: pip install -r requirements.txt
python scripts/setup_fonts.py                       # once, for Garamond previews
python scripts/inspect_template.py path/to/template.pptx
pytest -q
```

The tests build every slide type into the bundled generic template (`assets/templates/`), so they
run without the private reference decks. GitHub Actions runs them on every push.

To use it as a Claude skill, zip the folder and upload it, or point Claude Code at this repo and ask for a deck.

## Layout

```
SKILL.md                 agent instructions and workflow
CHANGELOG.md
scripts/                 builder, template inspector, checkers
references/              house style, slide patterns, reference slides and profiles
tests/                   builder tests and density scenarios
assets/fonts/            EB Garamond (open license, see EBGaramond-LICENSE.txt)
models/                  financial models (coming soon)
```

## Roadmap

- **General IB, not just SIBC.** Rename and reorganize so SIBC is one style profile among several (bulge bracket, boutique, generic clean).
- **Models.** Learn from real DCF, comps, LBO, and M&A models, build them in Excel with live formulas, and link model outputs straight into slides.
- **Full pitch book flow.** Situation overview, company profile, market, valuation, recommendation.
- **More slide types.** Precedent transactions, sum-of-the-parts, sources and uses, pro forma ownership, sensitivity tables.
