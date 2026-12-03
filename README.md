# IB Agent

**An investment banking agent for decks and financial models.** It builds the Excel model and the pitch book slides that come from it, the way a strong analyst would. Models have live formulas, bank color coding and checks that tie out. Slides follow a measured house style inside whatever firm template you give it, and every number on a valuation slide traces back to a model cell.

It started as a tool for Notre Dame SIBC (Student International Business Council) strategic advisory projects, trained on five real SIBC decks and three real SIBC models. SIBC is now one style profile; a generic bank profile covers everything else.

## See it

Everything below was built by this repo from one short spec (`models/specs/acme.yaml`, an illustrative company), with no hand edits.

**The model.** Live formulas in bank colors: blue inputs, black formulas, green links to other sheets. The active case comes from one switch on `Master`.

![Income statement sheet from the generated model](docs/images/model-income-statement.png)

**The slides.** Built by `model_slides.py`, which reads each number from the model above.

| Football field | DCF summary |
|---|---|
| ![Football field slide](docs/images/slide-football-field.png) | ![DCF slide](docs/images/slide-dcf.png) |
| **DCF sensitivity** | **Accretion / dilution** |
| ![Sensitivity slide](docs/images/slide-sensitivity.png) | ![Accretion and dilution slide](docs/images/slide-accretion-dilution.png) |

## How it works

```mermaid
flowchart LR
    A[YAML spec<br/>historicals + assumptions] --> B[model_build.py<br/>Excel model, live formulas]
    B --> C[recalc.py<br/>LibreOffice, zero errors]
    C --> D[check_model.py<br/>colors, hard-codes, checks]
    D --> E[model_slides.py<br/>valuation slides from the model]
    T[Firm template .pptx] --> F[inspect_template.py<br/>style profile]
    F --> E
    E --> G[check_deck.py<br/>house style check]
```

## What it does (v1.2)

**Models**
- **Builds a full model from a short YAML spec.** `model_build.py` writes the three statements and their schedules (revenue by segment, working capital, PP&E, equity, debt with revolver, sweep and a circularity switch), WACC, a DCF with sensitivity tables, trading comps, precedents, an LBO, sum of the parts and a football field. Give it a target and it adds synergies, accretion / dilution, sources and uses, pro forma ownership and leverage.
- **Bank conventions throughout.** Blue inputs, black formulas, green links to other sheets. Every forecast driver has Street / Bull / Bear rows wired to one case switch on `Master`. No numbers typed inside formulas. Balance and cash checks in every year, summed into one cell.
- **Recalculates and proves it.** `recalc.py` runs LibreOffice headless and reports any formula error. The example models recalculate with zero errors and every check at zero.
- **Checks any model.** `check_model.py` flags broken color code, hard-codes inside formulas, `+365` date rolls, case rows that ignore the switch, unused inputs, non-zero checks and typos in labels. On the real SIBC models it finds the mistakes written up in `references/models/lessons.md`.

**Slides**
- **Learns any template.** `inspect_template.py` reads a .pptx or .potx and pulls out its layouts, colors, fonts, margins and spacing into a profile. No template? Use the bundled generic bank template.
- **Builds slides inside that template.** `ib_build.py` has a `Deck` class for company overviews, football fields, stock charts, comps, DCF summaries, timelines, charts, sensitivity tables, sources and uses, pro forma ownership, precedent transactions and sum of the parts.
- **Builds valuation slides straight from a model.** `model_slides.py` reads a model by row label and makes the football field, DCF, sensitivity, comps, precedents, SOTP, sources and uses and accretion / dilution slides.
- **Checks the work.** `check_deck.py` flags house-style problems (takeaways, number formats, sources, fonts). `whitespace.py` measures empty space against real decks.

It is packaged as a Claude skill (`SKILL.md`, skill name `ib-agent`), so an agent reads the rules, builds the model and the deck, and checks both.

## Quick start

```bash
python -m venv .venv && source .venv/bin/activate
pip install -e ".[test]"
pytest -q
```

Model recalculation needs LibreOffice (`brew install --cask libreoffice` on a Mac, `apt-get install libreoffice-calc` on Linux). Tests that need it are skipped when it is missing.

Build, recalculate and check the example model:

```bash
python scripts/model_build.py models/specs/acme.yaml -o ACME_Model.xlsx --recalc
python scripts/check_model.py ACME_Model.xlsx --recalc
```

Turn it into slides in the generic template:

```python
import sys; sys.path.insert(0, 'scripts')
from ib_build import Deck
from model_slides import ModelData, football_field_slide, dcf_slide, sensitivity_slide

m = ModelData('ACME_Model.xlsx')
d = Deck('assets/templates/generic-ib.pptx', 'assets/templates/generic-ib.profile.json')
football_field_slide(d, m)
dcf_slide(d, m)
sensitivity_slide(d, m)
d.save('Valuation.pptx', chartbook='Valuation_Charts.xlsx')
```

To use it as a Claude skill, zip the folder and upload it, or point Claude Code at this repo and ask for a model or a deck.

## Layout

```
SKILL.md                 agent instructions and workflow
scripts/
  ib_build.py            slide builder (Deck class); sibc_build.py is a shim for old scripts
  model_build.py         model builder (with model_valuation.py, model_lbo.py, model_deals.py)
  model_slides.py        slides that read their numbers from a model
  recalc.py              headless LibreOffice recalculation and error scan
  check_model.py         model checker
  check_deck.py          deck checker
  inspect_template.py    template to profile
  whitespace.py          slide density meter
references/
  house-style.md         shared slide rules
  styles/                style profiles: sibc.md, generic-ib.md
  slide-patterns.md      slide recipes
  models/                how the real SIBC models are built, and the lessons from them
  decks/                 reference slide images and template profiles
models/
  examples/              three real SIBC models (TSMC, Crocs + Wolverine, DraftKings)
  specs/                 example model specs (illustrative company)
  generated/             models built from those specs, recalculated
assets/                  generic bank template, EB Garamond font
docs/images/             README screenshots (built from models/specs/acme.yaml)
tests/                   slide, model, checker and model-to-slide tests (run in CI)
```

## Tech stack

| Part | Tool |
|---|---|
| Language | Python 3.10+ |
| Excel models | `openpyxl` (writes live formulas), LibreOffice headless (recalculation) |
| Slides | `python-pptx`, `lxml`, `pillow` |
| Specs | YAML or JSON (`pyyaml`) |
| Agent | Claude skill (`SKILL.md`), works in Claude Code or claude.ai |
| Tests and CI | `pytest`, GitHub Actions |

## Roadmap

- More model inputs pulled from filings automatically (10-K tables into the spec).
- A price-by-financing-mix matrix for merger models.
- A full pitch book flow that builds the model, the valuation section and the recommendation in one run.
- More slide types: buyer universe strips, Street vs. Management cases from the model.
