# CLAUDE.md: IB Slide Agent

Hand-off notes for Claude Code. Read this first.

## What this is
A Claude skill (`SKILL.md` + `scripts/` + `references/`) that builds PowerPoint decks in Notre Dame SIBC house style inside a partner firm's template. Version 1.1 (see CHANGELOG.md). Main code: `scripts/sibc_build.py` (~137 KB, `Deck` class), `scripts/inspect_template.py`, `scripts/check_deck.py`, `scripts/whitespace.py`. Slide references: `references/house-style.md`, `references/slide-patterns.md`, `references/company-overview-patterns.md`, and per-slide JPEGs of five real SIBC decks in `references/decks/slides/`.

The owner is Liam, a Notre Dame finance + CS student. He wants this to become **a general investment banking agent that is excellent at both decks and financial models**, kept on his public GitHub as a portfolio piece.

## Models (new)
- Three real SIBC models are in `models/examples/` (TSMC standalone, Crocs + Wolverine merger, DraftKings JV). They are public and committed on purpose.
- How they are built is written up in `references/models/`: `architecture.md` (tab order, case switch, color code, links, checks), `operating-model.md`, `valuation.md`, `deals.md`, `lessons.md` (mistakes to avoid). Read these before any model work.
- The original reference `.pptx` decks are NOT in the repo (large). Tests that need them are skipped. Liam can drop them into `references/decks/` locally; they are gitignored.

## Build plan (in order)
1. **Rename and generalize.** Rename the skill to `ib-slides` (SKILL.md name, description, wording). Keep SIBC as a named style profile, not the whole identity. Rename `sibc_build.py` to `ib_build.py` and keep a `sibc_build.py` shim so old imports work. Add a "Financial models" section to SKILL.md pointing at `references/models/README.md`.
2. **Style profiles.** Move SIBC-specific slide rules into `references/styles/sibc.md`; write `references/styles/generic-ib.md` for clean bank-style decks when no template is given.
3. **Installable and tested.** Add `requirements.txt` (python-pptx, openpyxl, pytest) and `pyproject.toml`. Tests that build each slide type into a blank template so they run without the private decks. GitHub Actions to run tests.
4. **Model builder.** Add `scripts/model_build.py` (openpyxl) that writes models in the exact architecture of `references/models/architecture.md`: Master with case selector, 4-row case blocks with OFFSET, blue inputs / black formulas / green links, live Excel formulas (no hardcoded results), balance and cash checks. Start with a 3-statement model + DCF + comps from a small JSON/YAML spec of historicals and assumptions; then add WACC, precedents, LBO, accretion/dilution, SOTP. Apply every rule in `lessons.md`.
5. **Model checker.** `scripts/check_model.py`: color-code check, hardcodes inside formulas, balance check, unused inputs, spelling in labels, broken case wiring. Run it on the three examples as a test.
6. **Link models to slides.** Football field, DCF summary, comps table, accretion/dilution and sensitivity slides read their numbers straight from a model file.
7. **New slide types:** precedent transactions, sum-of-the-parts, sources & uses, pro forma ownership, sensitivity tables.
8. Keep CHANGELOG.md and README.md current. Plain, simple language. No em dashes.

## Rules
- Do not commit the full reference `.pptx` decks.
- Recalculate generated models (LibreOffice headless) and confirm zero formula errors before saying a model is done.
- Keep the measured slide style rules; change them only with evidence from reference decks.
