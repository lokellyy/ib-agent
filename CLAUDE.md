# CLAUDE.md: IB Slide Agent

Hand-off notes for Claude Code. Read this first.

## What this is
A Claude skill (`SKILL.md` + `scripts/` + `references/`) that builds PowerPoint decks in Notre Dame SIBC house style inside a partner firm's template. Version 1.1 (see CHANGELOG.md). Main code: `scripts/sibc_build.py` (~137 KB, `Deck` class), `scripts/inspect_template.py`, `scripts/check_deck.py`, `scripts/whitespace.py`. Reference material: `references/house-style.md`, `references/slide-patterns.md`, `references/company-overview-patterns.md`, and per-slide JPEGs of five real SIBC decks in `references/decks/slides/`.

The owner is Liam, a Notre Dame finance + CS student. He wants to turn this into **a general investment banking agent that is excellent at both decks and financial models**, and keep it on his public GitHub as a portfolio piece.

## Important context
- The original reference `.pptx` decks are NOT in this repo (they are large). Tests that need them are skipped. Liam can drop them into `references/decks/` locally; they are gitignored.
- Liam will provide public financial models (DCF, comps, LBO, M&A, etc.) later. Put them in `models/`. `.xlsx` files there are gitignored by default; ask Liam before force-adding any.

## Build plan (in order)
1. **Rename and generalize.** Rename the skill to `ib-slides` (SKILL.md name, description, and wording). Keep SIBC as a named style profile, not the whole identity. Rename `sibc_build.py` to `ib_build.py` and keep a `sibc_build.py` shim so old code still imports.
2. **Style profiles.** Move SIBC-specific rules into `references/styles/sibc.md`; write a `references/styles/generic-ib.md` for clean bank-style decks when no template is given. The builder should choose rules from the active profile.
3. **Make it installable and tested.** Add `requirements.txt` (python-pptx, openpyxl, pytest, etc.) and `pyproject.toml`. Add tests that build each slide type into a blank template (so tests run without the private decks). Add GitHub Actions to run tests.
4. **Models (once Liam provides them).** Study each model's structure (tabs, assumptions, formulas, outputs) and write `references/models/<type>.md` patterns, like the slide patterns. Then add `scripts/model_build.py` using openpyxl to build DCF, trading comps, precedent transactions, LBO, and accretion/dilution models with live Excel formulas (not hardcoded values), blue inputs and black formulas, and a checks tab.
5. **Link models to slides.** Football field, DCF summary, comps table, and sensitivity slides should read their numbers from a model file.
6. **New slide types:** precedent transactions, sum-of-the-parts, sources & uses, pro forma ownership, sensitivity tables.
7. Keep CHANGELOG.md and README.md current. Plain, simple language. No em dashes.

## Rules
- Do not add the full reference `.pptx` decks or `.xlsx` models to git without asking Liam.
- Keep the existing measured style rules; change them only with evidence from reference decks.
