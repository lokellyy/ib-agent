# Models

Financial models the agent learns from and builds.

## Examples (`examples/`)

| File | Company | What it is |
|---|---|---|
| `TSMC_vFF.xlsx` | TSMC (TSM) | Standalone buy case: 3 statements, PxQ revenue build by chip node, debt schedule, comps, WACC, DCF |
| `Project_Crocadialed.xlsx` | Crocs (CROX) + Wolverine (WWW) | Acquisition: two full models, comps, precedents, DCF, LBO, DEV, synergies, accretion / dilution, ROIC |
| `Team_Alyssa_Model_V59.xlsx` | DraftKings (DKNG) | Predictions JV: segment model, comps, precedents, DCF, LBO, JV bottom-up and top-down builds, SOTP |

These are public student models from Notre Dame SIBC projects.

How they are built, and the patterns the agent follows, are written up in `references/models/`.

## Generated examples (`generated/`)

Built by `scripts/model_build.py` from the specs in `specs/` and recalculated with LibreOffice
(zero formula errors, every check at zero). The company and numbers are illustrative, made up for
testing.

| File | Spec | What it shows |
|---|---|---|
| `ACME_Model.xlsx` | `specs/acme.yaml` | Standalone: 3 statements, schedules, WACC, DCF with sensitivities, comps, precedents, LBO, SOTP, football field |
| `ACME_WIDG_Merger.xlsx` | `specs/acme_widg_merger.yaml` | Adds a target company, synergies, accretion / dilution, sources and uses, ownership, leverage, ROIC |

Rebuild: `python scripts/model_build.py models/specs/acme.yaml -o models/generated/ACME_Model.xlsx --recalc`
