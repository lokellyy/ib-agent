# Changelog

## v1.2.1 (2026-12-02): IB Agent

- Renamed the project to **IB Agent** (skill name `ib-agent`, package `ib-agent`) so the name covers
  both decks and financial models. Nothing else changed; `ib_build.py` and the `sibc_build.py` shim
  work as before.
- README now shows real output: slides and a model sheet built from the example spec.

## v1.2 (2026-12-02): models, and slides built from them

The skill is now `ib-slides`, a general investment banking agent for both decks and models. SIBC is
one style profile.

### Rename and style profiles
- Skill renamed to `ib-slides`; `sibc_build.py` is now `ib_build.py`, with a `sibc_build.py` shim so
  old build scripts still work.
- `references/house-style.md` holds the shared rules. SIBC template details moved, word for word, to
  `references/styles/sibc.md`. No measured rule changed.
- New `references/styles/generic-ib.md` and a generic bank template (`assets/templates/generic-ib.pptx`,
  built by `scripts/make_generic_template.py`) for decks with no firm template.

### Models
- `model_build.py` builds a full model from a YAML (or JSON) spec in the architecture of the real SIBC
  models: Master with a case switch, three statements, revenue / NWC / PP&E / equity / debt schedules,
  WACC, DCF with closed-form sensitivity tables, comps, precedents, LBO, sum of the parts, football
  field, and for deals: synergies, accretion / dilution, financing case switch, sources and uses,
  ownership, leverage and ROIC.
- Every rule in `references/models/lessons.md` is built in: color code assigned from each formula, no
  hard-codes in formulas, EDATE dates, tax on pre-tax income, inventory and payables days on COGS,
  checks summed on Master, a notes column, terminal value share flagged, football field ranges taken
  from the sensitivities.
- `recalc.py` recalculates any workbook with LibreOffice headless (two passes for the circular debt
  schedule) and lists formula errors. Example models in `models/generated/` recalculate with zero
  errors and every check at zero.
- `check_model.py` checks any model against the lessons. On the three SIBC examples it finds the
  documented mistakes (`=-F22*(0.21)`, "Syndergies", "Lont-Term Debt", `=G30+365`).

### Slides
- `model_slides.py`: football field, DCF, sensitivity, comps, precedents, sum of the parts, sources
  and uses, and accretion / dilution slides read straight from a model.
- New `Deck` methods: `sensitivity_table`, `sources_uses`, `ownership`, `precedents_table`,
  `sotp_bridge`.
- Table cells keep their font size when empty (padding rows no longer grow) and bold numbers
  right-align. Text is measured with Arial where Liberation Sans is missing (macOS, Windows).

### Install and test
- `pyproject.toml` (flat modules from `scripts/`, command-line tools such as `ib-build-model`,
  `ib-check-model`, `ib-recalc`), `requirements.txt`, and GitHub Actions running the tests.
- Tests build every slide type into the generic template, so they run without the private decks.
  `check_deck.check()` now returns issues for use in code.

## v1.1 (2026-09-25): denser, closer to the real SIBC decks

Driven by five real SIBC decks now kept in `references/decks/` (favorites: Crocadialed, Deck_vFF)
and by rendering test slides through PowerPoint for Mac.

### Less white space
- **Calibrated text heights** (`sibc_build.py`). 96 real SIBC bullets were rendered in both
  favorite templates and measured: line pitch is 1.20× the font size and fonts match within 0.5%.
  v1 wrapped 3% early, multiplied by 1.03 and added padding in three places, which left about
  0.2" unused under every text block. Now it wraps at 99% with a 0.03" pad
  (`LINE_PITCH`, `WRAP`, `TEXT_PAD`).
- **Content starts where the template starts it.** `inspect_template.py` learns `margins.top`
  and `margins.bottom` from finished slides (Crocadialed 1.28", Deck_vFF 0.98"), replacing the
  fixed 1.35" that wasted about 0.35" on Goldman templates. A takeaway that wraps to two lines
  pushes that slide's content down automatically (`Deck.cur_top`).
- **Bullet spacing follows the template**: `bullet_space_after` is learned from finished slides
  (Morgan Stanley 6pt, Goldman 0pt).
- **Legend-style doughnuts** (new default for doughnuts, `_pie_legend`): legend left, % inside
  the slices, total in the hole, circle as tall as its block, as in Crocadialed s6 and Deck_vFF
  s5. Pies keep the outside labels. Override with `pie_labels=`.
- **Arrow-band timeline** (`timeline_style: "arrow"`), the Crocadialed style: a compact filled
  band with dates inside and text below.

### Company overview feedback (2026-09-25, round 2)
- Revenue charts: **3 actual + 3 estimate years**; estimate bars in a solid, slightly different
  shade from the template (`palette.estimate`, `Deck.estimate_color`) instead of 50% transparency.
  The estimate CAGR arrow uses the same shade.
- Company Snapshot **rotates between icon rows and bullets** across overviews (pipeline `style: auto`).
- The revenue-mix doughnut takes more of its section (legend layout plus a wider chart share).

### Round 3 (2026-09-26)
- **Four timeline styles**, selectable per timeline or by profile default: `line` (v1 original),
  `arrow` (Crocadialed s6), `arrow_callouts` (Deck_vFF s8), `milestones` (Team Aray s7). The callout
  styles give each side's boxes equal slots, so boxes never overlap and each box stays over its date.
- **Margin line through every estimate bar.** Estimate-year margins come from consensus operating
  income plus D&A held flat, or are held flat from the prior year, and are reported as assumptions.

### Fixes
- **Sources line drawn zero-width** in templates with a learned `sources_pos` (every Crocadialed
  slide): `content_slide` moved the placeholder without keeping its size. Fixed.
- **Near-duplicate palette colors** (Deck_vFF had BF0B0E/C00000 and EF3F43/EF3E43) made two slices
  look the same. The inspector now collapses colors within an RGB distance of 60.

### Tools and docs
- `whitespace.py --profile` scores density on the template's own content area.
- `house-style.md` and `slide-patterns.md`: resolved the conflicts found in the reference study
  (Key Financials as dashed boxes in Morgan Stanley templates, legend doughnuts, the company
  overview takeaway as an identity sentence, timeline styles, template-driven bullet spacing).
- New: `references/decks/` (README, profiles, company overview exemplars),
  `references/company-overview-patterns.md`, `tests/` (builder tests plus the density scenario deck).

### Measured effect (PowerPoint renders, profile-aware scoring)
| Slide | v1 | v1.1 | Reference |
|---|---|---|---|
| Company overview test slide, Crocadialed template | 43% | 47% | Crocadialed s6: 55% |
| Company overview test slide, Deck_vFF template | 39% | 42% | Deck_vFF s5: 54% |
| CROX overview from SEC data, Crocadialed template | 46% | 51% | Crocadialed s6: 55% |
| BellRing overview from SEC data, Deck_vFF template | 44% | 46% | Deck_vFF s5: 54% |

The rest of the gap to the references is content the builder can't make up: headshots, logos,
estimate years and fuller text. The company overview check asks for those instead of padding.

### Compatibility
The public API is unchanged: every v1 call still works. Visible changes: doughnut labels (use
`pie_labels='outside'` for the v1 look), tighter vertical spacing, and content starting higher in
templates whose finished slides start higher. Profiles from v1 still load: missing keys fall back
to the v1 defaults (6pt bullets, line timeline, 1.35" top).
