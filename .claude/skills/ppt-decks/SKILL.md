---
name: ppt-decks
description: Build and revise executive banking PowerPoint decks from source-bound JSON, with editable charts and tables. Use for ALCO, Board, CFO, NIM, funding, peer comparisons, or local corporate style setup.
---

# PowerPoint decks

Read only this file when the skill triggers. For an ordinary deck, consult only the compact references needed: [layouts](references/layouts.md), [spec schema](references/spec-schema.md), [style rules](references/style-rules.md). Do not load archived references or examples by default.

The canonical package is `.claude/skills/ppt-decks/`; the optional `.github/skills/ppt-decks/` copy is installer-managed. Commands below run from the repository root with the project's virtual-environment Python. One-time [setup](README.md): Windows Store Python, C: venv, scoped pip `--trusted-host`, no admin; LibreOffice/PDFium are only for final grid QA.

**PENDING CNB STYLE GUIDE:** shipped styling is provisional. Real corporate data stays blocked until local [corporate setup](references/corporate-setup.md) passes. Never label real data synthetic to bypass the gate.

## New deck

1. Outline the audience's decision and each slide's supported takeaway. Read titles in sequence; one message per slide. Keep material uncertainty visible.
2. Write a short JSON spec with layout types and source references. Use source JSON observations, derived calculations and independent reconciliations; bind every numeric claim. `assets/example.spec.json` and `assets/example.data.json` are optional synthetic examples.
3. Build, then run the structural/numeric check (no rendering by default):

```text
python .claude/skills/ppt-decks/scripts/build_deck.py corporate-local/deck.spec.json --output corporate-local/deck.pptx --ratio 4:3
python .claude/skills/ppt-decks/scripts/check_deck.py corporate-local/deck.pptx --spec corporate-local/deck.spec.json
```

4. Fix only flagged spec fields; correct source data only against evidence. Rebuild and recheck for at most **two repair rounds**, then stop and report unresolved findings. Never waive a tie failure or shrink fonts.
5. After checks pass, render **once** for final visual QA and inspect the grid:

```text
python .claude/skills/ppt-decks/scripts/render_grid.py corporate-local/deck.pptx --output corporate-local/grid.png --max-px 1600
```

Check message/evidence agreement, legibility, collisions and required disclosures. A failed visual review remains unresolved; do not start an open-ended render loop. Missing LibreOffice or render dependencies leaves final visual QA incomplete. Do not claim ready until required review is complete; final corporate acceptance includes human PowerPoint review.

## Revision

Preserve old/new specs **and source-data snapshots**. Compare before building; data changes can affect slides whose spec text is unchanged:

```text
python .claude/skills/ppt-decks/scripts/diff_spec.py old.spec.json new.spec.json --old-data old.data.json --new-data new.data.json
```

Build/check the full deck as above; these commands do not render. For final QA, pass the diff's affected one-based list to `render_grid.py --slides 1,3` (example). Keep unchanged-slide review evidence. Config/template changes require all slides; if historical data is unavailable, use the conservative full-slide result. Apply the same two-round repair cap and one final render.

## Invariants

- Default 4:3 (10 × 7.5 in); 16:9 (13.333 × 7.5 in) only when requested, with its own layout. Never stretch a completed slide or use a wrong-ratio template.
- Native editable charts/tables only; no chart screenshots, image tables or pasted dashboards. Source-bound figures, explicit periods/units/basis and independent totals must agree.
- Analytical titles state supported conclusions; covers/dividers and factual appendix setup may name a subject. No filler, decorative icons/cards/gradients or repetitive title-and-bullets decks.
- Peer medians exclude CNB; rank includes CNB plus peers with declared direction and ties. GSIB median is separate. Lead with ratios; NIM/efficiency default to FTE, with matching explicit exceptions and visible FTE disclosure.
- `assets/brand.json` is the sole shipped design configuration. Use `--brand corporate-local/brand.json` on build/check for local overrides. Preserve actual master/layout/logo/disclosures; real builds require the approved ratio-specific template hash.
- Corporate originals remain outside the repo. Corporate-derived configuration, outputs and reports stay local and ignored, never committed; this includes synthetic output built with a corporate template.

## Do not

- Write python-pptx/layout code, read scripts/templates, inspect packages, or render before final QA during ordinary deck work. Use existing commands; report unsupported requirements instead of rewriting the engine.
- Read corporate originals, their text or renders. Setup uses only privacy-safe inventory and human-supplied sanitized design rules.
- Expand the routine load with archives, add frontmatter keys, or change the build/check/render sequence during corporate setup.

Return output locations, structural/numeric results, visual-review status and unresolved limits. A lint pass alone does not establish distribution readiness.
