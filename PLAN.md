# Plan

## Scope and design direction

Build a self-contained, git-portable PowerPoint skill at .claude/skills/ppt-decks, with Claude Code and Copilot discovery copies generated locally. The single design direction is a restrained financial editorial style: white canvas, dark left-aligned action titles, one muted accent on the primary evidence, native charts/tables, deliberate whitespace, thin rules only when meaningful, visible source/basis footnotes. No stock illustrations, gradients, centered compositions, or repeated bullet layouts. These are provisional generic defaults, explicitly PENDING CNB STYLE GUIDE.

Default 4:3 is 10 x 7.5 inches. Optional 16:9 is 13.333 x 7.5. Each has independent layout slots, type sizes, and content capacities; no aspect scaling. Corporate masters must match the target ratio and remain outside the repository. Corporate activation is a required local acceptance step.

## Files

- Root README.md, AGENTS.md, CLAUDE.md, .github/copilot-instructions.md, .gitignore, and this PLAN.md.
- .claude/skills/ppt-decks/SKILL.md and README.md.
- references/SOURCES.md (research completed before this plan), anti-patterns.md, storyline.md, slide-types.md, spec.md, verification.md, corporate-setup.md.
- assets/brand.json: provisional palette, fonts, type scales, chart/table styles, both grids, corporate placeholder registry and activation status.
- scripts/deck_builder.py: native python-pptx builder; scripts/deck_core.py: strict JSON spec, Decimal lineage, supported expressions, peer statistics, formatting and tie checks.
- scripts/check_deck.py and render_slides.py: source/spec comparison against actual PPTX XML, chart workbooks, structural lint, real render, machine-readable report; render_powerpoint.ps1 as Windows fallback.
- scripts/extract_style.py: local PPTX theme/master/layout/font/text inventory to aid Copilot, with explicit manual interpretation/render requirement.
- scripts/install_skill.py: safe copy installation and drift check; scripts/build_examples.py: repeatable six-deck build/check.
- requirements.txt, requirements-render.txt, requirements-dev.txt; examples with three synthetic source/spec pairs plus golden outputs for both ratios; tests including negative fixtures.

## Data and build contract

JSON spec references a separate JSON source dataset. Numeric observations include source, period, unit, and basis. Derived numbers use a small declarative Decimal calculation vocabulary, not eval. Narrative numeric values use source-bound tokens; raw numbers in narrative are rejected (source metadata and slide pagination are handled separately). Source totals include independent control ties. Peer comparisons compute CNB, median excluding CNB, competition rank among CNB + peers (direction specified, ties share rank), and optional separate GSIB median. NIM and efficiency default to fully taxable equivalent, with explicit non-FTE configuration and basis validation.

Builder refuses real data while corporate status is pending; synthetic examples work. It records lineage and build metadata. Checker independently re-reads source and spec and checks actual object contents, not merely the manifest. Native charts include editable embedded data; tables remain cells. A waterfall is an editable stacked-column bridge, restricted to supported nonnegative cumulative levels; unsupported cases fail explicitly.

## Verification

1. Unit/negative tests for data ties, peer exclusion/rank/basis/missing data, ratio layouts, template retention/mismatch, numeric text, chart/table editability, font/bounds/overflow, image substitution, and checker failures.
2. Build margin review, peer analysis, and ALCO funding examples in both ratios. Cover all nine slide types across them.
3. Render every deck using LibreOffice to PDF/PNG, inspect every PNG, fix substantive issues, rerun affected checks. Keep report paths and verification evidence.
4. Ask Claude for a scoped independent correctness review, avoid duplicate test execution, fix confirmed findings. Run an independent realistic skill workflow if useful.
5. Validate skill frontmatter, links, discovery copy parity, and clean portable packaging. Supply exact corporate setup commands and pending items.

## Open risks and boundaries

- CNB guide/master, approved fonts, logo, footer/classification/disclaimer, chart conventions, and layout names are unavailable. Do not invent them or declare production brand acceptance.
- Windows Microsoft Store Python, corporate policy, PowerPoint COM, and Copilot discovery cannot be end-to-end tested on this Mac. Document local acceptance tests; no admin rights or symlinks assumed. Venvs on C:, scoped --trusted-host as requested.
- python-pptx requires lxml and Pillow binary wheels despite a pure-Python-oriented application; PDF rasterization is an optional wheel dependency. No compilation assumed.
- Visual fit and semantic action titles cannot be proven by static lint. Structural checks plus rendered review are mandatory. Fonts/renderer differences require final PowerPoint inspection at corporate activation.
- Master preservation uses existing OOXML parts; complex legacy assets may need local validation. A wrong-ratio master is rejected rather than stretched.
- Git repository is local; no remote publishing without an identified destination. Corporate originals never enter the portable repository or AI services outside approved corporate tooling.

## Revision after independent review (2026-12-01)

[REVIEW.md](REVIEW.md) lists the findings. The plan above stands; these points refine it.

- Generated XML follows ECMA-376 child order, and text carries run-level properties. PowerPoint validates order; LibreOffice does not, so this could not be seen in a LibreOffice render.
- Charts follow one labelling policy: direct labels with no value axis, or a light axis with no point labels. Bars carry an explicit sign flag. Lines have markers and masked labels.
- A `combo` chart (one column series plus one line on a hidden secondary scale) is supported because NII with NIM is a standard ALCO picture. Visible dual axes remain banned.
- A bridge whose steps are small against its level starts just below the lowest level and discloses that on the slide. Ordinary bars stay zero-based.
- Executive summaries use lead-in plus support, thin rules and optional type-only key figures, with a different composition in each ratio. Narrow tables sit beside their takeaway in 16:9.
- Peer charts draw the median as a bar and hold up to ten peers.
- The checker enforces token fonts and colours, axis scales, gridlines, legends, table borders, backgrounds, effects inside chart parts, hidden slides, deck composition and schema order.
- `preflight.py` reports machine readiness and a renderer plan. A hand export from PowerPoint is an accepted, separately labelled render path for machines where automation is blocked.

## Token-efficiency revision (2026-12-06)

Preserve the reviewed source arithmetic, native object writer, chart styling and structural checks. Move the maintained package to `.claude/skills/ppt-decks`; VS Code Copilot reads it directly. Optional `.github/skills` installation stays generated. Replace per-slide composition dispatch with declarative recipes in one `assets/brand.json`, retaining ratio-specific slots and semantic chart/peer/bridge primitives. Ship neutral templates and one complete source-bound example.

Routine workflow: outline, content spec, build, structural check, at most two repairs of flagged spec entries, one grid review. No script/template/package reads or model-written layout code. Add compact check output, data-aware spec diff, selective grid rendering and a content-free corporate deck inventory. Corporate adaptation changes config, layout recipes, check rules and synthetic examples without changing the workflow; humans review original decks locally because their content cannot enter model context.

Validate existing regression tests plus new config, CLI, privacy, selective rendering and diff tests. Rebuild the six existing example decks for structural regression; demonstrate the new entrypoint end-to-end, view its grids, and exercise inventory. Report character-based instruction-token estimates separately from unmeasured session/billing savings. Publish the authorized branch and PR after checks pass.
