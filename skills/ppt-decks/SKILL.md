---
name: ppt-decks
description: Build and check executive banking PowerPoint decks from source data, using native editable charts and tables, ratio-specific layouts, and corporate templates. Use for ALCO, Board, CFO, NIM, funding, and peer-comparison decks or for applying the local CNB style guide.
---

# PowerPoint decks

**PENDING CNB STYLE GUIDE.** The supplied styling is provisional. Synthetic examples may be built now. Real corporate work is blocked until the Step 5 procedure below passes. Never describe these defaults as CNB-approved.

The canonical package is `skills/ppt-decks/` in this repository. Edit it, not installer-generated discovery copies. Resolve commands from the repository root. The implementation uses Python and `python-pptx`, with no external AI or cloud rendering service required.

## Before the first deck on a machine

Run `python skills/ppt-decks/scripts/preflight.py` with the project's virtual-environment Python. It is read-only and tells you whether the environment is complete and which renderer to use (`powerpoint`, `libreoffice`, or a manual PowerPoint export). If it reports a blocking finding, fix that first: the [README](README.md) covers installation, and section 0 of [corporate-setup.md](references/corporate-setup.md) covers the locked-down Windows machine.

If the source data is real (`"synthetic": false`) and the status above is still pending, stop. Do Step 5 first; do not relabel real data as synthetic.

Keep a deck's source JSON, spec, output and reports together under `corporate-local/<deck-name>/`. That folder is ignored by git.

## Build loop

Work through these in order and repeat from **Build** until **Check** passes. Read each reference when you reach its stage, not before.

- **Storyline.** Read [storyline.md](references/storyline.md). State the decision, audience, takeaway and evidence for each slide. Read the action titles in sequence to check the argument. Keep uncertainty that changes the decision visible.
- **Slide types.** Read [slide-types.md](references/slide-types.md); its "Choosing a type" table maps each kind of claim to a slide type and chart kind. Read [anti-patterns.md](references/anti-patterns.md) for what the check rejects. Select the simplest evidence structure for the message and vary it across the deck. Default to 4:3; use 16:9 only when requested. Each ratio has its own layout; the same spec compiles into either.
- **Build.** Read [spec.md](references/spec.md). Prepare a source JSON and a deck JSON with explicit basis, units, periods and independent tie controls. Bind every number in narrative to a source observation. Then:

  ```text
  python skills/ppt-decks/scripts/deck_builder.py corporate-local/<deck>/deck.json --output corporate-local/<deck>/deck.pptx --ratio 4:3
  ```

  A failed build names the rule that was broken. Fix the spec or the data; never edit the PPTX by hand to get past it.
- **Check.** Read [verification.md](references/verification.md). Run the checker against the PPTX with its original spec, using the renderer preflight named:

  ```text
  python skills/ppt-decks/scripts/check_deck.py corporate-local/<deck>/deck.pptx --spec corporate-local/<deck>/deck.json --renderer libreoffice --output-dir corporate-local/<deck>/check
  ```

  It must render every slide and write a passing report. Then look at every rendered PNG yourself. If you cannot open images in this session, say so, give the user the PNG folder and the review checklist from verification.md, and report the visual review as not done by you. Final corporate output is also opened in desktop PowerPoint.
- **Fix.** Shorten copy, simplify the evidence or split the slide. Correct source mappings or arithmetic when checks fail. Rebuild and rerun the check. Do not waive a failure, reduce the font floor or silently remove material evidence.

## Hard rules

- Default **4:3, 10 × 7.5 in**. Optional **16:9, 13.333 × 7.5 in** has separate layout and type specifications. Never stretch or scale a completed slide to switch ratios. Reject a template of the wrong ratio.
- Every data chart and table is a native editable PowerPoint object with embedded editable chart data. No chart screenshots, image tables, pasted dashboards, or decorative replacement graphics.
- Every numeric observation traces to source data, including numbers in titles, takeaways and labels. Build fails when independent control totals fail. Periods, units, denominators, signs and basis must agree.
- One message per slide. Action titles state supported takeaways. Cover/divider and factual appendix setup titles may name their subject. No filler, canned slogans, gradient banners, stock icons, cards, or repeated title-plus-bullets pages.
- Label values directly or show a light axis, never both. Bars start at zero; the bridge's disclosed baseline is the only exception. A bar-plus-line `combo` hides both scales and labels every point; no other dual axis.
- Peer slides show CNB value, peer median **excluding CNB**, CNB rank among CNB plus peers, and optional separate GSIB median. Declare rank direction and ties. Lead with percentages/ratios. NIM and efficiency default to fully taxable equivalent (FTE); non-FTE requires explicit matching basis. A slide that shows FTE figures says FTE on the slide. Never mix bases or silently drop missing institutions.
- Preserve the provided master/layouts, logo and required corporate disclosures. Real builds require the ratio-specific approved template hash. Output using any template, including synthetic examples, must stay outside this repo or under ignored `corporate-local/`; never overwrite tracked golden decks with corporate master content. The CNB guide overrides generic defaults; generic rules remain where the guide is silent.
- Examples and test fixtures contain synthetic data only. Never copy the corporate guide or master into a repository that leaves the corporate machine.
- Never change a security setting to make a step pass: no execution-policy bypass, no disabled TLS verification beyond the documented per-command pip hosts, no online converters.

## Step 5 — Copilot executes this on the corporate machine

This is the one-time corporate activation, not a stage of the build loop. Before real work, read [corporate-setup.md](references/corporate-setup.md) and execute it section by section; each section ends with a check. In outline:

1. Preflight the machine and note the renderer plan. Read and render the actual CNB style-guide `.pptx` and the CNB master/template `.pptx`, using corporate-approved local tooling. Ask for their local paths only if not supplied or discoverable in the authorized work area. Keep originals outside this repository.
2. Run `scripts/extract_style.py` for a local inventory. Interpret the guide's explicit rules from its rendered pages, or from the user's recorded answers if you cannot open images. XML frequency alone does not establish an approved rule.
3. Replace **every** provisional CNB value in `tokens/design_tokens.json` and affected references. Record the rule's guide page and any deliberate default retained because the guide is silent. Review both ratio grids independently.
4. Configure the actual master path through `CNB_TEMPLATE_4_3` and, when approved and available, `CNB_TEMPLATE_16_9`. Select real layout names. The builder must open that template, not recreate its branding. Do not fabricate a missing corporate master or stretch one to another ratio. Activating 4:3 alone is valid; 16:9 real builds then stay blocked.
5. Rebuild the synthetic examples with `build_examples.py --require-template`, run tests and `check_deck.py`, inspect every PNG and the decks in desktop PowerPoint, and fix all failures. If a required template, rule or renderer remains unavailable, retain the pending gate and document the specific blocker.
6. Only after acceptance, set `style.status` to `APPROVED`, resolve every `style.unresolved` item, record each accepted template's SHA-256 in `style.approved_template_sha256`, fill the approval/evidence fields, replace the pending status in this skill and the README, and refresh discovery copies. Keep the corporate activation record and corporate-derived example outputs on the corporate machine. Never copy the source guide/master into a repo that leaves it.

## References and entry points

- [storyline.md](references/storyline.md): titles, executive summary, horizontal/vertical logic and appendix.
- [slide-types.md](references/slide-types.md): type chooser, all supported types, both ratio layouts, chart rules.
- [anti-patterns.md](references/anti-patterns.md): banned defaults, replacements and the check that enforces each.
- [spec.md](references/spec.md): source/spec contract, formats, calculations, peer semantics and commands.
- [verification.md](references/verification.md): what the check proves, the three render paths and visual review.
- [corporate-setup.md](references/corporate-setup.md): Step 5, the explicit local corporate activation procedure.
- [SOURCES.md](references/SOURCES.md): research, primary documentation and rationale.
- [README.md](README.md): installation, dependency and run commands.
- [design_tokens.json](tokens/design_tokens.json): authoritative geometry, typography and provisional style values.
- `scripts/preflight.py`: read-only machine and template readiness report.
- `scripts/install_skill.py`: install/check Claude and Copilot discovery copies.
- `scripts/extract_style.py`: local guide/template inventory; never an automatic approval mechanism.

Finish with output locations, checks performed, who did the visual review, unresolved limits and the specific corporate activation state. Do not call a deck ready for Board distribution solely because lint passed.
