---
name: ppt-decks
description: Build and check executive banking PowerPoint decks from source data, using native editable charts and tables, ratio-specific layouts, and corporate templates. Use for ALCO, Board, CFO, NIM, funding, and peer-comparison decks or for applying the local CNB style guide.
---

# PowerPoint decks

**PENDING CNB STYLE GUIDE.** The supplied styling is provisional. Synthetic examples may be built now. Real corporate work is blocked until the Step 5 procedure below passes. Never describe these defaults as CNB-approved.

The canonical package is `skills/ppt-decks/` in this repository. Edit it, not installer-generated discovery copies. Resolve commands from the repository root. The implementation uses Python and `python-pptx`, with no external AI or cloud rendering service required.

## Build loop

1. **Storyline.** Read [storyline.md](references/storyline.md). State the decision, audience, takeaway and evidence for each slide. Read the action titles in sequence to check the argument. Keep uncertainty that changes the decision visible.
2. **Slide types.** Read [slide-types.md](references/slide-types.md) and [anti-patterns.md](references/anti-patterns.md). Select the simplest evidence structure for the message. Default to 4:3; use 16:9 only when requested. Choose independently authored slots for that ratio.
3. **Build.** Read [spec.md](references/spec.md). Prepare a source JSON and structured deck JSON, explicit basis/units/periods and independent tie controls. Bind narrative numbers to source observations. Build through `scripts/deck_builder.py`, using the actual corporate template when activated.
4. **Check.** Read [verification.md](references/verification.md). Run `scripts/check_deck.py` against the PPTX, original spec and source data. It must render every slide and write a passing report. Review all rendered PNGs yourself. Inspect final corporate output in desktop PowerPoint.
5. **Fix.** Shorten copy, simplify the evidence or split the slide. Correct source mappings or arithmetic when checks fail. Rebuild and rerun affected checks. Do not waive a failure, reduce the font floor or silently remove material evidence.

## Hard rules

- Default **4:3, 10 × 7.5 in**. Optional **16:9, 13.333 × 7.5 in** has separate layout and type specifications. Never stretch or scale a completed slide to switch ratios. Reject a template of the wrong ratio.
- Every data chart and table is a native editable PowerPoint object with embedded editable chart data. No chart screenshots, image tables, pasted dashboards, or decorative replacement graphics.
- Every numeric observation traces to source data, including numbers in titles, takeaways and labels. Build fails when independent control totals fail. Periods, units, denominators, signs and basis must agree.
- One message per slide. Action titles state supported takeaways. Cover/divider and factual appendix setup titles may name their subject. No filler, canned slogans, gradient banners, stock icons, or repeated title-plus-bullets pages.
- Peer slides show CNB value, peer median **excluding CNB**, CNB rank among CNB plus peers, and optional separate GSIB median. Declare rank direction and ties. Lead with percentages/ratios. NIM and efficiency default to fully taxable equivalent (FTE); non-FTE requires explicit matching basis. Never mix bases or silently drop missing institutions.
- Preserve the provided master/layouts, logo and required corporate disclosures. Real builds require the ratio-specific approved template hash. Output using any template, including synthetic examples, must stay outside this repo or under ignored `corporate-local/`; never overwrite tracked golden decks with corporate master content. The CNB guide overrides generic defaults; generic rules remain where the guide is silent.
- Examples and test fixtures contain synthetic data only. Never copy the corporate guide or master into a repository that leaves the corporate machine.

## Windows environment

Microsoft Store Python is supported through a virtual environment **on C:**. Precreate a user-writable directory under `USERPROFILE\venvs\ppt-decks` with PowerShell and verify its drive is C:, as shown in the README; avoid LocalAppData redirection. Invoke its `Scripts\python.exe` directly; activation is unnecessary. Do not assume administrator rights, Bash, symlinks, LibreOffice or permission to change execution policy. Use the per-command `--trusted-host pypi.org --trusted-host files.pythonhosted.org` arguments documented in the [README](README.md) for the requested corporate SSL proxy setup. If corporate IT supplies an approved mirror or CA bundle, use that configuration instead of expanding the host list.

The application avoids scientific computing dependencies. `python-pptx` still depends on binary wheels for lxml and Pillow; install wheels rather than compiling on the corporate machine. LibreOffice rendering additionally uses the optional PDFium wheel. If LibreOffice is unavailable, the bundled PowerShell renderer uses installed desktop PowerPoint. If neither renderer is available or corporate policy blocks COM/script execution, generation can continue but verification remains failed; follow the local fallback procedure in [verification.md](references/verification.md).

## Step 5 — Copilot executes this on the corporate machine

Before real work, read [corporate-setup.md](references/corporate-setup.md) and execute its full procedure:

1. Read and render the actual CNB style-guide `.pptx` and the CNB master/template `.pptx` if available, using corporate-approved local tooling. Ask for their local paths only if not supplied or discoverable in the authorized work area. Keep originals outside this repository.
2. Run `scripts/extract_style.py` for a local inventory. Inspect the guide visually and interpret its explicit rules. Extract fonts, colors, layouts, logo/footer placement, classification/disclaimer text, chart/table conventions and any exceptions. XML frequency alone does not establish an approved rule.
3. Replace **every** provisional CNB value in `tokens/design_tokens.json` and affected references. Record the rule's guide page and any deliberate default retained because the guide is silent. Review both ratio grids independently.
4. Configure the actual master path through `CNB_TEMPLATE_4_3` and, when approved and available, `CNB_TEMPLATE_16_9`. Select real layout names and record each accepted template's SHA-256 in `style.approved_template_sha256`. The builder must open that template, not recreate its branding. Do not fabricate a missing corporate master or stretch one to another ratio. Use explicit classification/disclaimer tokens unless the required footer is fixed, non-placeholder master artwork verified on the generated slides.
5. Rebuild all three synthetic examples in both ratios using approved templates, run tests and `check_deck.py`, inspect every PNG and the decks in desktop PowerPoint, and fix all failures. If a required template, rule or renderer remains unavailable, retain the pending gate and document the specific blocker.
6. Only after acceptance, set `style.status` to `APPROVED`, resolve every `style.unresolved` item, fill the approval/evidence fields, replace the pending status in this skill and the README, and refresh discovery copies. Keep the corporate activation record and corporate-derived example outputs on the corporate machine. Never copy the source guide/master into a repo that leaves it.

## References and entry points

- [SOURCES.md](references/SOURCES.md): research, primary documentation and rationale.
- [anti-patterns.md](references/anti-patterns.md): banned defaults, replacements and check coverage.
- [storyline.md](references/storyline.md): titles, executive summary, horizontal/vertical logic and appendix.
- [slide-types.md](references/slide-types.md): all supported types and both ratio layouts.
- [spec.md](references/spec.md): source/spec contract, calculations, peer semantics and commands.
- [verification.md](references/verification.md): lint, render, visual review and Windows fallback.
- [corporate-setup.md](references/corporate-setup.md): explicit local corporate activation procedure.
- [README.md](README.md): installation, dependency and run commands.
- [design_tokens.json](tokens/design_tokens.json): authoritative geometry, typography and provisional style values.
- `scripts/install_skill.py`: install/check Claude and Copilot discovery copies.
- `scripts/extract_style.py`: local guide/template inventory; never an automatic approval mechanism.

Finish with output locations, checks performed, unresolved limits and the specific corporate activation state. Do not call a deck ready for Board distribution solely because lint passed.
