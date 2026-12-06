# Research and design decisions

Researched 2026-12-01. Sources inform engineering and communication choices, not CNB branding. No proprietary CNB material was accessed. Examples use invented numbers, including any series named CNB. Public bank presentations below are references for disclosure conventions only, never data fixtures.

## Why generated slides look generic

- [Duarte: How generative AI is changing presentations](https://www.duarte.com/blog/how-generative-ai-is-changing-presentations/) describes generic creative output as an AI failure mode. Our synthesis: generating a layout before deciding the argument encourages repeated bullet slides and decoration. Choose the claim and evidence first; prohibit stock icons, gradient banners, and repeated cards.
- [Storytelling with Data: transforming slide titles](https://www.storytellingwithdata.com/blog/2020/3/5/transforming-slide-titles) recommends takeaway headlines and descriptive chart titles. Use a supported conclusion as the slide title; use the chart subtitle for metric, unit, period, and basis.
- [Storytelling with Data: declutter and question defaults](https://www.storytellingwithdata.com/blog/2019/5/13/declutter-and-question-defaults) explains removing borders and needless gridlines, using whitespace, and labeling intentionally. Apply a restrained palette and selective emphasis, not decorative chart styling.
- [Storytelling with Data: practice resources](https://www.storytellingwithdata.com/letspractice/downloads) provides alignment, whitespace, and chart-selection exercises. Our rule is that every mark must help explain the claim.

## Executive, banking, and consulting communication

- [McKinsey: remembering Gene Zelazny](https://www.mckinsey.com/alumni/news-and-events/global-news/alumni-news/2023-05-remembering-gene-zelazny) documents the firm's chart communication tradition. [Say It With Charts, publisher-hosted preview](https://www.oreilly.com/library/view/say-it-with/9780071369978/intro.html) orders the work as message, comparison, then chart form. Use lines for trends, bars for comparisons, and a bridge for reconciled changes. These are design practices, not a universal mandatory IB style guide.
- [RBC second-quarter presentation](https://www.rbc.com/investor-relations/_assets-custom/pdf/2026q2slides.pdf) illustrates explicit units, period comparisons, footnotes, and non-GAAP reconciliation appendices. RBC's published presentation is not CNB's internal style guide. FTE in this package means **fully taxable equivalent**, not employee headcount. Metric definitions must be explicit and comparable.
- Package synthesis: horizontal logic means titles alone tell the decision story; vertical logic means evidence and caveats on each slide support its title. Start with answer, supporting evidence, risk, and decision. Put audit detail in the appendix without hiding caveats that change the conclusion. Keep sources and basis visible, exact lineage in notes/manifest. Do not treat generic consulting aesthetics as CNB rules.

## PowerPoint implementation

- [python-pptx feature support](https://python-pptx.readthedocs.io/en/latest/) and [charts guide](https://python-pptx.readthedocs.io/en/latest/user/charts.html): native editable charts embed Excel workbooks; formatting supports axes, series, data labels, and legends. Use native line/bar/column charts. A bridge is an editable stacked-column construction; it is not Office's newer waterfall chart type. Restrict the supported bridge to nonnegative cumulative levels and fail on unsupported crossings.
- [Tables](https://python-pptx.readthedocs.io/en/latest/user/table.html): tables are native graphic frames and may use layout placeholders. Build real table cells; validate rows, heights, and font sizes.
- [Presentations and templates](https://python-pptx.readthedocs.io/en/latest/user/presentations.html): opening an existing PPTX retains its themes, masters, and layouts. Add slides from selected existing layouts rather than recreating the master. Some library documentation is historical; inspect and test against the pinned installed release.
- [Presentation API](https://python-pptx.readthedocs.io/en/latest/api/presentation.html): width and height are set in EMU. Set exact dimensions independently; never scale inherited template elements. Reject a mismatched template ratio; require an approved template for each ratio.
- [Text API](https://python-pptx.readthedocs.io/en/latest/api/text.html) and [autofit behavior](https://python-pptx.readthedocs.io/en/latest/dev/analysis/txt-autofit-text.html): autofit and fit_text can change type size. Disable autofit. Reduce copy, split evidence, or use an appendix; never shrink to fit. The library is not a layout/rendering engine, so structural estimates cannot certify visual fit.

## Rendering and Windows

- [LibreOffice command parameters](https://help.libreoffice.org/latest/en-US/text/shared/guide/start_parameters.html) and [PDF export parameters](https://help.libreoffice.org/latest/en-US/text/shared/guide/pdf_params.html): headless conversion to PDF supports an isolated user profile. Check output existence, page count, and subprocess status. Rasterize every PDF page for visual QA. Font availability and renderer differences remain risks.
- [Microsoft PowerPoint Slide.Export](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.slide.export): Windows PowerPoint can export each slide as PNG at explicit pixel dimensions. A PowerShell COM script provides the no-LibreOffice fallback without a Python COM dependency. Require the installed desktop app and allowed automation; if neither renderer exists, fail the release check instead of declaring visual QA passed.
- [Python on Windows](https://docs.python.org/3/using/windows.html): use a virtual environment and its explicit interpreter. C:-drive venv placement and Microsoft Store Python are this user's environment requirements, not universal Python constraints.
- [pip trusted-host option](https://pip.pypa.io/en/latest/cli/pip/) and [certificate support](https://pip.pypa.io/en/stable/topics/https-certificates/): provide narrowly scoped trusted-host flags requested for the corporate proxy. Prefer an approved corporate certificate bundle if available. Do not alter global TLS settings.

## Agent portability

- [Claude Code skills](https://code.claude.com/docs/en/skills): project discovery uses .claude/skills/name/SKILL.md.
- [VS Code agent skills](https://code.visualstudio.com/docs/agents/reference/agent-skills-reference) and [Copilot CLI skills](https://docs.github.com/en/copilot/how-tos/copilot-cli/customize-copilot/add-skills): .github/skills is a portable Copilot project location; support varies by product/version and enterprise policy.
- [Copilot repository instructions](https://docs.github.com/en/copilot/how-tos/copilot-in-your-ide/customize-copilot/configure-custom-instructions/add-repository-instructions-in-your-ide): .github/copilot-instructions.md routes work into the canonical skill. Copy-based installation avoids Windows symlink privileges. Reinstall after git updates or corporate token changes.

## Engineering findings from the review

These come from tests run on this package on 2026-12-01, not from external reading.

- [ECMA-376 Office Open XML](https://ecma-international.org/publications-and-standards/standards/ecma-376/) defines `a:pPr`, `a:tcPr` and the chart series types as ordered sequences. Appending a child by hand can break that order. LibreOffice and macOS Quick Look still render such a file; PowerPoint is the consumer that enforces order. Write children through python-pptx's ordered insertion and test the order.
- python-pptx omits `c:invertIfNegative` on bar series. The LibreOffice build used here then drew negative bars as positive, with unsigned labels. PowerPoint always writes the element with value 0, and writing it restores correct output everywhere.
- A secondary value axis marked deleted is dropped by LibreOffice, which moves its series onto the primary scale. Keeping the axis and switching its labels off preserves the scale in both renderers. `Chart.value_axis` in python-pptx returns the second value axis once two exist, so the builder addresses axes by element.
- Dual axes mislead when a reader compares the two scales. The combo chart therefore hides both scales and labels every point, which keeps the standard NII-with-NIM picture without that comparison.
- A waterfall of basis-point steps on a zero-based percentage axis is unreadable. Bank disclosure decks draw such walks without a value axis; this package does the same and states the starting value on the slide, so the exception to zero-based bars is visible rather than silent.

## Limits of automated checks

Semantic quality, causality, sufficiently clear action titles, visual crowding, and faithful interpretation of proprietary brand rules require human/agent judgment. Deterministic checks cover a supported spec, native object structure, numeric lineage/reconciliation, object bounds, type limits, banned XML features, rendering completion, and conservative fit estimates. They are not a universal detector of every possible bad slide. A green report requires rendered inspection before release.

## Token-efficiency revision — 2026-12-06

- User-supplied report, *Cutting Token Burn in AI Coding Agents* (December 2026): used as workflow motivation, not as verified pricing or a measured deck-cost baseline. Its projected savings are not claimed as results here.
- [VS Code Agent Skills reference](https://code.visualstudio.com/docs/agents/reference/agent-skills-reference): project `.claude/skills/` is supported by local Copilot sessions; no second maintained package is required.
- [GitHub: adding agent skills](https://docs.github.com/en/copilot/how-tos/copilot-on-github/customize-copilot/customize-cloud-agent/add-skills): shared skill directories and `SKILL.md` packaging.
- [Anthropic skill authoring best practices](https://platform.claude.com/docs/en/agents-and-tools/agent-skills/best-practices): concise entrypoints, progressive disclosure and scripts executed without loading their implementation into context.

See root `TOKEN-EFFICIENCY.md` and `TOKEN-AUDIT.json` for reproducible character-based instruction estimates, the old workflow audit, and measured artifact/test results. These estimates exclude system prompts, source/spec size, images, tool schemas, caching, hidden reasoning and session turns; they are not dollar or end-to-end token savings.
