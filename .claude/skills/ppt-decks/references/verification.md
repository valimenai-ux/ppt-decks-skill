# Verification and rendering

Run the checker on the built PPTX with its original deck spec and source JSON. It reopens the actual presentation and compares content with freshly resolved source data; a build manifest alone is insufficient. Rebuild after correcting an issue, rerun affected checks, and retain the JSON report alongside the output.

Template-derived decks, even synthetic ones, and their renders/manifests/reports stay outside the repository or under ignored `corporate-local/`. Real-data validation also checks the ratio-specific approved template SHA-256. A same-size replacement master needs local reacceptance.

For a quick diagnostic, `--no-render` produces a `STRUCTURAL_ONLY` result and exits nonzero because release QA is incomplete. `--lint-only` is an explicitly structural development check that may exit zero; it is never a release or corporate-activation pass. Final validation uses neither flag.

The required verification sequence is:

1. Source validation and independent total ties pass before build.
2. Native chart/table content, embedded chart data, source-bound narrative, geometry, font floors, density, style and supported action-title heuristics pass.
3. Every actual slide renders to PNG, by one of the three paths below. A missing or incomplete render is a failure, never a green structural-only report.
4. The author examines **every PNG** at normal viewing size and checks title/evidence agreement, whitespace, label collisions, misleading axes, readability, footer placement and repetitive composition. A contact sheet helps review the sequence but does not replace individual-slide inspection.
5. Corporate activation includes opening the actual PPTX in desktop PowerPoint to inspect font substitution, master fidelity and chart/table editability. A LibreOffice render is not evidence of a PowerPoint inspection.

If you are an agent that cannot open images in this session, say so. Do steps 1 to 3, give the user the folder of PNGs and the checklist in step 4, and report the visual review as **not done by you**. Never write that slides were inspected when they were not.

## What automated checks can establish

Actual OOXML objects and chart workbooks allow reproducible checks for lineage, values, object types, bounds, font sizes and families, token colours, layout slots, axis scales, gridlines, legends, table borders, gradients and other effects (on shapes, inside chart parts and on slide backgrounds), hidden slides, whole-deck composition and schema element order. [anti-patterns.md](anti-patterns.md) maps each banned default to its failure code.

Text-fit estimates are conservative and are not a PowerPoint text engine. Action-title and filler checks are heuristics: semantic accuracy, business judgment and visual quality still require review. The checker describes its limits; it does not claim to recognise every generic design.

`OOXML_ORDER` deserves a note. PowerPoint validates the order of XML children and repairs or rejects a part that breaks it. LibreOffice does not, so a clean LibreOffice render cannot show the problem. The builder writes paragraphs, table cells and chart parts in schema order and the checker fails a deck that does not.

## Choosing a renderer

Run `python .claude/skills/ppt-decks/scripts/preflight.py` first. It reads the machine and prints a renderer plan; it installs nothing and changes no setting.

| Preflight plan | Use | What it proves |
|---|---|---|
| `powerpoint` | `--renderer powerpoint` | Real PowerPoint output, plus PowerPoint's own text-bounds measurement (`RENDERED_TEXT_OVERFLOW`) |
| `libreoffice` | `--renderer libreoffice` | Every slide renders. Not PowerPoint fidelity: open the final deck in PowerPoint before release |
| `manual` | `--rendered-dir <folder>` | A complete, current, correctly proportioned PowerPoint export exists. No text-bounds measurement |

`--renderer auto` prefers PowerPoint on Windows and LibreOffice elsewhere, and falls back to LibreOffice on Windows when PowerPoint automation fails and LibreOffice is installed.

**LibreOffice.** `scripts/render_slides.py deck.pptx --output-dir output/rendered --renderer libreoffice` uses local headless conversion to PDF and `pypdfium2` rasterization. Set `SOFFICE_PATH` if the executable is not on PATH. No system-level installation is performed by the skill. It uses a fresh render directory and profile so stale images cannot satisfy the current run.

**PowerPoint automation.** `--renderer powerpoint` runs `scripts/render_powerpoint.ps1` through PowerShell COM, not pywin32. It opens the source read-only, exports PNGs and collects text bounds without saving the source. It needs an interactive desktop with licensed PowerPoint and a PowerShell policy that allows a local script and COM. On a machine whose execution policy is `Restricted` or `AllSigned`, or whose PowerShell runs in constrained language mode, it fails and the error message says which. Do not change or bypass the policy; that is IT's decision. No administrator rights are assumed.

**Manual export.** When neither renderer is permitted, desktop PowerPoint itself still works:

1. Build the deck.
2. Open it in PowerPoint. Choose File > Export > Change File Type > PNG Portable Network Graphics > Save As, pick an empty folder under `corporate-local/`, and answer **All Slides**. PowerPoint writes `Slide1.PNG`, `Slide2.PNG`, and so on.
3. Run `check_deck.py deck.pptx --spec deck.json --rendered-dir <that folder> --output-dir <report folder>`.

The checker accepts the export only if it holds exactly one PNG per slide, numbered from 1, at the deck's aspect ratio, at least 960 px wide, and no older than the PPTX. A passing result is `PASSED_MANUAL_RENDER` with a `MANUAL_RENDER` review note, so the record never looks like an automated render. Export again after every rebuild. `build_examples.py --rendered-root <folder>` applies the same path to the six examples, expecting one subfolder per deck named like the deck, and does not rebuild a deck that is already current.

If none of the three paths works, report the exact blocker and retain the pending state. Do not upload corporate files to an online converter.

A LibreOffice render can differ from PowerPoint in font metrics, chart plot-area size and label wrapping; LibreOffice may hyphenate a category label that PowerPoint wraps at a space. Treat such differences as a prompt to check the slide in PowerPoint, not as proof either way.

## Negative coverage

Tests exercise observable failures including mismatched totals, unsupported/mixed basis, undisclosed FTE basis, missing peer observations, raw numeric copy, unsafe number formats, aspect/template mismatch, overflow, small fonts, off-token fonts and colours, gradients and shadows in shapes, charts and backgrounds, truncated and secondary axes, table grids, cards, hidden slides, prose-only decks, topic titles, schema order, object tampering and image substitution. Discovery-copy safety, style inventory, preflight and manual-export tests use temporary synthetic files. Unit tests do not substitute for the six golden deck renders.

## Completion record

Record commands, test result, six deck/report locations, renderer/version, visual inspection and any corporate-only untested behavior. Never claim Windows execution or PowerPoint review performed on another platform. The portable package remains **PENDING CNB STYLE GUIDE** until local Step 5 acceptance succeeds.
