# Verification and rendering

Run the checker on the built PPTX with its original deck spec and source JSON. It reopens the actual presentation and compares content with freshly resolved source data; a build manifest alone is insufficient. Rebuild after correcting an issue, rerun affected checks, and retain the JSON report alongside the output.

Template-derived decks, even synthetic ones, and their renders/manifests/reports stay outside the repository or under ignored `corporate-local/`. Real-data validation also checks the ratio-specific approved template SHA-256. A same-size replacement master needs local reacceptance.

For a quick diagnostic, `--no-render` produces a `STRUCTURAL_ONLY` result and exits nonzero because release QA is incomplete. `--lint-only` is an explicitly structural development check that may exit zero; it is never a release or corporate-activation pass. Final validation uses neither flag.

The required verification sequence is:

1. Source validation and independent total ties pass before build.
2. Native chart/table content, embedded chart data, source-bound narrative, geometry, font floors, density, style and supported action-title heuristics pass.
3. Every actual slide renders to PNG. A missing renderer or incomplete render is a failure, never a green structural-only report.
4. The author examines **every PNG** at normal viewing size and checks title/evidence agreement, whitespace, label collisions, misleading axes, readability, footer placement and repetitive composition. A contact sheet helps review the sequence but does not replace individual-slide inspection.
5. Corporate activation includes opening the actual PPTX in desktop PowerPoint to inspect font substitution, master fidelity and chart/table editability. A LibreOffice render is not evidence of a PowerPoint inspection.

## What automated checks can establish

Actual OOXML objects and chart workbooks allow reproducible checks for lineage, values, object types, bounds, font sizes, layout slots, gradients, unsupported shapes and formatting. Text-fit estimates are conservative and are not a PowerPoint text engine. Action-title and filler checks are heuristics: semantic accuracy, business judgment and visual quality still require review. The checker should describe any limits, not claim to recognize every generic design automatically.

## Renderers

`scripts/render_slides.py deck.pptx --output-dir output/rendered --renderer libreoffice` uses local LibreOffice headless conversion to PDF and optional `pypdfium2` rasterization. Set `SOFFICE_PATH` if the executable is not on PATH. No system-level installation is performed by the skill. It uses a fresh render directory/profile so stale images cannot satisfy the current run.

On Windows, `--renderer powerpoint` uses installed desktop PowerPoint through `scripts/render_powerpoint.ps1`. This uses PowerShell COM, not pywin32, opens the source read-only, exports PNGs and collects text bounds without saving the source. It requires an interactive user desktop with licensed PowerPoint and corporate policy permitting the script/COM call. No administrator rights or global execution-policy changes are assumed. `--renderer auto` prefers PowerPoint on Windows and LibreOffice elsewhere, with the documented local fallback where available.

If LibreOffice is unavailable, use the PowerPoint backend. If automation is blocked but desktop PowerPoint works, manually export slides to PNG and inspect them as interim evidence; **the current checker does not ingest those manual exports or turn that review into a green automated result**. Arrange an approved local renderer or corporate-approved execution configuration, then rerun the checker. If neither renderer works, report the exact blocker and retain the pending state. Do not upload corporate files to an online converter.

## Negative coverage

Tests exercise observable failures including mismatched totals, unsupported/mixed basis, missing peer observations, raw numeric copy, aspect/template mismatch, overflow, small fonts, object tampering and image substitution. Discovery-copy safety and style inventory tests use temporary synthetic files. Unit tests do not substitute for the six golden deck renders.

## Completion record

Record commands, test result, six deck/report locations, renderer/version, visual inspection and any corporate-only untested behavior. Never claim Windows execution or PowerPoint review performed on another platform. The portable package remains **PENDING CNB STYLE GUIDE** until local Step 5 acceptance succeeds.
