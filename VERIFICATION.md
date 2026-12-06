# Verification record

Completed 2026-12-02 on macOS with Python 3.12, python-pptx 1.0.2, LibreOffice 26.8.2.2, and PDFium 5.15.2, on branch `claude/review-enhance`. Status: software and synthetic examples verified; **PENDING CNB STYLE GUIDE**. Nothing here was run on Windows or opened in desktop PowerPoint.

This record covers the independent review in [REVIEW.md](REVIEW.md) and the changes made because of it. The original record is summarised under "History" at the end.

## Tests

`python -m pytest .claude/skills/ppt-decks/tests -q`: **200 passed** (101 before the review; all 101 still pass unchanged).

| File | Tests | Added | What the additions cover |
|---|---:|---:|---|
| `test_core.py` | 97 | 29 | Signed, dollar and multiple formats; number-format whitelist; FTE label rules; label-or-axis policy; zero baselines and signed-bar room; combo contract; twelve-bar peer capacity; label-fit failures; bridge baseline and its disclosure; summary structure and ratio-specific composition; table alignment, total row, note position and the 16:9 side-by-side layout; peer median bar and precision; optional cover source note |
| `test_builder.py` | 23 | 14 | ECMA-376 child order for every paragraph, table cell, chart series and label block; run-level text properties; explicit sign flag on every bar series and point; combo as one editable chart with a kept, hidden secondary axis; line markers and masked labels; axis mode; bridge axis; plain rules; total-row borders; both ratios pass the structural check; `.potx` message; no personal names in document properties |
| `test_checker.py` | 69 | 45 | 27 mutation cases for the gaps found in review (backgrounds, effects inside chart parts, fonts, colours, gridlines, legends, truncated, logarithmic and secondary axes, table grids, cards, hidden slides, anchoring, smoothing, sign flag, focal colours, schema order); prose-deck and topic-title fixtures; rule and hidden-scale tampering; manual-export acceptance and five rejection cases; portable report paths |
| `test_scripts.py` | 11 | 11 | PowerShell failure guidance; preflight plan on each platform branch and for configured templates; `--require-template`; the manual acceptance run does not rebuild a current deck; portable `verification.json` |

Four spec-level negative fixtures were added under `tests/fixtures/`: undisclosed FTE basis, unsafe number format, prose-only deck, topic titles.

Windows-only branches (`winreg`, PowerShell policy and language mode) are exercised through substituted functions, not on Windows. `render_powerpoint.ps1` was not changed and not executed.

## Probes run during the review

- **Checker mutation probe.** Twenty changes to a valid deck that should have failed. Before: nineteen passed the checker. After: all twenty fail, eighteen at the checker and two at build.
- **Builder edge cases, rendered.** Long category labels, three series by eight periods, two series by eight periods, a seven-by-five table, a ten-peer ranking with negative values, an eight-point line and an eight-category stack. The ten-peer signed ranking, the dense line and column charts and the table render cleanly; over-long labels now fail the build with the remedy in the message.
- **Negative bars.** Confirmed in LibreOffice that python-pptx's default bar XML draws `[-5, 3, -8]` as `5, 3, 8`, and that an explicit `invertIfNegative=0` restores `-5, 3, -8`.

## Example decks and visual review

`python .claude/skills/ppt-decks/scripts/build_examples.py --renderer libreoffice`: all six decks report `PASSED` with real LibreOffice rendering. The three topics have 5, 5 and 7 slides, producing **34 rendered slides** across both ratios. Every PNG was inspected after the final rebuild; hashes are in [visual-review.json](.claude/skills/ppt-decks/examples/golden/visual-review.json).

What the rebuilt decks show that the previous ones did not: key figures and lead-in findings on summaries, composed differently in each ratio; a combo of net interest income and NIM; a bridge whose steps are legible, with its starting value disclosed; the peer median drawn in the ranked chart; a stacked funding mix; a signed deposit-growth chart; a definitions table whose content matches its title; total rows; notes placed under their tables; a two-column table beside its takeaway in 16:9.

One cosmetic limit remains and is recorded in the review file: on the funding deck's two-chart slide, the label mask leaves a small gap where a steeply falling line passes behind a label.

Tracked reports, manifests and `verification.json` now contain only relative paths, and document properties carry no personal name. A search of the golden folder for the local user name returns nothing.

`python .claude/skills/ppt-decks/scripts/install_skill.py --check` reports both discovery copies `OK`. `python .claude/skills/ppt-decks/scripts/preflight.py` reports no blocking finding on this machine and the renderer plan `libreoffice`.

## Still requires the corporate machine

None of the following could be tested here. Each is a specific thing to confirm during Step 5.

1. **The decks open in desktop PowerPoint with no repair prompt.** The schema-order defect in finding 1 was established from the ECMA-376 sequences and is now tested against them, but PowerPoint itself has not opened these files, before or after the fix.
2. **PowerPoint rendering matches the LibreOffice renders** closely enough: chart plot-area size, category label wrapping, the masked line labels, the hidden secondary scale on the combo, and the bridge baseline.
3. **`RENDERED_TEXT_OVERFLOW` does not fire on valid slides.** It relies on PowerPoint's measured text height. Trailing paragraph space was removed and the tightest boxes enlarged as a precaution.
4. **The renderer path.** Whether PowerShell policy and COM permit `render_powerpoint.ps1`; if not, the manual export path with `--rendered-dir` and `--rendered-root`, which has only been exercised with synthetic PNGs.
5. **Microsoft Store Python, the C: virtual environment and pip behind the SSL proxy**, including whether binary wheels for lxml, Pillow and PDFium are available for the installed Python version.
6. **`preflight.py` on Windows**: registry lookup of PowerPoint, execution policy and language mode detection.
7. **Copilot discovery** of `.github/skills/ppt-decks` under enterprise policy, and whether the Copilot model in use can open rendered images.
8. **The CNB guide and master**: fonts, palette, layout names, logo and footer placement, classification and disclaimer wording, chart and table conventions, and whether the master is a `.pptx` or needs saving as one. All styling in this repository remains provisional.
9. **A 16:9 master.** If none is approved, activation is 4:3 only and real 16:9 builds stay blocked.

Static checks cannot establish semantic correctness or detect every visual problem. The supported workflow requires inspection of every rendered slide and final corporate PowerPoint acceptance. The source specification must identify all material control totals; the software does not infer missing reconciliations or independently verify the truth of source extracts.

## History

The package was first verified on 2026-12-01 by its original author: 101 tests, six decks passing with LibreOffice rendering, 32 slides inspected. That pass corrected duplicate bridge labels, crowded peer axes, an incorrect synthetic efficiency comparison, low-contrast stacked labels and a takeaway overlapping category labels, and an independent agent built a two-slide deck from SKILL.md alone. An earlier scoped read-only review led to fixes for peer rounding, peer population binding, bridge lineage order, unit/period/tolerance handling, footer-placeholder limits, approved-template identity, safe corporate output paths and test isolation. A PowerShell execution-policy bypass was deliberately not added; that decision stands.
