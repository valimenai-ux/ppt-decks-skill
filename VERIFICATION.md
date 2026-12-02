# Verification record

Completed 2026-12-01 on macOS with Python 3.12, python-pptx 1.0.2, LibreOffice 26.8.2.2, and PDFium 5.15.2. Status: software and synthetic examples verified; **PENDING CNB STYLE GUIDE**.

## Tests

`python -m pytest skills/ppt-decks/tests -q`: **101 passed**. Coverage includes source ties, dimensions, source-bound copy, unit/basis/period propagation, peer medians/ranks and rounding, template preservation and approval, native objects, chart cache/workbook/display-label mutations, font/overflow/overlap checks, rendering failure, and release-versus-structural-only exit behavior. Tests use frozen synthetic tokens and remove corporate template environment variables.

The skill-creator frontmatter validator passed. Documentation links and the documented example JSON were checked. The copy installer was exercised for parity, drift, edited-copy protection, and unmanaged-directory safety. Local synthetic style-guide extraction preserved its input and rejected portable output destinations for corporate inventories. These latter installer/extractor checks were focused smoke checks, not Windows acceptance.

## Example decks and visual review

`python skills/ppt-decks/scripts/build_examples.py`: all six decks passed `check_deck.py` with real LibreOffice rendering. The three topics have 5, 5 and 6 slides respectively, producing **32 rendered slides** across both aspect ratios. Every PNG was inspected; affected slides were rechecked after corrections. Review hashes are recorded in [visual-review.json](skills/ppt-decks/examples/golden/visual-review.json).

Corrected issues found by visual review: duplicate/overlaid waterfall labels, crowded peer axes, an incorrect synthetic efficiency comparison, dark labels on dark stacked bars, and a two-chart takeaway overlapping category labels. Bridge values now appear in source-bound native category labels. No chart or table is a raster image.

An independent agent followed SKILL.md to create a new two-slide synthetic funding update in a temporary directory. Its first build/check passed and both slides were inspected; its stacked-label contrast finding was fixed and the revised render checked. This exercised the documented workflow with new inputs rather than only replaying goldens.

## Claude collaboration

Claude Code performed a scoped read-only review without rerunning tests or making competing edits. Confirmed findings fixed: peer rounding, peer population binding, bridge lineage order, relevant peer controls, unit/period/tolerance handling, footer-placeholder limitations, approved-template identity, safe corporate output paths and test isolation. The obsolete custom bridge-label XML was removed. Generic peer metrics can state their actual regulatory/GAAP basis rather than being mislabeled FTE. Source-slide sections/custom shows are removed from derived decks to avoid dangling references.

PowerShell execution-policy bypass was not added. The fallback uses allowed local PowerPoint automation and reports failure if corporate policy blocks it. Venv setup precreates a user-writable C: path under USERPROFILE to avoid relying on Store Python writes under LOCALAPPDATA.

## Still requires corporate acceptance

Windows Microsoft Store Python, Copilot discovery under enterprise policy, desktop PowerPoint COM, installed corporate fonts, and the real CNB guide/master were not available for end-to-end testing here. Generic styling remains provisional: palette, font/type rules, master layout selection, logo/footer placement, classification/disclaimer, chart/table conventions and explicit CNB rules. Real-data builds remain blocked until local activation and approved master hashes are supplied.

Static lint cannot establish semantic correctness or detect every visual problem. The supported workflow requires inspection of every rendered slide and final corporate PowerPoint acceptance. The source specification must identify all material control totals; the software does not infer missing reconciliations or independently verify the truth of source extracts.
