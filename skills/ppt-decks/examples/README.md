# Synthetic golden decks

Every institution value, including those labelled CNB, is invented. These demonstrate the software and provisional design, not CNB results or approved branding. All charts and tables are native editable PowerPoint objects.

| Deck | 4:3 (default) | 16:9 | Slides per deck |
|---|---|---|---:|
| Margin / NIM review | [PowerPoint](golden/margin-nim-4x3.pptx) | [PowerPoint](golden/margin-nim-16x9.pptx) | 5 |
| Peer analysis | [PowerPoint](golden/peer-analysis-4x3.pptx) | [PowerPoint](golden/peer-analysis-16x9.pptx) | 5 |
| ALCO funding update | [PowerPoint](golden/alco-funding-4x3.pptx) | [PowerPoint](golden/alco-funding-16x9.pptx) | 7 |

Each topic folder contains source `data.json` and deck `spec.json`. Each golden deck has a manifest, JSON/Markdown check reports, PDF and slide PNGs. Together they cover all nine slide types and every chart kind: line, horizontal bar, signed column, stacked column, bar-plus-line combo and bridge. The margin deck shows key figures on its summary, a combo of income and margin, and a bridge on a disclosed baseline; the peer deck shows the median drawn with the banks; the funding deck shows a stacked mix, a signed growth chart and a table with a total row. See [verification.json](golden/verification.json), [visual-review.json](golden/visual-review.json), and the repository [verification record](../../../VERIFICATION.md).

Saved reports use paths relative to themselves. Rebuild from the repository root with `python skills/ppt-decks/scripts/build_examples.py --renderer libreoffice`. On the corporate machine use the documented PowerPoint backend and `--output-dir corporate-local/golden`. Template-based output is blocked from this portable golden folder.
