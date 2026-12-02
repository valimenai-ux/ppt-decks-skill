# Banned defaults and their replacements

These are generic design rules pending CNB review. Corporate rules supersede them where explicit. Quantitative limits live in `tokens/design_tokens.json`; do not duplicate or quietly relax them.

| Banned default | Replace with | Enforcement |
|---|---|---|
| Title plus bullets on every slide | Select the evidence type that proves the action title | Structure checks plus whole-deck visual review |
| Topic titles on analytical slides | Supported subject + direction/comparison + implication when warranted | Title heuristic plus semantic review |
| Stock icons, clip art and decorative illustrations | Native data evidence or whitespace | Unapproved image check plus visual review |
| Gradient banners, shadows, 3D charts and ornamental fills | White canvas, flat color, meaningful thin rules | OOXML checks plus visual review |
| Centered slide compositions | Left-aligned titles, text and evidence anchors | Alignment checks plus visual review |
| Paragraph walls and dense bullet lists | Short declarative takeaway, chart/table evidence, detail in appendix | Density/fit checks plus editorial review |
| Shrinking fonts or autofit to rescue overflow | Cut, rewrite or split content while preserving evidence | Font/autofit/overflow checks |
| Screenshot charts, image tables and pasted dashboards | Native editable chart/table with source-bound values | Object and embedded-workbook checks |
| 16:9 content squeezed into 4:3 | Choose the other ratio's separate layout; recompose content | Ratio/slot/bounds checks |
| Manually typed numbers, unexplained percentages or hidden plugs | Source references, explicit formula and independent control totals | Numeric lineage and reconciliation failures |
| Peer medians containing CNB | Explicit peer membership excluding CNB; rank includes CNB | Peer calculation checks |
| Mixed FTE/non-FTE, periods or denominators | Same basis and comparable definitions; disclose exceptions | Basis validation plus substantive review |
| Leading peer comparisons with bank size in dollars | Lead with ratios/percentages; size belongs in context/appendix | Editorial review |
| Excessive precision or inconsistent units | Consistent displayed precision with full precision retained in checks | Formatting checks plus review |
| Truncated bar axes, unlabeled scales or chart types chosen for decoration | Zero baseline for bars, honest axis/units, chart chosen for the comparison | Chart settings plus semantic review |
| Rainbow series, redundant legends and heavy gridlines | Muted comparisons, one focal accent, restrained labels | Token/style checks plus visual review |
| Full grids around every table cell | Clear header, aligned numbers, limited row separation | Token/style checks plus visual review |
| Rebuilt approximations of corporate logos/masters | Open and preserve the actual template and approved layout | Template gate plus PowerPoint review |
| Missing source, basis or material caveat | Readable source/footnote band and precise notes | Source/metadata checks plus review |
| Empty executive claims or corporate filler | Specific evidence and decision stated plainly | Language checks plus editorial review |

The checker is not a semantic design judge. Its report distinguishes structural errors from mandatory visual/editorial review. An apparently compliant slide still fails acceptance if its message is unsupported, crowded or hard to grasp in seconds.
