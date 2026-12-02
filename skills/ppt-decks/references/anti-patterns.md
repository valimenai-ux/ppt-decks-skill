# Banned defaults and their replacements

These are generic design rules pending CNB review. Corporate rules supersede them where explicit. Quantitative limits live in `tokens/design_tokens.json`; do not duplicate or quietly relax them.

The third column names what actually stops each pattern. **Build** means `deck_builder.py` refuses the spec. A code in capitals is a `check_deck.py` failure; `tests/test_checker.py` holds the negative cases. **Review** means only a person looking at the rendered slide can judge it.

| Banned default | Replace with | Enforcement |
|---|---|---|
| Title plus bullets on every slide | The evidence type that proves the action title; findings as a lead-in and one sentence | `REPEATED_TEXT_LAYOUT` (over a third prose slides, or two in a row), `BULLET_DENSITY`, `REPEATED_LAYOUT` warning; review |
| Topic titles on analytical slides | Subject + direction or comparison + implication | `NON_ACTION_TITLE`: under four words, a question, ends on a topic noun ("update", "overview", "trends"), or opens "comparison of". Heuristic; review decides whether the claim is supported |
| Stock icons, clip art and decorative illustrations | Native data evidence or whitespace | `UNEXPECTED_OBJECT` for any shape the spec did not produce, `UNAPPROVED_IMAGE` |
| Gradient banners, shadows, 3D charts and ornamental fills | White canvas, flat token colours, thin rules | `GRADIENT`, `SHADOW`, `THREE_DIMENSIONAL`, `PATTERN_FILL`, `PICTURE_FILL` on shapes and inside chart parts; `BACKGROUND_FILL`; `CHART_ANTI_PATTERN` |
| Cards, callout boxes and heavy rules | Type and spacing; one thin rule between findings | `TEXT_BOX_STYLE`, `RULE_STYLE` |
| Centered slide compositions | Left-aligned, top-anchored titles, text and evidence | `CENTERED_NARRATIVE`, `TEXT_ANCHOR`, `LAYOUT_MISMATCH` |
| Paragraph walls and dense bullet lists | Short declarative takeaway, chart/table evidence, detail in appendix | `TEXT_DENSITY`, `TEXT_OVERFLOW`; review |
| Shrinking fonts or autofit to rescue overflow | Cut, rewrite or split content while preserving evidence | `FONT_TOO_SMALL`, `AUTOFIT_SHRINK`, `AUTOFIT_EXPAND`, `TEXT_OVERFLOW`, `RENDERED_TEXT_OVERFLOW` |
| Off-brand fonts and colours | Token font and token palette on every generated object | `OFF_TOKEN_FONT`, `OFF_PALETTE_COLOR` (theme and preset colours included) |
| Screenshot charts, image tables and pasted dashboards | Native editable chart/table with source-bound values | `CHART_AS_IMAGE`, `CHART_NOT_EDITABLE`, `CHART_WORKBOOK_MISMATCH`, `CHART_FORMULA_MISMATCH` |
| 16:9 content squeezed into 4:3 | The other ratio's own layout; recompose content | `LAYOUT_MISMATCH`, `OFF_GRID`, `OFF_SLIDE`, `RATIO_MISMATCH`; build rejects a wrong-ratio template |
| Manually typed numbers, unexplained percentages or hidden plugs | Source references, explicit formula and independent control totals | Build (unbound digits, failed ties); `CONTENT_MISMATCH`, `TABLE_DATA_MISMATCH`, `CHART_DATA_MISMATCH`, `CHART_LABEL_MISMATCH` |
| Number formats that change what is shown | Whitelisted formats only | Build (literal text, scaling commas, sections); `CHART_FORMAT_MISMATCH` |
| Peer medians containing CNB | Explicit peer membership excluding CNB; rank includes CNB | Build (median population must match exactly) |
| Mixed FTE/non-FTE, periods or denominators | Same basis and comparable definitions; disclose exceptions | Build (mixed bases; FTE figures with no visible FTE label; FTE label on non-FTE figures); review |
| Leading peer comparisons with bank size in dollars | Lead with ratios/percentages; size belongs in context/appendix | Build (peer metrics must be ratios); review |
| Excessive precision or inconsistent units | Consistent displayed precision; `peer.format`, `usdmm`/`usdbn` | Build (at most four decimals, unit-checked formats); review |
| Truncated bar axes, log or reversed scales | Zero baseline for bars; the bridge baseline is disclosed on the slide | `AXIS_SCALE_MISMATCH` |
| Dual axes that invite false comparison | The combo chart: both scales hidden, every point labelled | `CHART_AXIS_MISMATCH` for any other secondary axis |
| Smoothed lines, negative bars drawn as positive | Straight segments between observations; explicit sign handling | `CHART_STYLE` |
| Rainbow series, redundant legends and heavy gridlines | Muted comparisons, one focal accent, labels or a light axis but not both | `OFF_PALETTE_COLOR`, `CHART_STYLE` (legend, gridlines, focal colours); review |
| Rotated or colliding category labels | Short labels, explicit line breaks, or a horizontal bar | Build (label fit); review |
| Full grids around every table cell | Clear header, aligned numbers, one rule above a total | `TABLE_BORDER` |
| Rebuilt approximations of corporate logos/masters | Open and preserve the actual template and approved layout | Build (hash gate); `TEMPLATE_PART_CHANGED`, `TEMPLATE_NOT_APPROVED`; PowerPoint review |
| Missing source, basis or material caveat | Readable source/footnote band and precise notes | Build (source note required on evidence slides); review |
| Empty executive claims or corporate filler | Specific evidence and decision stated plainly | `CORPORATE_FILLER` for a short phrase list; review |
| Hidden slides | Show it or remove it | `HIDDEN_SLIDE` |
| Files PowerPoint has to repair | Schema-ordered XML | `OOXML_ORDER` |

The checker is not a semantic design judge. It cannot tell whether a title is true, whether a chart supports it, or whether a slide can be grasped in seconds. Its report distinguishes structural errors from mandatory visual and editorial review, and an apparently compliant slide still fails acceptance if its message is unsupported, crowded or hard to read.
