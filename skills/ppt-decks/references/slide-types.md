# Slide types and independent ratio layouts

All coordinates are inches: x, y, width, height. These are generic provisional values, **PENDING CNB STYLE GUIDE**. The corporate guide overrides styling and slot placement; retain the user-required dimensions. No scaling is applied between ratios. `tokens/design_tokens.json` is authoritative; this page explains it.

4:3: 10 × 7.5 in. 16:9: 13.333 × 7.5 in. Both reserve source and footer bands. Body copy is at least 17 pt; tables 13 pt; chart labels 12 pt; source notes 10 pt. Text never shrinks. Cut copy or split the slide.

| Role | 4:3 pt | 16:9 pt |
|---|---:|---:|
| cover | 34 | 38 |
| title | 27 | 30 |
| key figure | 30 | 34 |
| body | 18 | 19 |
| takeaway | 19 | 21 |
| table | 14 | 16 |
| chart | 13 | 14 |
| note | 10 | 10 |
| section | 32 | 36 |

## Choosing a type

| The slide has to show | Use | Chart kind |
|---|---|---|
| The answer, before any evidence | `exec_summary` | none; two or three key figures optional |
| One metric over time | `single_chart` | `line` |
| A dollar amount and its ratio over time (NII and NIM, deposits and cost) | `single_chart` | `combo` |
| Parts of a whole over time (funding or deposit mix) | `single_chart` | `stacked_column` |
| Signed changes or growth by category | `single_chart` | `column` |
| A ranking of categories with long names | `single_chart` | `bar` |
| Two measures that together prove one claim | `two_chart` | any two |
| Why a ratio or balance moved between two points | `bridge` | built in |
| Where CNB stands against peers | `peer_comparison` | built in |
| Exact values, or several dimensions at once | `table` | none |
| Method, definitions, reconciliation | `appendix` | none |

One deck should not use the same type on every slide. More than a third prose slides, or two in a row, fails the check.

## title

Minimal topic or decision cover; no icons or banners. `source_note` is optional here and on dividers.

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| cover_title | [0.5, 2, 8.4, 1.5] | [0.6, 2, 10.7, 1.5] |
| cover_subtitle | [0.5, 4, 8.4, 0.8] | [0.6, 4, 10.7, 0.8] |

## exec_summary

Answer first, then evidence and implication. One to three findings. A finding is a short bold lead-in with one supporting sentence, or a single plain statement. Thin rules separate findings. Two or three **key figures** are optional: a large source-bound value, a short label and an optional caption, set in type only with one thin rule above. No boxes, fills or icons.

The two ratios are composed differently. In 4:3 the key figures run in a row above the findings, which leaves each finding one supporting line. In 16:9 the findings keep a readable line length on the left and the key figures stack in a column on the right.

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| title | [0.5, 0.4, 9, 1] | [0.6, 0.4, 12.1, 1] |
| subtitle | [0.5, 1.45, 9, 0.4] | [0.6, 1.45, 12.1, 0.4] |
| summary_1 (no key figures) | [0.5, 2, 9, 1.2] | [0.6, 2, 9, 1.2] |
| summary_2 | [0.5, 3.45, 9, 1.2] | [0.6, 3.45, 9, 1.2] |
| summary_3 | [0.5, 4.9, 9, 1.2] | [0.6, 4.9, 9, 1.2] |
| kpi_region | [0.5, 2, 9, 1.3] | [9, 2, 3.7, 4.45] |
| kpi_summary_1 (with key figures) | [0.5, 3.6, 9, 0.8] | [0.6, 2, 7.6, 1.2] |
| kpi_summary_2 | [0.5, 4.6, 9, 0.8] | [0.6, 3.45, 7.6, 1.2] |
| kpi_summary_3 | [0.5, 5.6, 9, 0.8] | [0.6, 4.9, 7.6, 1.2] |

Each finding slot is split into a 0.4 in lead line and the remaining height for support. Key-figure tiles divide `kpi_region` evenly (row in 4:3, column in 16:9); each tile is a rule, a value line, a label line and a caption line. All computed positions snap to the 0.05 in grid.

## single_chart

One native chart and a short adjacent interpretation.

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| title | [0.5, 0.4, 9, 1] | [0.6, 0.4, 12.1, 1] |
| subtitle | [0.5, 1.45, 9, 0.4] | [0.6, 1.45, 12.1, 0.4] |
| chart | [0.5, 2, 6.05, 4.15] | [0.6, 2, 8, 4.15] |
| takeaway | [6.9, 2.2, 2.6, 3.75] | [9.15, 2.2, 3.55, 3.75] |

## two_chart

Two charts answering the same question. Explicit metrics and bases; identical units/scales when directly comparable.

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| title | [0.5, 0.4, 9, 1] | [0.6, 0.4, 12.1, 1] |
| subtitle | [0.5, 1.45, 9, 0.4] | [0.6, 1.45, 12.1, 0.4] |
| label_left | [0.5, 1.95, 4.3, 0.3] | [0.6, 1.95, 5.7, 0.3] |
| label_right | [5.2, 1.95, 4.3, 0.3] | [7, 1.95, 5.7, 0.3] |
| chart_left | [0.5, 2.3, 4.3, 3.7] | [0.6, 2.3, 5.7, 3.7] |
| chart_right | [5.2, 2.3, 4.3, 3.7] | [7, 2.3, 5.7, 3.7] |
| comparison_note | [0.5, 6.15, 9, 0.4] | [0.6, 6.15, 12.1, 0.4] |

## peer_comparison

Native ranked bar and native summary table. The chart shows each peer, CNB in the accent colour and the **peer median as its own bar** in ink, so the comparison in the title is visible in the chart. The table states CNB, median excluding CNB, competition rank including CNB and the optional separate GSIB median. Up to twelve bars: ten peers, CNB and the median. `peer.format` sets one or two decimals.

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| title | [0.5, 0.4, 9, 1] | [0.6, 0.4, 12.1, 1] |
| subtitle | [0.5, 1.45, 9, 0.4] | [0.6, 1.45, 12.1, 0.4] |
| peer_chart | [0.5, 2, 5.1, 4.2] | [0.6, 2, 7.1, 4.2] |
| peer_table | [6.05, 2.25, 3.45, 2.75] | [8.35, 2.25, 4.35, 2.75] |
| peer_note | [6.05, 5.25, 3.45, 1] | [8.35, 5.25, 4.35, 1] |

## bridge

Editable stacked-column waterfall construction; endpoint and changes must tie. Values sit in native category labels and the value axis is hidden.

When the walk is small against the level (a few basis points on a three-percent margin), the axis starts just below the lowest level so the steps are legible, and the builder appends "Vertical axis starts at …" to the note. This is the one disclosed exception to zero-based bars. `"baseline": "zero"` forces a zero start. Cumulative levels below zero are unsupported and rejected.

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| title | [0.5, 0.4, 9, 1] | [0.6, 0.4, 12.1, 1] |
| subtitle | [0.5, 1.45, 9, 0.4] | [0.6, 1.45, 12.1, 0.4] |
| bridge | [0.5, 2, 9, 4.1] | [0.6, 2, 12.1, 4.1] |
| bridge_note | [0.5, 6.15, 9, 0.4] | [0.6, 6.15, 12.1, 0.4] |

## table

Native cells; up to seven rows including header and five columns. Columns align by content: text left, figures right. The label column is twice as wide as the others unless `widths` says otherwise. `total_row` sets the last row bold under one thin rule; there are no other borders. The note sits 0.3 in under the table's actual last row.

In 16:9 a table of one or two value columns with a takeaway uses `table_compact` with the takeaway beside it, instead of stretching two columns across twelve inches. Wider tables use the full-width slot in both ratios.

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| title | [0.5, 0.4, 9, 1] | [0.6, 0.4, 12.1, 1] |
| subtitle | [0.5, 1.45, 9, 0.4] | [0.6, 1.45, 12.1, 0.4] |
| table | [0.5, 2, 9, 3.5] | [0.6, 2, 12.1, 3.5] |
| table_note (y follows the table) | [0.5, 5.75, 9, 0.65] | [0.6, 5.75, 12.1, 0.65] |
| table_compact | not used | [0.6, 2, 7.6, 3.5] |
| table_side_note | not used | [8.7, 2, 4, 3.5] |

## section_divider

A concise section label and reason to continue; intentionally sparse.

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| section_title | [0.5, 2.3, 8.5, 1.3] | [0.6, 2.3, 10.7, 1.3] |
| section_subtitle | [0.5, 4, 8.5, 0.8] | [0.6, 4, 10.7, 0.8] |

## appendix

One question per slide. Native calculation or source table, metric definitions and reconciliation support. Same slots and rules as `table`.

## Shared bands

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| source | [0.5, 6.65, 8.5, 0.45] | [0.6, 6.65, 11.5, 0.45] |
| footer | [0.5, 7.15, 8.5, 0.25] | [0.6, 7.15, 11.5, 0.25] |
| page | [9.1, 7.15, 0.4, 0.25] | [12.3, 7.15, 0.4, 0.25] |

## Chart rules

Capacity: eight categories for vertical charts, twelve for horizontal bars, three series (a bridge uses four construction series). Prefer one or two series. No pies, 3-D, images as evidence, stock icons, smoothed lines or legends on single-series charts.

**Labels or axis, never both.** The builder decides from density, and `chart.labels` (`"direct"` or `"axis"`) overrides it:

| Chart | Direct labels, no value axis | Light axis and gridlines, no point labels |
|---|---|---|
| `line` | one series | two or three series |
| `bar`, `column` | one series, or at most eight points in total | more |
| `stacked_column` | up to six categories | more |
| `combo`, bridge | always | never |

Lines carry circle markers, and each line label sits on a background-coloured box so the line never strikes through a number. Category labels are never rotated. A label that cannot fit fails the build with the choice: shorten it, break it with `\n`, or use `bar`. LibreOffice may hyphenate a label that PowerPoint would wrap at a space; an explicit `\n` is deterministic in both.

**Bars start at zero.** A chart with negative values keeps its category labels at the axis edge and leaves room for the outside labels. The bridge baseline above is the only exception and it is disclosed on the slide.

**Combo.** Exactly one column series on the primary axis and exactly one line on a secondary axis, in one chart with one editable workbook. Both value axes are hidden and every point is labelled, so there is no pair of scales to misread; the columns hold the lower half of the plot and the line the upper band. Use it for a dollar amount with its ratio. Visible dual axes are not supported.

A ratio change recompiles from the same source spec into these distinct slots. Actual table height is row count × row height; chart/table titles and sources stay outside the native object.

The builder opens a supplied master, preserves theme/master/layout parts, removes its sample slides from the output, and selects the configured layout. It replaces cloned content placeholders with native objects at approved token positions. The input file is untouched. Master art remains inherited. Configure reserved brand regions in these coordinates; inspect every layout against the actual guide.
