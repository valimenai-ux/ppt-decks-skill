# Slide types and independent ratio layouts

All coordinates are inches: x, y, width, height. These are generic provisional values, **PENDING CNB STYLE GUIDE**. The corporate guide overrides styling and slot placement; retain the user-required dimensions. No scaling is applied between ratios.

4:3: 10 × 7.5 in. 16:9: 13.333 × 7.5 in. Both reserve source and footer bands. Body copy is at least 17 pt; tables 13 pt; chart labels 12 pt; source notes 10 pt. Text never shrinks. Cut copy or split the slide.

| Role | 4:3 pt | 16:9 pt |
|---|---:|---:|
| cover | 34 | 38 |
| title | 27 | 30 |
| body | 18 | 19 |
| takeaway | 19 | 21 |
| table | 14 | 16 |
| chart | 13 | 14 |
| note | 10 | 10 |
| section | 32 | 36 |

## title

Minimal topic/decision cover; no icons or banners.

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| cover_title | [0.5, 2.0, 8.4, 1.5] | [0.6, 2.0, 10.7, 1.5] |
| cover_subtitle | [0.5, 4.0, 8.4, 0.8] | [0.6, 4.0, 10.7, 0.8] |

## exec_summary

Answer first, then evidence and implication. One to three prose findings; no default bullets.

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| title | [0.5, 0.4, 9, 0.95] | [0.6, 0.4, 12.1, 0.95] |
| subtitle | [0.5, 1.45, 9, 0.4] | [0.6, 1.45, 12.1, 0.4] |
| summary_1 | [0.5, 2.0, 9, 1.0] | [0.6, 2.0, 11.4, 1.0] |
| summary_2 | [0.5, 3.4, 9, 1.0] | [0.6, 3.4, 11.4, 1.0] |
| summary_3 | [0.5, 4.8, 9, 1.0] | [0.6, 4.8, 11.4, 1.0] |

## single_chart

One native chart and a short adjacent interpretation.

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| title | [0.5, 0.4, 9, 0.95] | [0.6, 0.4, 12.1, 0.95] |
| subtitle | [0.5, 1.45, 9, 0.4] | [0.6, 1.45, 12.1, 0.4] |
| chart | [0.5, 2.0, 6.05, 4.15] | [0.6, 2.0, 8.0, 4.15] |
| takeaway | [6.9, 2.2, 2.6, 3.75] | [9.15, 2.2, 3.55, 3.75] |

## two_chart

Two charts answering the same question. Explicit metrics and bases; identical units/scales when directly comparable.

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| title | [0.5, 0.4, 9, 0.95] | [0.6, 0.4, 12.1, 0.95] |
| subtitle | [0.5, 1.45, 9, 0.4] | [0.6, 1.45, 12.1, 0.4] |
| label_left | [0.5, 1.95, 4.3, 0.3] | [0.6, 1.95, 5.7, 0.3] |
| label_right | [5.2, 1.95, 4.3, 0.3] | [7.0, 1.95, 5.7, 0.3] |
| chart_left | [0.5, 2.2, 4.3, 3.8] | [0.6, 2.2, 5.7, 3.8] |
| chart_right | [5.2, 2.2, 4.3, 3.8] | [7.0, 2.2, 5.7, 3.8] |
| comparison_note | [0.5, 6.15, 9, 0.4] | [0.6, 6.15, 12.1, 0.4] |

## peer_comparison

Native ranked bar and native summary table. CNB, median excluding CNB, competition rank including CNB, optional separate GSIB median.

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| title | [0.5, 0.4, 9, 0.95] | [0.6, 0.4, 12.1, 0.95] |
| subtitle | [0.5, 1.45, 9, 0.4] | [0.6, 1.45, 12.1, 0.4] |
| peer_chart | [0.5, 2.0, 5.1, 4.2] | [0.6, 2.0, 7.1, 4.2] |
| peer_table | [6.05, 2.25, 3.45, 2.75] | [8.35, 2.25, 4.35, 2.75] |
| peer_note | [6.05, 5.25, 3.45, 1] | [8.35, 5.25, 4.35, 1] |

## bridge

Editable stacked-column waterfall construction; endpoint and changes must tie. Cumulative levels below zero are unsupported and rejected.

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| title | [0.5, 0.4, 9, 0.95] | [0.6, 0.4, 12.1, 0.95] |
| subtitle | [0.5, 1.45, 9, 0.4] | [0.6, 1.45, 12.1, 0.4] |
| bridge | [0.5, 2.0, 9, 4.1] | [0.6, 2.0, 12.1, 4.1] |
| bridge_note | [0.5, 6.15, 9, 0.4] | [0.6, 6.15, 12.1, 0.4] |

## table

Native cells; up to seven rows including header and five columns. Align labels left and values right; explicit units.

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| title | [0.5, 0.4, 9, 0.95] | [0.6, 0.4, 12.1, 0.95] |
| subtitle | [0.5, 1.45, 9, 0.4] | [0.6, 1.45, 12.1, 0.4] |
| table | [0.5, 2.0, 9, 3.5] | [0.6, 2.0, 12.1, 3.5] |
| table_note | [0.5, 5.75, 9, 0.65] | [0.6, 5.75, 12.1, 0.65] |

## section_divider

A concise section label and reason to continue; intentionally sparse.

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| section_title | [0.5, 2.3, 8.5, 1.3] | [0.6, 2.3, 10.7, 1.3] |
| section_subtitle | [0.5, 4.0, 8.5, 0.8] | [0.6, 4.0, 10.7, 0.8] |

## appendix

One question per slide. Native calculation or source table, metric definitions and reconciliation support.

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| title | [0.5, 0.4, 9, 0.95] | [0.6, 0.4, 12.1, 0.95] |
| subtitle | [0.5, 1.45, 9, 0.4] | [0.6, 1.45, 12.1, 0.4] |
| table | [0.5, 2.0, 9, 3.5] | [0.6, 2.0, 12.1, 3.5] |
| table_note | [0.5, 5.75, 9, 0.65] | [0.6, 5.75, 12.1, 0.65] |

## Shared bands

| Slot | 4:3 (x, y, w, h) | 16:9 (x, y, w, h) |
|---|---|---|
| source | [0.5, 6.65, 8.5, 0.45] | [0.6, 6.65, 11.5, 0.45] |
| footer | [0.5, 7.15, 8.5, 0.2] | [0.6, 7.15, 11.5, 0.2] |
| page | [9.1, 7.15, 0.4, 0.2] | [12.3, 7.15, 0.4, 0.2] |

Chart limits: eight categories, three series (bridge uses four construction series), no pies, 3-D, dual axes, stock icons, or images as evidence. Prefer one or two series. A ratio change recompiles from the same source spec into these distinct slots. Actual table height is row count × row height; chart/table titles and sources stay outside the native object.

The builder opens a supplied master, preserves theme/master/layout parts, removes its sample slides from the output, and selects the configured layout. It replaces cloned content placeholders with native objects at approved token positions. The input file is untouched. Master art remains inherited. Configure reserved brand regions in these coordinates; inspect every layout against the actual guide.
