# Layout chooser

Geometry and capacities come from `assets/brand.json`; do not reproduce coordinates in a spec. Default 4:3; 16:9 uses independent geometry. Preserve font floors; shorten or split overflow. Optional slide `layout` selects a named recipe from `ratios[ratio].layouts`; its components, slot overrides and limits live in the brand config. `style.layouts` selects template master/layout indices.

| Message/evidence | `type` | Payload |
|---|---|---|
| Subject and audience | `title` | title, subtitle |
| Answer first | `exec_summary` | 1–3 points; optional 2–3 kpis |
| One metric over time | `single_chart` | line chart, takeaway |
| Amount and its ratio | `single_chart` | combo chart, takeaway |
| Additive mix | `single_chart` | stacked_column chart, takeaway |
| Signed changes / ranking | `single_chart` | column / bar chart, takeaway |
| Two measures proving one claim | `two_chart` | two labelled charts, takeaway |
| CNB relative to peers | `peer_comparison` | peer |
| Reconciled movement | `bridge` | bridge, takeaway |
| Exact multidimensional values | `table` | table; optional takeaway |
| Section scope | `section_divider` | title, subtitle |
| Methods and controls | `appendix` | table; optional takeaway |

Use varied evidence structures. More than one-third prose slides or two consecutive prose slides fails. Default table capacity includes header: seven rows, five columns. Charts normally allow eight categories/three series; bars allow twelve categories. The active brand controls these limits.

Named slots: title/subtitle; chart/takeaway; chart_left/chart_right plus label_left/label_right; table/table_note; peer_chart/peer_table/peer_note; bridge/bridge_note; summary_1–3 and kpi_region; cover_title/cover_subtitle; section_title/section_subtitle. Source/footer/page bands remain reserved.

Character caps in both ratio recipes: title 95; subtitle 140; takeaway 240; source_note 260; summary lead/text 65/180; KPI label/caption 38/65; table cell 140. These are ceilings, not fit guarantees; active brand limits and slot fit still apply. Provisional type sizes (4:3/16:9 pt): title 27/30, body 18/19, chart 13/14, table 14/16, note 10/10. The 4:3 summary puts KPIs above findings; 16:9 puts them alongside. Wide compact tables may use table_compact/table_side_note.
