# Compact JSON contract

Both files use `schema_version: 1`. Spec: `{"schema_version":1,"source_data":"data.json","slides":[...]}`. Source paths resolve relative to the spec. Use only supported keys; unknown fields fail.

Source: `synthetic` boolean, `meta` text/date labels, `observations`, optional `derived`, and `reconciliations`. Each observation is `{"value":"0.0312","unit":"ratio","period":"Q3 2026","basis":"FTE","source":"file/table/cell"}`. Decimal strings preserve precision; ratios are fractions. Derived records have `op`, reference-ID `args`, `unit`, `period`, `basis`; operations: sum, difference, ratio, multiply, median, rank (direction higher/lower). No constants or executable formulas; source assumptions explicitly. Keep compatible units/basis/periods; difference may compare periods.

At least one independent reconciliation: `{"name":"Control","left":"observed_total","right":["component_a","component_b"],"tolerance":"0"}`. Cover every material total; components cannot depend on that control. Tolerance cannot exceed 0.000001 for ratios or 0.01 otherwise. Never loosen it to hide a mismatch.

All slide types need `type`, `title`, `subtitle`; evidence slides also need `source_note`. Optional `notes` holds methods/provenance; `layout` selects a named brand recipe while `type` retains its meaning. Numeric copy uses `{{id:format}}`, including titles, labels and table cells; no literal digits. Formats: pct2, bps0, num1, int0, usdmm0, usdbn1, x1; suffix precision 0–4, prefix `s` for signed change. Dollar formats convert declared USD units. `{{meta.period:text}}` accepts standalone year/quarter/ISO date; metadata cannot conceal quantities.

- `exec_summary`: `points` strings or `{lead,text}`; optional `kpis` with bound `value`, `label`, optional `caption`.
- Chart: `{"kind":"line","categories":["{{meta.period:text}}"],"series":[{"name":"FTE NIM","refs":["nim"]}],"number_format":"0.00%"}`. Kinds: line, bar, column, stacked_column, combo. Optional labels direct/axis, highlight category. `two_chart.charts` has exactly two charts with `label`; otherwise use `chart`. Combo adds one `line_series` and `line_number_format`, with one nonnegative column series. Formats: 0, 0.0, 0.00, #,##0, #,##0.0, optionally $ prefix or % suffix; no scaling commas or arbitrary text.
- Table: `headers`, rectangular `rows` of bound/text cells; optional positive `widths` summing to one and `total_row:true` for the last row.
- Peer: `label`, `direction` higher/lower, explicit `basis`, `median_ref`, `records:[{bank,role,ref}]`; roles cnb/peer/gsib. Exactly one CNB, at least two peers, matching ratio units/basis/period. `median_ref` must be a derived median of exactly peer refs. Optional format pct1/pct2.
- Bridge: start/end reference IDs, changes reference array, categories for start/changes/end; optional number_format, level_format, change_format, baseline auto/zero. Start + changes must equal end exactly; cumulative levels cannot cross below zero.

Minimal worked files: `assets/example.spec.json` and `assets/example.data.json`; read only if needed. For revisions retain separate source snapshots, not two specs pointing to a source file that was overwritten.
