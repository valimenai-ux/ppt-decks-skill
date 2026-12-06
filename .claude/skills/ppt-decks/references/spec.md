# Source and deck JSON contract

Use JSON, UTF-8, and `schema_version: 1`. Paths in `source_data` resolve relative to the deck spec. `deck_core.py` is the authoritative validator; examples demonstrate the supported contract. Unknown slide types/slide keys, unresolved references, nonfinite values, mixed chart bases/units and unsupported cases fail rather than being guessed.

## Source data

Source observations carry `value`, `unit`, `period`, `basis` and `source`. Decimal strings preserve input precision. Ratios are fractions: `"0.0312"` displays as `3.12%`. `basis` is explicit; use `FTE` or `non-FTE` for NIM/efficiency. Other metrics still need a meaningful basis label. Source IDs should identify the file/table/cell or database extract and record, not merely say “Source.” Examples must set `synthetic: true`; real input must set it false.

```json
{
  "schema_version": 1,
  "synthetic": true,
  "meta": {"period": "2026 Q3", "prior": "2026 Q2", "source_label": "Synthetic finance ledger"},
  "observations": {
    "nim_prior": {"value": "0.0300", "unit": "ratio", "period": "2026 Q2", "basis": "FTE", "source": "synthetic:margin:q2"},
    "nim_current": {"value": "0.0312", "unit": "ratio", "period": "2026 Q3", "basis": "FTE", "source": "synthetic:margin:q3"},
    "core": {"value": "75", "unit": "USD_bn", "period": "2026 Q3", "basis": "balance", "source": "synthetic:deposit-ledger:core"},
    "other": {"value": "25", "unit": "USD_bn", "period": "2026 Q3", "basis": "balance", "source": "synthetic:deposit-ledger:other"},
    "total": {"value": "100", "unit": "USD_bn", "period": "2026 Q3", "basis": "balance", "source": "synthetic:independent-control:deposits"}
  },
  "derived": {
    "nim_change": {"op": "difference", "args": ["nim_current", "nim_prior"], "unit": "ratio", "period": "2026 Q3", "basis": "FTE"}
  },
  "reconciliations": [
    {"name": "Deposits tie to control", "left": "total", "right": ["core", "other"], "tolerance": "0"}
  ]
}
```

At least one independent reconciliation is required. `left` must be an observed control total, `right` contains unique component references, and its lineage must not depend on that same control. Equal units, periods and basis are required. Default tolerance is `0.000001` source units. For `ratio` units, tolerance must be between zero and `0.000001` (0.01 basis points); for other units, the maximum is `0.01` source units. Set tolerance to the precision of the source, never large enough to hide a discrepancy. Provide a control for every material total, not a token unrelated check just to satisfy the minimum. A bridge also checks its endpoint exactly.

Supported `derived` operations use references in `args`, with no executable expression language: `sum`, `difference` (two arguments), `ratio` (two, nonzero denominator), `multiply`, `median`, and `rank`. Rank uses the first argument as the subject and remaining arguments as comparators, with `direction: "higher"` or `"lower"`. Derived records need unit/period/basis and must obey these propagation rules:

- `sum`, `difference` and `median` require the same input/output units and matching basis; mixed FTE/non-FTE calculations fail.
- `ratio` divides like-unit inputs and produces `unit: "ratio"`, with matching basis. `rank` compares like-unit inputs and produces `unit: "count"` or `"rank"`.
- `multiply` supports one substantive metric plus dimensionless factors whose unit is `multiple`; output preserves the metric's units and basis. It is not a general dimensional algebra engine.
- `sum`, `median`, `ratio` and `rank` use inputs from their declared period. A `difference` can compare periods and uses either comparison period; disclose the comparison explicitly. A multiplication takes its substantive metric's period.

No constants are embedded in formulas: a required assumption should be a sourced observation. Cycles, duplicate argument references and missing IDs fail. Preserve comparability and disclose any legitimate transformation.

## Bound narrative

Numeric slide copy must use `{{observation_or_derived_id:format}}`:

| Format | Meaning | Example |
|---|---|---|
| `pct2` | Ratio × 100, two decimals and `%` | `3.12%` |
| `bps0` | Ratio × 10,000, whole basis points | `12 bps` |
| `num1` | Numeric value, one decimal, thousands separators | `2,808.0` |
| `int0` | Whole numeric value | `4` |
| `usdmm0` | Dollars in millions, scaled from the declared source unit | `$702MM` |
| `usdbn1` | Dollars in billions, scaled from the declared source unit | `$90.0B` |
| `x1` | A multiple; source unit must be `multiple` | `1.3x` |
| `text` | Text-only metadata via `{{meta.period:text}}` | `Q3 2026` |

Prefix any numeric format with `s` to show the sign of a change: `{{nim_change:sbps0}}` gives `+12 bps` or `-9 bps`. Without the prefix a positive value has no sign. Lead with percentages and ratios; use the dollar formats for context.

The dollar formats convert units for you and refuse to guess. The observation's `unit` must be one of `USD`, `USD_thousands`, `USD_millions` (also `USD_m`, `USD_mm`), `USD_billions` (also `USD_bn`, `USD_b`), in any letter case. `75000` in `USD_millions` renders as `$75.0B` with `usdbn1`.

Zero through four decimal places are supported. Rounding is half-up and a rounded negative zero displays as zero. Narrative literal digits and malformed tokens fail. Titles, subtitles, takeaways, chart categories/series names, table cells and notes use this contract. Text metadata may contain qualitative/source labels without digits. Numeric text metadata is limited to a standalone ISO date (`2026-09-30`), year (`2026`, `FY 2026`) or quarter (`2026 Q3`, `Q3 2026`). Quantitative claims such as `3.12%`, numbered source descriptions and mixed date-plus-prose strings must not pass through metadata. Bind date metadata into the surrounding prose instead. Slide pagination and generated peer statistics are controlled exceptions. Preserve full source precision for arithmetic; display rounding does not alter controls.

## Deck spec

```json
{
  "schema_version": 1,
  "source_data": "source.json",
  "slides": [
    {
      "type": "single_chart",
      "title": "FTE margin rises from the prior quarter",
      "subtitle": "Quarterly FTE NIM | {{meta.period:text}}",
      "chart": {
        "kind": "line",
        "categories": ["{{meta.prior:text}}", "{{meta.period:text}}"],
        "series": [{"name": "FTE NIM", "refs": ["nim_prior", "nim_current"]}],
        "number_format": "0.00%"
      },
      "takeaway": "FTE NIM reaches {{nim_current:pct2}}, up {{nim_change:bps0}}",
      "source_note": "Source: {{meta.source_label:text}}. FTE; synthetic data.",
      "notes": "Quarterly comparison uses the same FTE basis."
    }
  ]
}
```

The sample uses a factual comparison. Add causal attribution only when corresponding evidence supports it.

Each slide requires `type`, `title` and `subtitle`. Every type except `title` and `section_divider` also requires `source_note`; on those two it is optional. Optional `notes` records interpretation, methods and detailed provenance. The supported payloads are:

| Type | Additional fields |
|---|---|
| `title` | Subject in title; audience/period in subtitle |
| `exec_summary` | `points`: one to three findings; optional `kpis`: two or three key figures |
| `single_chart` | `chart`, `takeaway` |
| `two_chart` | `charts`: exactly two chart objects, each with `label`; `takeaway` |
| `peer_comparison` | `peer` object described below |
| `bridge` | `bridge` object described below; `takeaway` |
| `table` | `table`; optional `takeaway` |
| `section_divider` | Subject in title; scope in subtitle |
| `appendix` | `table`; optional `takeaway` |

Unknown slide, chart and table keys fail, so a misspelt option cannot be silently ignored.

### Executive summary

```json
{
  "type": "exec_summary",
  "title": "Asset repricing expands NIM to {{nim_current:pct2}}",
  "subtitle": "Margin review | fully taxable equivalent (FTE)",
  "source_note": "Source: {{meta.source_label:text}}. FTE; synthetic data.",
  "kpis": [
    {"value": "{{nim_current:pct2}}", "label": "NIM, FTE", "caption": "{{nim_change:sbps0}} from prior quarter"},
    {"value": "{{quarter_nii:usdmm0}}", "label": "Net interest income, FTE"}
  ],
  "points": [
    {"lead": "Repricing drives the gain.", "text": "Loan repricing adds {{loan_effect:bps0}}."},
    "Deposit costs take part of it back."
  ]
}
```

A point is either a plain string or an object with exactly `lead` (a short bold statement) and `text` (one supporting sentence). `kpis` is optional: two or three figures, each with a `value` that must contain a bound token, a `label`, and an optional `caption`. Layout differs by ratio; see [slide-types.md](slide-types.md).

### Charts

Chart kinds are `line`, `bar`, `column`, `stacked_column` and `combo`. Each series has `name` and source `refs` matching category count. The token configuration limits series and categories. Series on one axis must share units and basis; percentages require ratio source units and a percentage number format. Use a line for ordered time, a column for signed changes by category, a horizontal bar for a ranking, stacked columns only for additive parts whose total matters, and a combo for a dollar amount with its ratio.

| Chart field | Meaning |
|---|---|
| `kind`, `categories`, `series` | Required. Categories are bound text. |
| `number_format` | One of the whitelisted forms: `0`, `0.0`, `0.00`, `#,##0`, `#,##0.0`, each optionally with a leading `$` (USD units only) or a trailing `%` (ratio units only). Anything else fails: literal text, scaling commas and conditional sections can change the displayed magnitude. |
| `labels` | Optional `"direct"` or `"axis"`. Default is chosen from density; see [slide-types.md](slide-types.md). |
| `highlight` | Optional category name drawn in the accent colour, others in the comparison colour. |
| `line_series`, `line_number_format` | `combo` only: exactly one line series on the secondary axis and its format. `series` then holds exactly one nonnegative column series. |
| `label` | `two_chart` only: the small heading above each chart. |

```json
{"kind": "combo",
 "categories": ["{{meta.prior:text}}", "{{meta.period:text}}"],
 "series": [{"name": "Net interest income, FTE", "refs": ["nii_prior", "nii_current"]}],
 "line_series": [{"name": "NIM, FTE", "refs": ["nim_prior", "nim_current"]}],
 "number_format": "#,##0", "line_number_format": "0.00%"}
```

A category label that cannot fit fails the build. Shorten it, insert `\n` where it should break, or use `bar`. Negative values are supported in `bar`, `column` and `line`; use `column` for signed changes.

### Tables

Tables contain `headers`, rectangular `rows`, optional column `widths` as positive fractions summing to one, and optional `total_row: true`, which sets the last row bold under a single rule. All cell content is text or bound text. Header counts toward row capacity. Without `widths` the first column is twice as wide as the others. A column whose every body cell contains a figure is right aligned; text columns are left aligned. Split over-capacity tables; never reduce fonts or row height to hide overflow.

### Basis labels

If any figure on a slide has basis `FTE`, the slide's visible text (title, subtitle, chart labels, table cells or source note) must say `FTE` or "taxable equivalent"; "FTE unless stated" in the source note is enough. A slide that says FTE while none of its figures are FTE also fails. "non-FTE" does not count as an FTE label.

## Peer comparisons

```json
{
  "label": "FTE NIM",
  "direction": "higher",
  "basis": "FTE",
  "median_ref": "peer_nim_median",
  "records": [
    {"bank": "CNB", "role": "cnb", "ref": "cnb_nim"},
    {"bank": "Peer Alder", "role": "peer", "ref": "alder_nim"},
    {"bank": "Peer Birch", "role": "peer", "ref": "birch_nim"},
    {"bank": "GSIB Cedar", "role": "gsib", "ref": "cedar_nim"}
  ]
}
```

Optional `"format": "pct1"` shows one decimal in the chart and table (use it for efficiency ratios); the default is `pct2`. Up to ten peers fit beside CNB and the median.

Exactly one bank is `CNB` with role `cnb`; at least two other banks have role `peer`. Optional `gsib` records form a separate median population. Names and observation references must be distinct. Inputs must be ratios for a common period and basis. `basis` defaults to `FTE`; use explicit `non-FTE` for non-tax-equivalent NIM/efficiency. Other metrics require their actual explicit basis, such as `regulatory` for CET1 or `GAAP`, consistently across inputs. Do not label capital or balance ratios FTE. Efficiency normally uses `lower`; NIM normally uses `higher`. No silent missing values or population overlap.

`peer.median_ref` is required and must identify a source `derived` record with `op: "median"`. Its `args` must be exactly the `ref` population of the slide's `role: "peer"` records, excluding CNB and GSIBs. For this example, define `peer_nim_median` with `args: ["alder_nim", "birch_nim"]`, ratio units, matching period and FTE basis. Use `{{peer_nim_median:pct2}}` for the narrative median. A missing, extra or CNB input fails instead of producing different peer medians in the text and native table.

The builder displays CNB, unweighted peer median excluding CNB, and competition rank among CNB plus peers; ties share rank and subsequent ranks skip accordingly. The ranked chart draws the peer median as its own bar, bound to `median_ref`; the name `Peer median` is therefore reserved. A GSIB median, when present, excludes CNB and regular peers. The visible note states rank direction and the exclusion rule. Use the source note to identify period, peer population and metric definition.

## Bridge/waterfall

The `bridge` object has `start`, `end`, `changes` (source references), `categories` (start, each change, end), and optional `number_format`, `level_format`, `change_format` and `baseline`. Start plus signed changes must equal end exactly; components share units and basis. Ratio units default to axis format `0.00%`, endpoint format `pct2` and change format `bps0`. Other units default to axis format `0.0` and `num1` for endpoint/change labels. Specify consistent units in the subtitle/source note and use supported bound formats for any override.

`baseline` is `"auto"` (default) or `"zero"`. With `auto`, when the range of the walk is under a quarter of its highest level, the vertical axis starts just below the lowest level so the steps can be read, and the slide note gains a generated sentence stating the starting value. Otherwise, and always with `zero`, the axis starts at zero. The value axis is hidden in both cases because the values are in the labels.

It is an editable stacked-column chart with an invisible base, increases, decreases and endpoints. Source-bound endpoint/change values are included in **native category labels**, preserving editable labels and valid chart XML. Reference order follows start, changes, end. Cumulative levels must remain nonnegative; unsupported cross-zero bridges fail. Choose a native table if a faithful bridge cannot be represented by this implementation. Do not insert a screenshot.

## Build and check

```text
python .claude/skills/ppt-decks/scripts/preflight.py
python .claude/skills/ppt-decks/scripts/deck_builder.py deck.json --output corporate-local/deck.pptx --ratio 4:3
python .claude/skills/ppt-decks/scripts/check_deck.py corporate-local/deck.pptx --spec deck.json --renderer auto --output-dir corporate-local/check
```

`preflight.py` reports which renderer this machine supports. Where neither LibreOffice nor PowerPoint automation is permitted, export the slides from PowerPoint by hand and pass the folder with `--rendered-dir` instead of `--renderer`; see [verification.md](verification.md). Saved reports use paths relative to the report, so they can be shared without exposing a user or machine name.

Supply the same `--tokens` file to both commands when overriding defaults. Real data additionally needs an approved style and actual ratio-matching template whose SHA-256 matches `style.approved_template_sha256` for that ratio. Explicit `--template` overrides the configured ratio environment path but does not bypass the hash check. Any template-based output, even for synthetic data, must stay outside this repo or under ignored `corporate-local/`. See [corporate-setup.md](corporate-setup.md) for activation and [verification.md](verification.md) for release acceptance.
