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

| Format | Meaning |
|---|---|
| `pct2` | Ratio × 100, two decimals and `%` |
| `bps0` | Ratio × 10,000, whole basis points |
| `num1` | Numeric value, one decimal |
| `int0` | Whole numeric value |
| `text` | Text-only metadata via `{{meta.period:text}}` |

Zero through four decimal places are supported. Narrative literal digits and malformed tokens fail. Titles, subtitles, takeaways, chart categories/series names, table cells and notes use this contract. Text metadata may contain qualitative/source labels without digits. Numeric text metadata is limited to a standalone ISO date (`2026-09-30`), year (`2026`, `FY 2026`) or quarter (`2026 Q3`, `Q3 2026`). Quantitative claims such as `3.12%`, numbered source descriptions and mixed date-plus-prose strings must not pass through metadata. Bind date metadata into the surrounding prose instead. Slide pagination and generated peer statistics are controlled exceptions. Preserve full source precision for arithmetic; display rounding does not alter controls.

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

Each slide requires `type`, `title`, `subtitle` and `source_note`; optional `notes` records interpretation, methods and detailed provenance. The supported payloads are:

| Type | Additional fields |
|---|---|
| `title` | Subject in title; audience/period in subtitle |
| `exec_summary` | `points`: one to three short statements |
| `single_chart` | `chart`, `takeaway` |
| `two_chart` | `charts`: exactly two chart objects, each with `label`; `takeaway` |
| `peer_comparison` | `peer` object described below |
| `bridge` | `bridge` object described below; `takeaway` |
| `table` | `table`; optional `takeaway` |
| `section_divider` | Subject in title; scope in subtitle |
| `appendix` | `table`; optional `takeaway` |

Chart kinds are `line`, `bar`, `column`, `stacked_column`. Each series has `name` and source `refs` matching category count. The token configuration limits series/categories. A chart must share units and basis; percentages require ratio source units and a percentage number format. Use a bar/column for categorical magnitude, a line for ordered time, and stacked columns only for additive parts whose total matters. `highlight` can identify the focal category where supported; use approved tokens for styling.

Tables contain `headers`, rectangular `rows`, and optional column `widths` as positive fractions summing to one. All cell content is text or bound text. Header counts toward row capacity. Numeric columns are right aligned by the builder. Split over-capacity tables; never reduce fonts or row height to hide overflow.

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

Exactly one bank is `CNB` with role `cnb`; at least two other banks have role `peer`. Optional `gsib` records form a separate median population. Names and observation references must be distinct. Inputs must be ratios for a common period and basis. `basis` defaults to `FTE`; use explicit `non-FTE` for non-tax-equivalent NIM/efficiency. Other metrics require their actual explicit basis, such as `regulatory` for CET1 or `GAAP`, consistently across inputs. Do not label capital or balance ratios FTE. Efficiency normally uses `lower`; NIM normally uses `higher`. No silent missing values or population overlap.

`peer.median_ref` is required and must identify a source `derived` record with `op: "median"`. Its `args` must be exactly the `ref` population of the slide's `role: "peer"` records, excluding CNB and GSIBs. For this example, define `peer_nim_median` with `args: ["alder_nim", "birch_nim"]`, ratio units, matching period and FTE basis. Use `{{peer_nim_median:pct2}}` for the narrative median. A missing, extra or CNB input fails instead of producing different peer medians in the text and native table.

The builder displays CNB, unweighted peer median excluding CNB, and competition rank among CNB plus peers; ties share rank and subsequent ranks skip accordingly. A GSIB median, when present, excludes CNB and regular peers. The visible note states rank direction and the exclusion rule. Use the source note to identify period, peer population and metric definition.

## Bridge/waterfall

The `bridge` object has `start`, `end`, `changes` (source references), `categories` (start, each change, end), and optional `number_format`, `level_format` and `change_format`. Start plus signed changes must equal end exactly; components share units and basis. Ratio units default to axis format `0.00%`, endpoint format `pct2` and change format `bps0`. Other units default to axis format `0.0` and `num1` for endpoint/change labels. Specify consistent units in the subtitle/source note and use supported bound formats for any override.

It is an editable stacked-column chart with an invisible base, increases, decreases and endpoints. Source-bound endpoint/change values are included in **native category labels**, preserving editable labels and valid chart XML. Reference order follows start, changes, end. Cumulative levels must remain nonnegative; unsupported cross-zero bridges fail. Choose a native table if a faithful bridge cannot be represented by this implementation. Do not insert a screenshot.

## Build and check

```text
python skills/ppt-decks/scripts/deck_builder.py deck.json --output corporate-local/deck.pptx --ratio 4:3
python skills/ppt-decks/scripts/check_deck.py corporate-local/deck.pptx --spec deck.json --renderer auto --output-dir corporate-local/check
```

Supply the same `--tokens` file to both commands when overriding defaults. Real data additionally needs an approved style and actual ratio-matching template whose SHA-256 matches `style.approved_template_sha256` for that ratio. Explicit `--template` overrides the configured ratio environment path but does not bypass the hash check. Any template-based output, even for synthetic data, must stay outside this repo or under ignored `corporate-local/`. See [corporate-setup.md](corporate-setup.md) for activation and [verification.md](verification.md) for release acceptance.
