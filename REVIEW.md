# Review of the ppt-decks skill

Reviewed 2026-12-01 and completed 2026-12-02 on branch `claude/review-enhance`, against commit `35b0d52`. Method: read every document, reference, token, script and test; rebuilt all six golden decks into a scratch directory and looked at all 32 rendered slides; ran a 20-case mutation probe against `check_deck.py`; built and rendered nine edge-case slides (long labels, 3×8 series, negative values, stacked columns, a 7×5 table, long copy). The baseline was green before any change: 101 tests passed and all six decks reported `PASSED`.

The architecture is sound and stays: the declarative scene compiled by `deck_core.py`, Decimal lineage, the independent re-derivation in the checker, the template hash gate, the ratio-specific token grids, the copy-based installer and the pending-style gate. Findings below are ranked by impact. Each names the evidence, why it matters and the fix. The **Disposition** line records what was done on this branch; [VERIFICATION.md](VERIFICATION.md) has the test and render results. Slide images cited as evidence are the ones at commit `35b0d52`; the golden folder now holds the rebuilt decks.

Paths are relative to `.claude/skills/ppt-decks/` unless they start at the repository root. Line numbers refer to commit `35b0d52`.

## Ranked findings

### 1. Every paragraph and every table cell is written with schema-invalid child order

- **Evidence.** `scripts/deck_builder.py:45-50` appends `a:buNone` after python-pptx has already written `a:defRPr`. Every text paragraph in every golden deck therefore reads `<a:pPr>…<a:defRPr/><a:buNone/></a:pPr>`. ECMA-376 `CT_TextParagraphProperties` is a sequence in which the bullet group precedes `defRPr`. `scripts/deck_builder.py:77-94` calls `cell.fill.solid()` and then appends `a:lnL/lnR/lnT/lnB`, giving `<a:tcPr><a:solidFill/><a:lnL/>…`; `CT_TableCellProperties` requires the borders before the fill. Confirm with `unzip -p examples/golden/margin-nim-4x3.pptx ppt/slides/slide5.xml`.
- **Why it matters.** LibreOffice tolerates out-of-order children, which is why all renders looked right. Desktop PowerPoint validates sequence order and commonly answers with "PowerPoint found a problem with content… Repair", or silently drops the offending element. The corporate deliverable is opened in PowerPoint, and PowerPoint was never available to test. This is the single most likely first failure on the corporate machine and it affects every slide.
- **Fix.** Insert elements in schema order, add a test that walks every `a:pPr` and `a:tcPr` in a built deck, and add a checker rule so a hand-edited deck cannot regress.
- **Related hardening.** Font size, weight, colour and family are written only as paragraph defaults (`a:pPr/a:defRPr`), which PowerPoint itself never writes for slide text. Run-level `a:rPr` is what every consumer honours. I could not show a failure here (LibreOffice and macOS Quick Look both honour the paragraph default), so this is a precaution, not a proven defect.
- **Disposition.** Fixed. Run-level properties are now written as well.

### 2. Negative bar and column values render as positive in the LibreOffice verification render

- **Evidence.** A column chart built from `[-1.2%, 0.4%, -2.0%, …]` renders as upward bars labelled `1.2%`, `0.4%`, `2.0%`. The chart XML holds the correct negative values; python-pptx omits `c:invertIfNegative`, and this LibreOffice build then draws absolute values. Adding `<c:invertIfNegative val="0"/>` (which PowerPoint itself always writes) restores correct bars and signed labels. Line charts are unaffected.
- **Why it matters.** The documented macOS/Linux QA path is "render with LibreOffice and inspect every PNG". A deposit outflow or negative variance would be shown, and approved, as a positive number. No golden deck contains a negative bar, so this was never seen. `scripts/deck_builder.py:130-131` also pins the axis minimum to the most negative value, leaving its outside-end label no room.
- **Fix.** Write the element explicitly on every bar/column series, keep category labels at the axis edge (`tickLblPos low`) when values are signed, pad the axis so the label fits, and put a signed column chart in a golden deck.
- **Disposition.** Fixed.

### 3. The NIM bridge hides its own message

- **Evidence.** `examples/golden/margin-nim-4x3/slides/slide-004.png` and the 16:9 twin. The bridge is drawn on a zero-based axis, so the 3.00% and 3.12% endpoints fill the plot and the +18, −9 and +3 bps steps are slivers; "Mix +3 bps" is a hairline. The value axis (0.00%–3.50%) duplicates the labels already carried in the categories.
- **Why it matters.** The NIM walk is the flagship ALCO slide. Its title says repricing offsets deposit pressure, and the picture cannot show it. An executive cannot read direction or relative size in seconds.
- **Fix.** When the walk is small relative to the level, start the axis just below the lowest level so the steps use the plot height, hide the value axis, and generate a visible disclosure of the starting value. Keep `"baseline": "zero"` as an explicit option, and keep ordinary bars zero-based.
- **Disposition.** Fixed.

### 4. Line charts strike through their own labels and repeat every value on an axis

- **Evidence.** `margin-nim-*/slide-003.png`, `alco-funding-*/slide-003.png`, and worst `alco-funding-*/slide-004.png`, where "2.25%", "2.15%" and "2.00%" are crossed by the line. Every line chart also shows a nine-tick value axis beside four direct labels. A 3-series × 8-period probe produces an unreadable pile of 24 labels and still passes the checker.
- **Why it matters.** Collisions and redundant axes are the difference between a default chart and a finished one. This is the most visible "generated" tell in the decks.
- **Fix.** One labelling policy decided at compile time: sparse charts get direct labels, markers and no value axis; dense charts get a light axis with gridlines and no point labels. Mask the line behind each label. Stop LibreOffice from rotating category labels, and fail early when a category label cannot fit a vertical chart.
- **Disposition.** Fixed. One cosmetic limit remains: the label mask leaves a small gap where a steeply falling line passes behind a label (`alco-funding-*/slide-004.png`, right chart).

### 5. The executive summary is title-plus-bullets without the bullet characters

- **Evidence.** Slide 2 of all six decks: three unstyled 18 pt paragraphs at fixed positions. There is no hierarchy between conclusion, evidence and ask, and no headline figure. In 16:9 each line runs 11.4 in (about 105 characters).
- **Why it matters.** It is the first content slide a Board member reads, and it is the pattern the brief bans. The 16:9 version is the 4:3 version with wider boxes.
- **Fix.** Give each finding a bold lead-in and a supporting sentence, separate findings with thin rules, and allow two to four type-only key figures (large source-bound value, small label). Compose the ratios differently: figures across the top in 4:3, in a right-hand column in 16:9, with a readable line length.
- **Disposition.** Fixed. Plain string points still work.

### 6. Chart types ALCO and Board decks rely on are missing or unexercised

- **Evidence.** `scripts/deck_core.py:292` allows `line`, `bar`, `column`, `stacked_column`. There is no bar-plus-line chart, so the standard "NII in dollars with NIM in percent" picture cannot be built; `references/slide-types.md:126` bans dual axes outright. `column` and `stacked_column` appear in no golden deck, so their rendering was never part of the visual record. The peer chart is capped at eight bars (`assets/brand.json` `chart.max_categories`), so a peer group larger than seven banks cannot be shown. A bridge whose running total crosses zero is rejected.
- **Why it matters.** Funding mix is a stacked column, NII/NIM is a combo, and peer groups are routinely ten or more banks.
- **Fix.** Add a `combo` kind: one column series on the primary axis and one line on a secondary axis, both value axes hidden and every point labelled, so there is no dual scale to misread. Raise the horizontal-bar capacity. Add stacked-column, combo and signed-column slides to the golden decks.
- **Disposition.** Fixed, except cross-zero bridges, which still fail explicitly (see "Left alone").

### 7. The checker does not enforce most of the styling it claims to

- **Evidence.** `references/anti-patterns.md` lists "OOXML checks", "Token/style checks" and "Chart settings" as enforcement. Mutating a valid deck and refreshing its hash, these all still pass: gradient slide background; gradient or shadow inside a chart; off-token font; off-palette text colour; off-palette series colour; added gridlines; bar axis truncated to 2.5%; table cell borders; added legend; secondary axis; hidden slide; vertically centred text; filled and outlined text box; smoothed line. At spec level these also pass: a six-slide deck that is all prose slides; topic titles of four or more words ("Funding and liquidity update"); FTE data with no FTE label on the slide; a number format with a literal percent sign that displays 3.12% as 0.03%. Causes: `scripts/check_deck.py:481-485` searches only the shape's own XML, not the chart part or the slide background; there is no palette, font-family, axis, gridline or border check at all; `:499-501` flags a title only when it is under four words, ends with a question mark, or matches eleven fixed strings.
- **Why it matters.** The checker is the control that stops a hand-edited or agent-edited deck from drifting back to generic. As written it guards numbers well and appearance barely.
- **Fix.** Add each check with a negative test, and correct `anti-patterns.md` so its enforcement column is true.
- **Disposition.** Fixed. 27 mutation cases and four negative spec fixtures were added; the original 20-case probe now fails on every case.

### 8. Number formatting stops short of what bankers write

- **Evidence.** `scripts/deck_core.py:181-193` supports `pct`, `bps`, `num`, `int` only. There is no `$MM`/`$B` format, no explicit sign (the summary reads "The deposit contribution is -9 bps"), and no multiple. `scripts/deck_core.py:362-363` hard-codes peer values to two decimals, so efficiency shows as `57.50%` and `55.00%`. Chart `number_format` is free text checked only for the presence of `%` (`:310-312`).
- **Why it matters.** Dollar context needs units an executive recognises; false precision is on the skill's own banned list; and an unvalidated format string is a hole in "every number ties".
- **Fix.** Add signed variants, `usdmm`/`usdbn` (scaled from the declared source unit, never guessed), `x`, and `peer.format`. Whitelist chart number formats.
- **Disposition.** Fixed.

### 9. Tables read as defaults

- **Evidence.** `peer-analysis-*/slide-005.png` and `alco-funding-*/slide-006.png`: the note sits at a fixed position two inches below a three-row table. The "Total" row is styled like any other row. `scripts/deck_builder.py:83` right-aligns every column after the first, including text columns. Default widths are equal, so a 7×5 table wraps its label column and fails the fit check. In 16:9 a two-column table spans 12.1 in (`margin-nim-16x9/slide-005.png`), with label and value eleven inches apart. The peer-analysis slide 5 title promises definitions and the table shows two numbers.
- **Fix.** Place the note under the actual table. Add `total_row`. Align by content. Weight the label column by default. In 16:9, put a narrow table beside its takeaway. Rewrite that example so the evidence matches the title.
- **Disposition.** Fixed.

### 10. Peer slides keep the median out of the picture

- **Evidence.** `peer-analysis-*/slide-003.png` and `slide-004.png`. The titles compare CNB with the peer median; the chart shows only banks, so the comparison has to be read from the side table.
- **Fix.** Add the source-bound peer median as its own bar in the ranked chart, in a third colour. The table, rank and note stay as they are.
- **Disposition.** Fixed.

### 11. Step 5 has dead ends on a locked-down Windows machine

- **Evidence and effect.**
  - `references/corporate-setup.md:9` uses `$PptPython` without defining it. It is defined only in the README, and a new terminal session loses it, so the first command fails.
  - No preflight. Nothing tells the agent to confirm Python, the venv, PowerPoint, LibreOffice, the PowerShell execution policy or language mode before starting.
  - `scripts/render_slides.py:73-75` runs the renderer with `powershell -File`. Under the Windows client default policy (`Restricted`) or `AllSigned`, that fails. With no LibreOffice there is then no way to obtain a passing report, because `references/verification.md:27` says manual exports are not accepted. Activation cannot complete.
  - `scripts/build_examples.py:26` builds whatever it can. With only `CNB_TEMPLATE_4_3` set it builds the three 16:9 decks with no template and reports six passes, which reads as acceptance of a master that was never used.
  - A corporate master is often a `.potx`. The builder fails on it with a python-pptx content-type message and the procedure does not say what to do.
  - The procedure assumes the agent can look at rendered images. Some Copilot configurations cannot.
  - It is unclear whether activation is allowed with a 4:3 master only.
  - `scripts/check_deck.py:555` writes absolute paths into reports. The tracked golden reports and `examples/golden/verification.json` contain the author's home directory.
- **Fix.** A read-only `scripts/preflight.py` that reports readiness and names the usable renderer; a self-contained session block in the procedure, with a check at the end of each section; an explicit renderer decision table; a `--rendered-dir` option that validates a manual PowerPoint export (count, aspect ratio, size, freshness) and labels the result as manual; `--require-template` and `--ratios` on `build_examples.py`; a clear `.potx` message; a no-vision fallback; an explicit 4:3-only activation rule; portable paths in reports.
- **Disposition.** Fixed in code and documentation. None of it could be executed on Windows here.

### 12. SKILL.md is ambiguous in three places

- **Evidence.** `SKILL.md:12-18` numbers the build loop 1–5 and `SKILL.md:36` is headed "Step 5", so "follow Step 5" has two readings. The file carries two paragraphs of Windows setup detail on every invocation while giving no build or check command and no guide to choosing a slide type. It tells the agent to "review all rendered PNGs yourself" with no instruction for an agent that cannot view images. Root `README.md:5` says "three golden decks".
- **Fix.** Name the build loop steps instead of numbering them, add a slide-type chooser and the two commands, move setup detail behind its reference, and add the no-vision rule.
- **Disposition.** Fixed.

### 13. Smaller items

- Cover and divider slides carry a "Source:" footnote (`*/slide-001.png`, `alco-funding-*/slide-005.png`) because `source_note` is required on every type. Made optional for those two types.
- `peer-analysis-4x3/slide-001.png` leaves "median" alone on a second line. Copy fixed.
- The footer and page boxes are 0.2 in for 10 pt text and every paragraph carries trailing space-after. PowerPoint's measured text height feeds `RENDERED_TEXT_OVERFLOW`, and the margin was under two points. Not testable here; boxes enlarged slightly and trailing space removed as a precaution.
- Every deck's document properties read "Last modified by: Steve Canny", the python-pptx author, inherited from the library's default template (`unzip -p examples/golden/margin-nim-4x3.pptx docProps/core.xml`). Cleared.
- **Disposition.** Fixed.

## Coverage of the six review questions

| Question | Findings |
|---|---|
| 1. Visual quality | 3, 4, 5, 9, 10, 13 |
| 2. 4:3 sizing and ratio handling | 5, 9 (16:9 was a re-widened 4:3 grid for prose and narrow tables), 13. 4:3 itself is sized natively and nothing is squeezed. |
| 3. Builder robustness | 1, 2, 4, 6, 8, 9 |
| 4. Checker effectiveness | 7, and the schema rule from 1 |
| 5. Step 5 | 11 |
| 6. SKILL.md | 12 |

## Reviewed and deliberately left alone

- **Title box and fixed subtitle position.** A one-line title leaves a gap above the subtitle. Anchoring to the bottom would make titles jump between slides. The fixed top is the better trade.
- **Bridge values in category labels** rather than floating data labels. It is renderer-independent and source-checked. Kept.
- **Cross-zero bridges fail explicitly.** Bank levels (NIM, NII, balances) do not cross zero; a variance walk that does needs a different construction. The clear failure with "use a native table" is acceptable.
- **No execution-policy bypass flag.** The original decision not to add `-ExecutionPolicy Bypass` stands; the manual-export path covers the blocked case without touching policy.
- **Activation by editing the canonical token file** on the corporate checkout. It makes that working tree dirty by design. It works and is documented more plainly now; an indirection layer was not justified.
- **Decimal lineage, reconciliation rules, tolerance caps, peer median binding, metadata date rules, template hash approval, installer behaviour.** Probed and found correct.
- **Arial and the provisional palette.** Placeholders for the CNB guide; not touched.
- **Source JSON is typed or exported by the user.** The package ties slides to the JSON, not to the ledger behind it. An Excel-to-JSON extractor would close that gap but needs a decision about CNB's source systems; not built.
- **Visual-review heuristics for meaning** (whether a title is supported by its chart). Not automatable; the mandatory human review stays.
