# Step 5: corporate-machine activation

**PENDING CNB STYLE GUIDE** remains the release gate until this entire procedure passes. These are instructions for Copilot to execute using corporate-approved local tooling. Do not upload the guide, master, extracted text or internal data to an unapproved service. Keep source `.pptx` files outside this repo. `corporate-local/` is ignored for local reports/output, not a reason to put originals in a portable checkout. Any output that uses a template, including synthetic examples, must be outside this repository or under `corporate-local/`; the builder enforces that rule because PPTX outputs embed the template assets. Keep companion manifests, PNGs and reports in the same protected location.

Work through the sections in order. Each one ends with a condition you can check. If a condition fails, stop, keep the pending gate, and report the exact message; do not improvise around it. Never change a security setting (execution policy, TLS verification, antivirus exclusions) to make a step pass.

## 0. Session block and preflight

PowerShell variables do not survive a new terminal. **Paste this block at the start of every terminal session** used for this procedure, from the repository root. Replace the three paths with the real local paths the user gives you; ask the user for them if they were not supplied.

```powershell
$PptVenv   = Join-Path $env:USERPROFILE 'venvs\ppt-decks'
$PptPython = Join-Path $PptVenv 'Scripts\python.exe'
$GuidePath = 'C:\path-outside-repo\CNB-style-guide.pptx'
$Master43  = 'C:\path-outside-repo\CNB-master-4x3.pptx'
$Master169 = 'C:\path-outside-repo\CNB-master-16x9.pptx'   # leave as is if there is no 16:9 master
if (-not (Test-Path 'skills\ppt-decks\SKILL.md')) { throw 'Run this from the repository root.' }
if ([IO.Path]::GetPathRoot($PptVenv) -ne 'C:\') { throw 'The virtual environment must be on C:.' }
```

Create the environment once. Skip this block if `Test-Path $PptPython` is already true.

```powershell
python --version
New-Item -ItemType Directory -Path $PptVenv -Force | Out-Null
python -m venv $PptVenv
& $PptPython -m pip install --only-binary=:all: --trusted-host pypi.org --trusted-host files.pythonhosted.org -r skills/ppt-decks/requirements-dev.txt
```

| If you see | Do this |
|---|---|
| `python` opens the Microsoft Store or prints "Python was not found" | Python is not installed. Ask the user to install Python 3.10 or later from the Microsoft Store (no administrator rights needed), then start again. Try `py -3 --version` first; if that works, use `py -3 -m venv $PptVenv`. |
| pip reports an SSL certificate error | Confirm both `--trusted-host` flags are on the command exactly as written. Do not add other hosts or disable verification globally. |
| pip cannot connect, or a proxy asks for credentials | Ask the user for the corporate package index or proxy setting, then add `--index-url <corporate index>` or set `$env:HTTPS_PROXY` for this session. Do not guess a URL. |
| pip says no matching distribution or tries to build from source | A binary wheel is missing for this Python version. Report the package and Python version; do not install a compiler. |

Then run the preflight. It is read-only.

```powershell
& $PptPython skills/ppt-decks/scripts/preflight.py
& $PptPython -m pytest skills/ppt-decks/tests -q
& $PptPython skills/ppt-decks/scripts/install_skill.py
& $PptPython skills/ppt-decks/scripts/install_skill.py --check
```

**Check:** preflight ends with `Blocking findings: none`, the tests pass, and both discovery copies report `OK`. Write down the line that starts `Renderer plan:`. It is `powerpoint`, `libreoffice` or `manual`, and it decides how you render in sections 1 and 4. [verification.md](verification.md) explains each. Template warnings are expected until section 3.

## 1. Read the original evidence

Read the guide's slide text, notes and rendered pages; inspect the actual template's masters and layouts in PowerPoint. An XML inventory alone cannot tell which sample is recommended, prohibited or exceptional.

```powershell
& $PptPython skills/ppt-decks/scripts/extract_style.py $GuidePath --output corporate-local/guide-inventory.json
& $PptPython skills/ppt-decks/scripts/extract_style.py $Master43 --output corporate-local/master-4x3-inventory.json
```

Render the guide according to the plan from section 0:

```powershell
# plan powerpoint or libreoffice (use the matching word)
& $PptPython skills/ppt-decks/scripts/render_slides.py $GuidePath --output-dir corporate-local/guide-rendered --renderer powerpoint
```

With plan `manual`, ask the user to open the guide in PowerPoint and export all slides as PNG into `corporate-local/guide-rendered` (File > Export > Change File Type > PNG > All Slides).

The extractor inventories explicit theme fonts/colors, master/layout names, shape positions, placeholder types, image relationships, text/disclosures, chart settings and table styling. Inherited/conditional formatting requires visual interpretation. It does not extract approved logo artwork into the repository, infer rules from frequency, or approve anything.

**If you cannot open images in this session,** do not infer visual rules from XML. Read the inventory's `all_text` for the guide's written rules, then ask the user to confirm each item below against the rendered guide, and record their answers verbatim in `corporate-local/style-decisions.md`:

1. Title and body typefaces, and the smallest permitted size for body text, tables and footnotes.
2. The primary, secondary and accent colours, and which colour marks the focal series in a chart.
3. Which master layout each slide type should use (cover, content, section divider, appendix).
4. Where the logo sits and what clear space it needs.
5. The exact classification and disclaimer wording, and whether it is fixed artwork on the master or text the deck must add.
6. Any chart or table rule the guide states (gridlines, legends, number formats, header treatment).
7. Anything the guide explicitly prohibits.

**Check:** both inventories exist under `corporate-local/`, the guide has been rendered or exported, and every rule you intend to apply is traceable to a guide page or to a recorded user answer.

## 2. Resolve every placeholder

Create `corporate-local/style-decisions.md` mapping each rule to guide slide/page and template layout. Read and resolve all entries in `style.unresolved`. Replace applicable fields in `skills/ppt-decks/tokens/design_tokens.json` and affected reference instructions:

| Area | Required local decision |
|---|---|
| Fonts/type | Approved families, weights, sizes/floors, licensed availability and substitution behavior |
| Palette | Theme/RGB colors, allowed accents, backgrounds and accessible contrast |
| Layouts | Actual layout names per slide type; independent geometry for both aspect ratios |
| Logo/footer | Inherited assets, fixed placement, protected clear space and page numbering |
| Disclosures | Exact classification/disclaimer text, required contexts and placement |
| Charts/tables | Series treatment, axes, labels, number formats, header/row rules and exceptions |
| Explicit rules | Anything the guide adds, prohibits or prioritizes |

Every value currently under palette, font, chart, table, spacing, ratio type/slots/layout, and style branding fields is provisional. The user-mandated dimensions, native-object requirement and numeric controls are requirements, not invented CNB values. Corporate rules override generic defaults; where the guide is silent, retain the useful default and record that fact explicitly. If an explicit corporate rule contradicts a user non-negotiable, state the conflict for resolution rather than silently choosing one.

You are editing a tracked file on purpose: on the corporate machine this checkout becomes the activated copy, and its working tree will show changes. That is expected. Do the work on a local branch that is never pushed (`git switch -c corp-activation`), and never commit or transfer it off the machine. The unit tests use their own frozen tokens, so they keep passing while you edit.

The checker enforces the tokens literally. Every colour on a generated object must be a value in `palette`, and every typeface must be `font.family` or `font.fallback`. After changing them, a build that uses a colour outside the palette fails with `OFF_PALETTE_COLOR`; that is the control working.

Set `style.layouts.default` and any slide-type overrides to actual master layout names. By default, leave `style.inherited_footer` false and populate explicit `style.classification` / `style.disclaimer` tokens with the required text and approved footer position. Set `style.inherited_footer` true only when the required text is fixed, non-placeholder master artwork and remains visible on the generated slides. PowerPoint date/footer/page placeholders are not automatically cloned by python-pptx; a placeholder is not evidence of an inherited footer. The builder rejects reliance on footer placeholders when required explicit text is missing. Do not duplicate or omit required text. Logo placement metadata documents the approved location; the logo itself comes from the master. Update the reference docs' provisional geometry/style claims to match the accepted tokens.

**Check:** `corporate-local/style-decisions.md` has an entry for each item in `style.unresolved`, and the token file still parses (`& $PptPython skills/ppt-decks/scripts/preflight.py` shows no token error).

## 3. Bind actual templates

```powershell
$env:CNB_TEMPLATE_4_3 = $Master43
$env:CNB_TEMPLATE_16_9 = $Master169     # omit this line if there is no approved 16:9 master
& $PptPython skills/ppt-decks/scripts/preflight.py
```

These environment variables are session-local. A corporate-only PowerShell profile or local launch script may supply them for later sessions. Do not write corporate paths or files into portable configuration. The builder opens the configured PPTX and preserves its masters/layouts while replacing source slides. It rejects wrong dimensions instead of resizing the template. Real-data builds also compare the actual file hash with `style.approved_template_sha256` for the selected ratio; a different same-size template is not silently accepted. Record accepted hashes during activation below.

| Preflight says | Meaning and action |
|---|---|
| `template 4:3: size matches … not yet recorded as approved` | Correct at this stage. The hash is recorded in section 5. |
| `… is not a .pptx presentation` | The master is a `.potx` or other format. Ask the user to open it in PowerPoint and use File > Save As > PowerPoint Presentation (.pptx), outside this repository. Point the variable at that file. The approved hash is the hash of the `.pptx`. |
| `slide size … does not match` | The file was built at another ratio. Do not resize it. Obtain the right master. |
| `Template layout must resolve uniquely` (from a build) | `style.layouts` names a layout that the master does not have, or has twice. Use a name from the master inventory. |

**4:3 only is a valid activation.** 4:3 is the CNB standard. If no approved 16:9 master exists, leave `CNB_TEMPLATE_16_9` unset and leave `approved_template_sha256["16:9"]` as `null`. Real 16:9 builds then stay blocked by the hash gate until a wide master is approved; synthetic 16:9 decks still build without a template. Never stretch the 4:3 master, and say plainly in the activation record that 16:9 is not activated.

If no master is available at all, keep the gate pending and record that the required corporate template is missing. An unapproved recreation is not equivalent.

**Check:** preflight shows `OK` for every ratio you intend to activate and `Blocking findings: none`.

## 4. Verify before activation

Keep the token status pending during synthetic validation. Rebuild the examples with the approved tokens and templates, keeping corporate-derived outputs local. Always provide the local output directory. `--require-template` makes a ratio fail if its template variable is missing, so a deck built without the master can never be counted as accepted.

Both ratios, automated renderer (use the word from your renderer plan):

```powershell
& $PptPython -m pytest skills/ppt-decks/tests -q
& $PptPython skills/ppt-decks/scripts/build_examples.py --require-template --renderer powerpoint --output-dir corporate-local/golden --tokens skills/ppt-decks/tokens/design_tokens.json
```

4:3 only: add `--ratios 4:3` to the second command.

Plan `manual` (no automated renderer permitted):

```powershell
& $PptPython skills/ppt-decks/scripts/build_examples.py --require-template --output-dir corporate-local/golden --rendered-root corporate-local/exported --tokens skills/ppt-decks/tokens/design_tokens.json
```

The first run builds the decks and lists the folder each one needs. Ask the user to open each deck in PowerPoint and export all slides as PNG into `corporate-local/exported/<deck name>/`. Run the same command again; it checks the exports without rebuilding. Results read `PASSED_MANUAL_RENDER`.

Run `check_deck.py` on each resulting deck if changing any output manually; its original spec and approved tokens must be supplied. Fix failures and rebuild until every report passes. Inspect every rendered PNG, or hand that review to the user if you cannot open images, and open the actual PPTX files in desktop PowerPoint. Confirm:

1. Each deck opens with **no repair prompt**.
2. Right-clicking a chart offers Edit Data and the workbook shows the plotted values.
3. Tables are editable cells, not pictures.
4. Fonts are the approved, installed fonts (Home > Replace > Replace Fonts lists no substitutes).
5. Labels fit and nothing overlaps; signed charts show negative bars below the axis.
6. Masters, logos and footers match the guide, and both ratios are composed correctly.

Record exact commands, renderer, results and inspection date in `corporate-local/activation.md`, including who performed the visual review.

If a required renderer or corporate rule is unavailable, retain the pending marker and state the specific blocker.

**Check:** every deck you built reports `PASSED` or `PASSED_MANUAL_RENDER`, and the six confirmations above are recorded.

## 5. Activate and refresh

After all acceptance evidence exists, update the local approved tokens:

- `style.status`: `APPROVED`.
- `style.unresolved`: `[]`, only after each listed topic is resolved and documented.
- `style.approved_by`: identity/role of the reviewer or corporate approval reference established during this setup; do not invent an approval.
- `style.guide_sha256`: lowercase SHA-256 from the actual guide file (`(Get-FileHash -Algorithm SHA256 $GuidePath).Hash.ToLowerInvariant()`).
- `style.approved_template_sha256`: replace the provisional null entry for each activated ratio with the accepted original's lowercase SHA-256: `"4:3"` from `(Get-FileHash -Algorithm SHA256 $Master43).Hash.ToLowerInvariant()` and `"16:9"` from the corresponding `$Master169` command. Leave `"16:9"` null if it was not activated. Preflight prints the same hashes. Replacing a template later requires local reacceptance and a new recorded hash.
- `style.classification` and `style.disclaimer`: real required wording; no synthetic placeholder wording for real decks.
- `style.placeholder_notice`: a statement identifying the local approved guide/version and any documented silent-guide defaults.

Replace the **status** marker at the top of `SKILL.md`, root README and package README with an approved status and the local activation-record location. Preserve instructions explaining the pending gate for future ports. Refresh discovery copies and confirm parity:

```powershell
& $PptPython skills/ppt-decks/scripts/install_skill.py
& $PptPython skills/ppt-decks/scripts/install_skill.py --check
& $PptPython skills/ppt-decks/scripts/preflight.py
```

**Check:** preflight shows `style gate: APPROVED; 0 unresolved topics` and each activated template `matches the approved hash`.

Restart/reload the agent session. Before producing real output, confirm the template environment variables point to the accepted originals, their hashes match the ratio-specific approval mapping, and the approved token file is selected. Real source JSON must say `synthetic: false`; do not relabel real data as synthetic to bypass the gate.

Never copy or commit the guide/template originals. Inspect `git status` and staged paths before any transfer; ignored files can still be force-added. Keep corporate-derived rules and outputs on the corporate machine unless their export is explicitly permitted. A portable Mac checkout should remain pending until it has its own authorized local activation evidence.
