# Step 5: corporate-machine activation

**PENDING CNB STYLE GUIDE** remains the release gate until this entire procedure passes. These are instructions for Copilot to execute using corporate-approved local tooling. Do not upload the guide, master, extracted text or internal data to an unapproved service. Keep source `.pptx` files outside this repo. `corporate-local/` is ignored for local reports/output, not a reason to put originals in a portable checkout. Any output that uses a template, including synthetic examples, must be outside this repository or under `corporate-local/`; the builder enforces that rule because PPTX outputs embed the template assets. Keep companion manifests, PNGs and reports in the same protected location.

## 1. Read the original evidence

Find the user-provided local CNB style-guide `.pptx` and available master/template `.pptx`. If their paths are missing, request the paths. Read the guide's slide text, notes and rendered pages; inspect the actual template's masters and layouts in PowerPoint. An XML inventory alone cannot tell which sample is recommended, prohibited or exceptional.

From the repository root, with `$PptPython` pointing to the C: venv, use:

```powershell
$GuidePath = 'C:\path-outside-repo\CNB-style-guide.pptx'
$Master43 = 'C:\path-outside-repo\CNB-master-4x3.pptx'
$Master169 = 'C:\path-outside-repo\CNB-master-16x9.pptx'
& $PptPython skills/ppt-decks/scripts/extract_style.py $GuidePath --output corporate-local/guide-inventory.json
& $PptPython skills/ppt-decks/scripts/extract_style.py $Master43 --output corporate-local/master-4x3-inventory.json
& $PptPython skills/ppt-decks/scripts/render_slides.py $GuidePath --output-dir corporate-local/guide-rendered --renderer powerpoint
```

Use the real local paths. The extractor inventories explicit theme fonts/colors, master/layout names, shape positions, placeholder types, image relationships, text/disclosures, chart settings and table styling. Inherited/conditional formatting requires visual interpretation. It does not extract approved logo artwork into the repository, infer rules from frequency, or approve anything.

## 2. Resolve every placeholder

Create `corporate-local/style-decisions.md` mapping each rule to guide slide/page and template layout. Read and resolve all entries in `style.unresolved`. Replace applicable fields in `tokens/design_tokens.json` and affected reference instructions:

| Area | Required local decision |
|---|---|
| Fonts/type | Approved families, weights, sizes/floors, licensed availability and substitution behavior |
| Palette | Theme/RGB colors, allowed accents, backgrounds and accessible contrast |
| Layouts | Actual layout names per slide type; independent geometry for both aspect ratios |
| Logo/footer | Inherited assets, fixed placement, protected clear space and page numbering |
| Disclosures | Exact classification/disclaimer text, required contexts and placement |
| Charts/tables | Series treatment, axes, labels, number formats, header/row rules and exceptions |
| Explicit rules | Anything the guide adds, prohibits or prioritizes |

Every value currently under palette, font, chart, table, spacing, ratio type/slots, and style branding fields is provisional. The user-mandated dimensions, native-object requirement and numeric controls are requirements, not invented CNB values. Corporate rules override generic defaults; where the guide is silent, retain the useful default and record that fact explicitly. If an explicit corporate rule contradicts a user non-negotiable, state the conflict for resolution rather than silently choosing one.

Set `style.layouts.default` and any slide-type overrides to actual master layout names. By default, leave `style.inherited_footer` false and populate explicit `style.classification` / `style.disclaimer` tokens with the required text and approved footer position. Set `style.inherited_footer` true only when the required text is fixed, non-placeholder master artwork and remains visible on the generated slides. PowerPoint date/footer/page placeholders are not automatically cloned by python-pptx; a placeholder is not evidence of an inherited footer. The builder rejects reliance on footer placeholders when required explicit text is missing. Do not duplicate or omit required text. Logo placement metadata documents the approved location; the logo itself comes from the master. Update the reference docs' provisional geometry/style claims to match the accepted tokens.

## 3. Bind actual templates

```powershell
$env:CNB_TEMPLATE_4_3 = $Master43
$env:CNB_TEMPLATE_16_9 = $Master169
```

These environment variables are session-local. A corporate-only PowerShell profile or local launch script may supply them for later sessions. Do not write corporate paths or files into portable configuration. The builder opens the configured PPTX and preserves its masters/layouts while replacing source slides. It rejects wrong dimensions instead of resizing the template. Real-data builds also compare the actual file hash with `style.approved_template_sha256` for the selected ratio; a different same-size template is not silently accepted. Record accepted hashes during activation below.

If no master is available, keep the gate pending and record that the required corporate template is missing. An unapproved recreation is not equivalent. If only the 4:3 master exists, do not stretch it for 16:9 or claim the six-deck acceptance run passed; obtain an approved wide master or resolve the blocked optional ratio with the user.

## 4. Verify before activation

Keep the token status pending during synthetic validation. Rebuild the three examples in both ratios with the approved tokens/templates, keeping corporate-derived outputs local. Always provide the local output directory; do not use the tracked golden destination while template environment variables are configured:

```powershell
& $PptPython -m pytest skills/ppt-decks/tests -q
& $PptPython skills/ppt-decks/scripts/build_examples.py --renderer powerpoint --output-dir corporate-local/golden --tokens skills/ppt-decks/tokens/design_tokens.json
```

Run `check_deck.py` on each resulting deck if changing any output manually; its original spec and approved tokens must be supplied. Fix failures and rebuild until all six reports pass. Inspect every rendered PNG and open the actual PPTX files in desktop PowerPoint. Confirm native charts remain editable, tables are cells, source totals tie, fonts are installed, labels fit, masters/logos/footers match the guide, and both ratios are composed correctly. Record exact commands, renderer, result and inspection date in `corporate-local/activation.md`.

If a required renderer or corporate rule is unavailable, retain the pending marker and state the specific blocker. Manual PNG export can help diagnose an automation restriction but does not satisfy the automated checker.

## 5. Activate and refresh

After all acceptance evidence exists, update the local approved tokens:

- `style.status`: `APPROVED`.
- `style.unresolved`: `[]`, only after each listed topic is resolved and documented.
- `style.approved_by`: identity/role of the reviewer or corporate approval reference established during this setup; do not invent an approval.
- `style.guide_sha256`: lowercase SHA-256 from the actual guide file (`(Get-FileHash -Algorithm SHA256 $GuidePath).Hash.ToLowerInvariant()`).
- `style.approved_template_sha256`: replace both provisional null entries with the accepted originals' lowercase SHA-256 values: `"4:3"` from `(Get-FileHash -Algorithm SHA256 $Master43).Hash.ToLowerInvariant()` and `"16:9"` from the corresponding `$Master169` command. Preserve this mapping in the approved token file. Replacing a template later requires local reacceptance and a new recorded hash.
- `style.classification` and `style.disclaimer`: real required wording; no synthetic placeholder wording for real decks.
- `style.placeholder_notice`: a statement identifying the local approved guide/version and any documented silent-guide defaults.

Replace the **status** marker at the top of `SKILL.md`, root README and package README with an approved status and the local activation-record location. Preserve instructions explaining the pending gate for future ports. Refresh discovery copies and confirm parity:

```powershell
& $PptPython skills/ppt-decks/scripts/install_skill.py
& $PptPython skills/ppt-decks/scripts/install_skill.py --check
```

Restart/reload the agent session. Before producing real output, confirm the template environment variables point to the accepted originals, their hashes match the ratio-specific approval mapping, and the approved token file is selected. Real source JSON must say `synthetic: false`; do not relabel real data as synthetic to bypass the gate.

Never copy or commit the guide/template originals. Inspect `git status` and staged paths before any transfer; ignored files can still be force-added. Keep corporate-derived rules and outputs on the corporate machine unless their export is explicitly permitted. A portable Mac checkout should remain pending until it has its own authorized local activation evidence.
