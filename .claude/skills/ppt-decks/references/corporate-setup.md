# Corporate setup — local handoff

**Invariants:** change configuration, template bindings, layout definitions, check rules and synthetic examples only. No model-written layout code, SKILL load growth, extra frontmatter or workflow changes. Originals stay outside the repo; confidential derived config/output stays ignored and local, never committed.

1. **Inventory only.** From the repo root, use the C: venv from [README](../README.md) and replace the local folder:
```powershell
$PptPython = Join-Path $env:USERPROFILE 'venvs\ppt-decks\Scripts\python.exe'
$PptScripts = '.claude/skills/ppt-decks/scripts'
& $PptPython "$PptScripts/inventory_decks.py" 'C:\Approved\Originals' --output corporate-local/inventory.json
```
Read only that compact JSON. The model must never open/extract text from/render original corporate decks, guide or templates, or ingest their business numbers, text or client names. Do not use `extract_style.py` on originals. Structure/frequency does not establish written guide rules.

2. **Human rules.** Obtain sanitized, design-only guide rules with page references: fonts/floors, palette, logo clear space, disclosure handling, charts/tables and prohibitions. No business content. A human may inspect originals locally in PowerPoint. Missing explicit rules or approval evidence keeps **PENDING CNB STYLE GUIDE**.

3. **Local config.** Copy `assets/brand.json` to ignored `corporate-local/brand.json`; resolve `style.unresolved` against safe inventory and human rules. Record decisions locally; portable defaults stay pending. Corporate design rules replace provisional defaults; report conflicts with financial controls instead of weakening them.

4. **Actual template.** Bind the matching external `.pptx` (optional `CNB_TEMPLATE_16_9` for a separately approved wide master):
```powershell
$env:CNB_TEMPLATE_4_3 = 'C:\Approved\Templates\master-4x3.pptx'
& $PptPython "$PptScripts/inventory_decks.py" (Split-Path $env:CNB_TEMPLATE_4_3) --output corporate-local/template-inventory.json
(Get-FileHash $env:CNB_TEMPLATE_4_3 -Algorithm SHA256).Hash.ToLower()
```
Scripts preserve actual masters/layouts/logo locally. Read only the template inventory entry whose `source_sha256` matches that hash; use its master/layout indices in `style.layouts`, never indices from an unrelated original deck. Bind a named recipe directly (fallback: semantic type, then default); ratio-specific mappings are supported. Never recreate or stretch a master; a human converts `.potx` to `.pptx` if needed. Four-by-three-only approval is valid; leave wide approval unset.

5. **Layouts/checks.** Record sanitized layout guidance in local `layouts.md` and matching `ratios[ratio].layouts` components/slot overrides/limits in local brand config. A spec's `layout` selects a recipe while retaining semantic `type`. Use `check_rules.banned_phrases`, `max_text_chars` and `required_footer_words` where applicable; preserve numeric/native-object controls. Use `style.inherited_footer` only for static master text, never footer placeholders. Keep confidential design rules out of tracked docs.

6. **Synthetic proof.** Create dummy `example.spec.json`/data for a real deck type identified by the human (e.g. ALCO or peer review); invent values/text. Build with local config and the actual master, then check:
```powershell
& $PptPython "$PptScripts/build_deck.py" corporate-local/example.spec.json --output corporate-local/example.pptx --ratio 4:3 --brand corporate-local/brand.json
& $PptPython "$PptScripts/check_deck.py" corporate-local/example.pptx --spec corporate-local/example.spec.json --brand corporate-local/brand.json
```
Fix only flagged spec fields, at most two repair rounds; stop/report unresolved findings. After checks pass, render once and review the synthetic output:
```powershell
& $PptPython "$PptScripts/render_grid.py" corporate-local/example.pptx --output corporate-local/grid.png --max-px 1600
```

7. **Human comparison.** A human compares output with an original of the same deck type in desktop PowerPoint: hierarchy, fonts, logo/disclosures, editability and no repair prompt. AI may review only the synthetic output grid. Record reviewer/date/results locally. Missing rendering or human acceptance leaves QA incomplete; do not claim ready.

8. **Local activation.** Only after checks, visual QA and human comparison pass, set local `style.status` to `APPROVED`, clear resolved `style.unresolved`, and record `approved_by`, guide hash and accepted `approved_template_sha256` by ratio. A human/local hash command supplies hashes without exposing contents. Unavailable ratios remain unapproved. Keep the portable package pending; use the local brand on every build/check.

Stop/report missing rules, template or acceptance. No security-policy bypass, global TLS changes or public converters. Inspect staged paths before transfer; ignored files can still be force-added.
