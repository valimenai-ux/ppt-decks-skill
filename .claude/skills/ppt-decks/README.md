# ppt-decks

A source-bound JSON engine for editable banking PowerPoint decks. The maintained package is `.claude/skills/ppt-decks/`; start ordinary work with [SKILL.md](SKILL.md) only. **PENDING CNB STYLE GUIDE:** shipped design values and neutral templates are synthetic/provisional. Real corporate work requires [local corporate setup](references/corporate-setup.md).

## Install once

Python 3.10+ is required. From the repository root on Windows with Microsoft Store Python, use a writable C: virtual environment and its interpreter directly; no activation, symlink or administrator access is needed:

```powershell
$PptVenv = Join-Path $env:USERPROFILE 'venvs\ppt-decks'
if ([IO.Path]::GetPathRoot($PptVenv) -ne 'C:\') { throw 'Choose a writable virtual environment on C:.' }
New-Item -ItemType Directory -Path $PptVenv -Force | Out-Null
python -m venv $PptVenv
$PptPython = Join-Path $PptVenv 'Scripts\python.exe'
& $PptPython -m pip install --only-binary=:all: --trusted-host pypi.org --trusted-host files.pythonhosted.org -r .claude/skills/ppt-decks/requirements.txt
& $PptPython .claude/skills/ppt-decks/scripts/preflight.py
```

Use `py -3` if that is the available Python launcher. Core `python-pptx` dependencies include lxml and Pillow; require binary wheels. If wheels are unavailable, report the package/Python mismatch rather than install a compiler. Trusted hosts apply only to the documented corporate SSL-proxy pip command; use an approved corporate mirror/CA when supplied. No global TLS or security-policy changes.

For the final contact-sheet render, install optional `requirements-render.txt` with the same pip flags and use an existing LibreOffice installation. `pypdfium2` is optional for rendering, not a core build/check dependency. Missing LibreOffice/render packages must produce a clear incomplete-QA result; never report the deck ready. Do not run renders during drafting or structural repair.

On macOS/Linux, a project venv and `python -m pip install -r .claude/skills/ppt-decks/requirements.txt` suffice for core work. Use that venv's interpreter for commands.

## Run

From the repo root (substitute `$PptPython` on Windows):

```text
python .claude/skills/ppt-decks/scripts/build_deck.py corporate-local/deck.spec.json --output corporate-local/deck.pptx --ratio 4:3
python .claude/skills/ppt-decks/scripts/check_deck.py corporate-local/deck.pptx --spec corporate-local/deck.spec.json
python .claude/skills/ppt-decks/scripts/render_grid.py corporate-local/deck.pptx --output corporate-local/grid.png --max-px 1600
```

The checker defaults to structural/numeric validation without rendering. Correct only flagged spec fields, for at most two repair rounds, then stop/report unresolved findings. Once checks pass, render one grid and review it. Corporate output also needs human PowerPoint acceptance; lint is not distribution approval.

Specs locate their source JSON relative to themselves. `assets/brand.json` is the sole shipped design configuration; add `--brand corporate-local/brand.json` to build/check for local approved rules. `assets/neutral-template-4x3.pptx` and `assets/neutral-template-16x9.pptx` are synthetic assets, not corporate masters. Real builds require the actual ratio-matching template and approved hash. Corporate-template outputs embed its assets, even when source data is synthetic; keep these outputs, renders, manifests and local config outside the repo or under ignored `corporate-local/` and never commit them.

For revisions, retain old/new spec and source snapshots and run `scripts/diff_spec.py old.spec.json new.spec.json --old-data old.data.json --new-data new.data.json`. Build/check the full deck without rendering, then pass the affected one-based slide list to `render_grid.py --slides 1,3` for final QA. Changes to source data or dependencies can affect slides without a spec-text change. Configuration/template changes require all slides; missing historical data returns a conservative full-slide selection. Keep prior review evidence for unchanged slides. See [spec schema](references/spec-schema.md) for the compact contract.

## Optional Copilot discovery

Claude discovers this canonical folder directly. Copilot can use `.claude/skills` where supported; avoid duplicate discovery unless your client needs a `.github/skills` copy. If needed, create its managed copy with `python .claude/skills/ppt-decks/scripts/install_skill.py`; verify with `--check`. Edit the canonical `.claude` package, then refresh the optional copy. The installer protects local copy edits; do not use `--force` without first preserving useful work. Root `CLAUDE.md` and `.github/copilot-instructions.md` route explicit use. Reload discovery when needed.

## Maintenance

Ordinary deck runs do not read implementation, templates or installed packages and do not generate layout code. Maintainers may inspect these when changing the engine itself. Run relevant existing tests after code changes using the development requirements; do not require a full test suite for every deck.

This optimization reduces instruction context and unnecessary rendering. The previous engine already generated **zero lines of model-written layout code** in the measured workflow; do not claim a reduction from a nonzero code baseline. Historical research and acceptance artifacts are archives, not prerequisites for routine work.
