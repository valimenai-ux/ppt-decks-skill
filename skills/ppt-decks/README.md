# ppt-decks

**PENDING CNB STYLE GUIDE.** This package builds executive PowerPoint decks from JSON with native editable evidence and checked numeric lineage. Read [SKILL.md](SKILL.md) before using it. Current style values are generic placeholders until [corporate setup](references/corporate-setup.md) is complete.

## Environment

Use Python 3.10+. On Windows with Microsoft Store Python, put the venv on C: and invoke its interpreter directly; no activation, symlinks, Bash, admin rights, or system installation is required. From the repository root in PowerShell:

```powershell
$PptVenv = Join-Path $env:USERPROFILE 'venvs\ppt-decks'
if ([IO.Path]::GetPathRoot($PptVenv) -ne 'C:\') { throw 'Choose a writable venv path on C:.' }
New-Item -ItemType Directory -Path $PptVenv -Force | Out-Null
python -m venv $PptVenv
$PptPython = Join-Path $PptVenv 'Scripts\python.exe'
& $PptPython -m pip install --only-binary=:all: --trusted-host pypi.org --trusted-host files.pythonhosted.org -r skills/ppt-decks/requirements-dev.txt
& $PptPython skills/ppt-decks/scripts/preflight.py
& $PptPython skills/ppt-decks/scripts/install_skill.py
```

`preflight.py` changes nothing. It reports missing pieces and names the renderer this machine can use.

The precreated user-profile directory avoids Microsoft Store Python's LocalAppData write redirection; keep the venv on C:. The trusted hosts are scoped to the pip command for the requested SSL proxy environment. Prefer a corporate-approved mirror/CA when available. `requirements.txt` installs the core builder; `requirements-render.txt` adds PDFium for LibreOffice rendering; `requirements-dev.txt` adds pytest. lxml/Pillow/PDFium need binary wheels despite the Python application. A wheel-unavailable environment needs an approved compatible Python/package build; do not compile or install system software without permission.

LibreOffice must be installed separately if selected. `--renderer powerpoint` uses existing desktop PowerPoint and the bundled PowerShell script, without pywin32; it is the Windows fallback when LibreOffice is unavailable. Where policy blocks that script, `--rendered-dir` accepts a folder of PNGs exported by hand from PowerPoint and records the result as a manual render. Read [verification.md](references/verification.md) for the three paths. No cloud converter is used and no security setting is changed.

## Commands

Examples below assume the repository root. Substitute the C: venv's Python executable on Windows.

```text
python skills/ppt-decks/scripts/deck_builder.py path/to/deck.json --output corporate-local/deck.pptx
python skills/ppt-decks/scripts/deck_builder.py path/to/deck.json --output corporate-local/deck-wide.pptx --ratio 16:9
python skills/ppt-decks/scripts/check_deck.py corporate-local/deck.pptx --spec path/to/deck.json --renderer auto --output-dir corporate-local/check
python skills/ppt-decks/scripts/check_deck.py corporate-local/deck.pptx --spec path/to/deck.json --rendered-dir corporate-local/exported --output-dir corporate-local/check
python skills/ppt-decks/scripts/build_examples.py --renderer auto --output-dir corporate-local/golden
python skills/ppt-decks/scripts/build_examples.py --require-template --ratios 4:3 --renderer powerpoint --output-dir corporate-local/golden
python skills/ppt-decks/scripts/preflight.py
python -m pytest skills/ppt-decks/tests -q
python skills/ppt-decks/scripts/install_skill.py --check
```

`--require-template` is for corporate acceptance: a ratio with no configured master fails instead of being built without one. `--ratios 4:3` limits the run when only the 4:3 master exists.

Specs identify a source JSON path relative to the spec, not the shell's current directory. Use `--tokens path/to/design_tokens.json` to select a local approved configuration. `--template path/to/master.pptx` supplies an actual template, or configure `CNB_TEMPLATE_4_3` / `CNB_TEMPLATE_16_9`. Template size must match the requested ratio; no conversion or scaling occurs. Real builds require its SHA-256 to match `style.approved_template_sha256` for that ratio. Source slides are removed in the output while the master/layout package is retained. The original template is never overwritten.

All output using any template, even with synthetic data, must be outside the repository or under ignored `corporate-local/`; the builder rejects other in-repo destinations. Its manifests, renders and reports belong there too. Tracked golden decks must never acquire corporate master/layout/theme/logo content from environment-configured templates.

The supported contract is in [spec.md](references/spec.md). Chart kinds are line, bar, column, stacked column and a bar-plus-line combo on a hidden secondary scale. Native waterfall output is an editable stacked-column bridge with nonnegative cumulative levels; unsupported cases fail and require a native table or a supported redesign. Display formats cover percent, basis points, signed changes, `$MM`/`$B` scaled from the declared unit, and multiples. The three golden example datasets cover margin/NIM, peers and funding in both ratios. Their data must remain synthetic.

## Discovery and updates

`install_skill.py` makes managed copies in `.claude/skills/ppt-decks` and `.github/skills/ppt-decks`, with no Windows symlink dependency. Edit the canonical `skills/ppt-decks` package and reinstall after changes or `git pull`; `--check` detects drift. Installed-copy edits are protected unless `--force` explicitly discards them. Reload the agent session after install. Root `CLAUDE.md` and `.github/copilot-instructions.md` provide repository routing when automatic discovery is unavailable.

## Acceptance

Both automated checks and review of every rendered slide are required. Do not reduce fonts or relax a failed total tie to obtain a pass. Follow [Step 5](references/corporate-setup.md) before real work. This portable build has not itself verified corporate Windows policy, installed fonts, PowerPoint behavior or the private CNB guide.
