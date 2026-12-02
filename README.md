# PowerPoint deck skill

**PENDING CNB STYLE GUIDE.** A git-portable skill package for executive banking decks in Claude Code and GitHub Copilot. The canonical implementation is [skills/ppt-decks](skills/ppt-decks/README.md). It uses native editable charts/tables, source-bound numbers, independent reconciliation checks and separate 4:3 and 16:9 layouts. The default is 4:3, 10 × 7.5 inches.

Start with [SKILL.md](skills/ppt-decks/SKILL.md), [research sources](skills/ppt-decks/references/SOURCES.md), and [PLAN.md](PLAN.md). [REVIEW.md](REVIEW.md) records the independent review and what changed because of it. The six golden decks (three topics, two ratios) use synthetic bank data only. Current colors, fonts, placements and corporate disclosures are provisional, not CNB standards.

Browse the [six golden decks](skills/ppt-decks/examples/README.md) and [verification record](VERIFICATION.md). A companion `ppt-decks-skill.bundle` contains this git repository for offline transfer. On Windows, copy the bundle to an approved location, then run `git clone C:\Transfer\ppt-decks-skill.bundle ppt-decks-skill` and open that checkout. The bundle contains only this pending, synthetic package.

## Install and run

Clone or transfer this repository with git, then open its root in Claude Code or VS Code with Copilot. Do not transfer corporate originals back to this portable repository. No symlink or administrator access is needed.

On the corporate Windows machine with Microsoft Store Python, run in PowerShell from the repository root:

```powershell
python --version
$PptVenv = Join-Path $env:USERPROFILE 'venvs\ppt-decks'
if ([IO.Path]::GetPathRoot($PptVenv) -ne 'C:\') { throw 'Choose a user-writable virtual-environment path on C:.' }
New-Item -ItemType Directory -Path $PptVenv -Force | Out-Null
python -m venv $PptVenv
$PptPython = Join-Path $PptVenv 'Scripts\python.exe'
& $PptPython -m pip install --only-binary=:all: --trusted-host pypi.org --trusted-host files.pythonhosted.org -r skills/ppt-decks/requirements-dev.txt
& $PptPython skills/ppt-decks/scripts/preflight.py
& $PptPython skills/ppt-decks/scripts/install_skill.py
& $PptPython skills/ppt-decks/scripts/install_skill.py --check
& $PptPython -m pytest skills/ppt-decks/tests -q
& $PptPython skills/ppt-decks/scripts/build_examples.py --renderer powerpoint --output-dir corporate-local/golden
```

`preflight.py` is read-only. It confirms Python, the venv drive, the packages and the configured templates, and prints a renderer plan: `powerpoint`, `libreoffice` or `manual`. Use that word for `--renderer`. With plan `manual`, replace `--renderer powerpoint` with `--rendered-root corporate-local/exported` and follow the manual export steps in [verification.md](skills/ppt-decks/references/verification.md). `$PptPython` and the other variables are lost when the terminal closes; define them again in each new session.

Use Python 3.10 or later. The precreated user-profile directory avoids Microsoft Store Python's LocalAppData write redirection; verify the selected path is on C:. Activation is unnecessary because commands call the virtual environment's interpreter directly. The requested trusted hosts apply only to these pip commands; use the corporation's approved mirror/CA configuration when supplied. Do not disable TLS verification globally or add arbitrary trusted hosts. Installing the core `requirements.txt` avoids the optional PDFium renderer dependency; `requirements-dev.txt` also installs render/test dependencies. The code is Python, but lxml, Pillow and optional PDFium require platform wheels; no compilation or admin rights are assumed.

On macOS/Linux, create a local venv, install `requirements-dev.txt`, then use the same Python commands with `--renderer libreoffice`. LibreOffice must already be available; set `SOFFICE_PATH` when needed. On Windows the fallback for unavailable LibreOffice is installed desktop PowerPoint via PowerShell COM. If the PowerShell execution policy or COM is blocked, do not change the policy: export the slides from PowerPoint by hand and pass the folder to the checker with `--rendered-dir`. The result is recorded as a manual render. If no path works, verification stays incomplete; see [verification.md](skills/ppt-decks/references/verification.md).

The installer copies the canonical package to `.claude/skills/ppt-decks` and `.github/skills/ppt-decks`. It excludes golden outputs/caches, detects drift, refuses to overwrite unmarked folders, and protects edits made to managed copies. Run it after `git pull` or a canonical edit. Move useful changes from a discovery copy into the canonical package before reinstalling; `--force` explicitly discards local edits to that managed copy. Reload the agent session and invoke `/ppt-decks`, or explicitly ask it to read the canonical `SKILL.md`. Do not depend on a VS Code setting for custom skill locations or on unsupported behavior in an older corporate Copilot deployment.

## Corporate activation

Before any real deck, follow [Step 5](skills/ppt-decks/references/corporate-setup.md). Copilot reads the actual local CNB guide/master, replaces provisional tokens and reference rules, configures ratio-matching template paths and approved template hashes, rebuilds the examples with `--require-template`, runs tests/checks, examines the output in PowerPoint, and only then removes the pending gate. Activating the 4:3 master alone is valid; real 16:9 builds stay blocked until a wide master is approved. Keep originals outside this repository and extracted evidence outside it or in ignored `corporate-local/`. Never commit them or use public conversion services.

Any build using a template must write outside this repository or under ignored `corporate-local/`, including synthetic examples built with that template. The builder enforces this location rule. Keep their manifests, renders and reports there too: output PPTX files embed the template's masters, layouts, theme and artwork. Do not rebuild tracked `examples/golden` with corporate templates.

The builder blocks real data while the style gate is pending. Passing synthetic examples proves the software workflow; it does not establish corporate branding approval or substitute for the corporate-machine acceptance run.
