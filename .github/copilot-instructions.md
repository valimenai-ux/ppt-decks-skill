# PowerPoint skill routing

For deck work, first read `skills/ppt-decks/SKILL.md`, then the reference files it selects. The canonical package lives there; `.github/skills/ppt-decks` is a generated discovery copy. Edit canonical files and refresh copies with `python skills/ppt-decks/scripts/install_skill.py`.

Default to 4:3, use native charts/tables, and bind every numeric observation to source data. Treat checker failures as build failures. Never shrink fonts or stretch a deck to another ratio.

On the corporate Windows machine, execute the explicit Step 5 procedure in `skills/ppt-decks/references/corporate-setup.md` before real work. Until it passes, retain `PENDING CNB STYLE GUIDE`. Read the actual CNB guide and master locally; approved corporate rules override generic defaults. Real builds require the accepted template hash for the selected ratio. Never copy corporate originals into a repo that leaves the corporate machine. Any template-derived output, including synthetic example decks, belongs outside the repo or under ignored `corporate-local/`, never tracked golden output.

Use a virtual environment on C:, invoke its Python executable directly, and use only the documented per-command trusted hosts when pip runs behind the corporate SSL proxy. No administrator access is assumed. Do not upload bank files to public rendering services.

Run `skills/ppt-decks/scripts/preflight.py` before the first build on a machine and use the renderer it names. Never change the PowerShell execution policy or any other security setting to make a step pass; when automation is blocked, use the manual PowerPoint export with `--rendered-dir`. If you cannot open images in this session, say so and hand the rendered slides to the user for review instead of reporting them as inspected.
