# PowerPoint skill routing

For deck work, first read `.claude/skills/ppt-decks/SKILL.md`; this is the canonical package. Read only compact references needed for the current task. `.github/skills/ppt-decks` is an optional discovery copy made by `.claude/skills/ppt-decks/scripts/install_skill.py`; edit canonical files and refresh it only when used.

Follow outline → source-bound JSON spec → build → default no-render check → at most two targeted repair rounds → one final grid/visual review. Revisions retain old/new source snapshots and use `diff_spec.py` followed by a full build/check and affected-slide final render. No model-written layout code, script/template/package inspection or early rendering during ordinary deck work. Preserve numeric controls, native editability and independent ratio layouts.

For corporate setup, use the compact `references/corporate-setup.md` handoff. The model reads only the privacy-safe inventory and human-supplied sanitized design rules, never original corporate decks, business text, numbers, client names or renders. Originals stay outside this repo; confidential derived config and template outputs stay local, ignored and uncommitted. Keep the pending gate until explicit rules, template binding and human PowerPoint acceptance are complete.

Use a C: virtual environment with Microsoft Store Python, no admin rights, and the package README's per-command pip hosts/binary wheels. Never change security settings to pass a step. Missing final rendering means visual QA is incomplete, not ready.
