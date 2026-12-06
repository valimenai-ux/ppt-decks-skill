# PowerPoint deck skill

A portable Claude Code / GitHub Copilot skill for executive banking decks, using a short JSON spec, source-bound numbers and native editable charts/tables. The canonical package is [`.claude/skills/ppt-decks`](.claude/skills/ppt-decks/README.md). Default output is 4:3 (10 × 7.5 in); 16:9 has a separate layout.

**PENDING CNB STYLE GUIDE.** Shipped brand rules, templates and examples are provisional/synthetic. Real corporate work requires the compact [corporate handoff](.claude/skills/ppt-decks/references/corporate-setup.md), safe local inventory, human-supplied sanitized design rules and human PowerPoint acceptance. AI must not open or render corporate originals. Originals remain outside this repository; confidential derived configuration and output remain local, ignored and uncommitted.

Start with [SKILL.md](.claude/skills/ppt-decks/SKILL.md) only. The ordinary loop is outline → short spec with source references → build → structural/numeric check → at most two targeted repair rounds → one final contact-sheet render and visual QA. Revisions use old/new source snapshots and `diff_spec.py`, then build/check without rendering and render only affected slides. No model-written layout code or script/template/package inspection is needed for deck work.

[Package README](.claude/skills/ppt-decks/README.md) contains installation and commands, including the no-admin Windows Store Python setup with a C: virtual environment, binary wheels and per-command pip trusted hosts. Core build/check uses `python-pptx`; optional `pypdfium2` plus LibreOffice is needed for the grid render. Missing rendering support leaves final QA incomplete, never “ready.”

Claude uses the canonical folder directly. The installer optionally creates `.github/skills/ppt-decks` for Copilot; root routing files also identify the skill. Do not maintain competing copies. Transfer the repository with git or a bundle; never include corporate originals, confidential configuration or template-derived outputs.

The earlier workflow already generated zero layout-code lines. Measure savings in loaded instructions, model-written spec/code and tool/render calls against that truthful baseline; historical plans/reviews are archival evidence, not ordinary-run reading requirements.
