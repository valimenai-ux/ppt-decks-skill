# PowerPoint deck skill

For deck work, read `.claude/skills/ppt-decks/SKILL.md` first; it is the canonical skill, not a generated copy. Load only the compact references needed by the current step. See `AGENTS.md` for repository collaboration and privacy rules.

Use the existing spec engine: outline → short source-bound JSON → build → default no-render check → at most two targeted repair rounds → one final grid/visual QA. Do not write layout code or inspect scripts/templates/packages during ordinary deck runs. Preserve old/new source snapshots for revisions and build/check the full deck, then render only affected slides.

Corporate activation is a separate compact handoff in `references/corporate-setup.md`. Shipped defaults remain pending; real data cannot bypass approval by being labelled synthetic. AI reads only safe inventory and human-sanitized design rules, never corporate originals or renders. Confidential config and template-derived output stay local, ignored and uncommitted.
