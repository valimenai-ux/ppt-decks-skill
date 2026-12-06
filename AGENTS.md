# PowerPoint deck skill

The canonical package is `.claude/skills/ppt-decks/`. For deck work, read only its `SKILL.md` initially and the compact references it selects when needed. `.github/skills/ppt-decks/` is an optional installer-managed copy. Edit canonical files; refresh the copy only when used.

Ordinary work follows outline → source-bound JSON spec → build → structural check → at most two targeted repair rounds → one final grid/visual review. Revisions diff old/new specs and source snapshots and build/check the full deck, then render only affected slides. Do not write layout code, read scripts/templates, inspect packages or render early during deck creation. Engine maintenance may inspect implementation when necessary.

Use synthetic data for portable examples/tests. Never bypass numeric ties, native editability, ratio or approved-template checks. Shipped corporate styling remains pending. Follow `references/corporate-setup.md` for local activation: AI reads only privacy-safe inventory and sanitized human design rules, never original corporate files/text/renders. Keep originals outside the repo and confidential derived config/template outputs in ignored local storage; never commit them, even for synthetic decks.

Build on Claude's/user's existing work, handoffs and accepted decisions. Respect file ownership and avoid conflicting edits or repeated investigations/tests. Verify changes proportionally; report confirmed issues and practical impact, distinguish hypotheses, and stop when the authorized work and checks are complete. Do not require archive reading for routine work.
