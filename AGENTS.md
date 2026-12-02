# PowerPoint deck skill

The maintained package is `skills/ppt-decks/`. Read its `SKILL.md` before deck work and `PLAN.md` before changing architecture. Use synthetic data for examples and tests. Follow the source-bound numeric contract; never bypass a failed tie check.

`PENDING CNB STYLE GUIDE` blocks real corporate deliverables. Apply `skills/ppt-decks/references/corporate-setup.md` on the corporate machine. Guide/template originals stay outside this portable repo; extracted confidential evidence stays outside it or in ignored `corporate-local/`. Any deck using a template, even with synthetic data, must also stay outside the repo or in `corporate-local/`; it embeds template assets. Never commit those files or rebuild tracked golden outputs using corporate templates. Do not claim generic defaults are approved CNB rules.

Edit canonical files, then run `python skills/ppt-decks/scripts/install_skill.py` to refresh discovery copies. Respect other agents' file ownership and work in progress. Preserve useful existing evidence and tests; repeat checks only after relevant changes or unresolved failures. Report confirmed issues with practical impact, not stylistic preferences.
