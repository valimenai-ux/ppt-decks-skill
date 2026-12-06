# Token-efficiency audit and verification

Baseline: `b2ff290` (the reviewed main branch before this revision). Canonical skill now lives in `.claude/skills/ppt-decks`; `.github/skills` is an optional generated copy. The existing native-object writer, source arithmetic and reviewed visual design were retained. This is a workflow/config refactor, not a new deck generator.

## Before versus after

Estimates use `ceil(Unicode characters / 4)` per file. [TOKEN-AUDIT.json](TOKEN-AUDIT.json) records every counted file, character count and baseline commit. These are reproducible instruction-size estimates, **not tokenizer measurements or billed session savings**.

| Measure | Before | After |
|---|---:|---:|
| SKILL.md lines | 80 | 59 |
| Entrypoint instruction tokens | 2,434 | 1,314 |
| Normal run, including all stage references | 13,287 | 3,155 |
| Instruction files read for normal run | 6 | 1–4 |
| Model-written layout code per run | 0 | 0 |
| Repair rounds | Unbounded | At most 2 |
| Images examined on a successful new run | Every slide, every check | One final grid |
| Corporate handoff lines | 187 | 46 |

Entrypoint context falls 46%; normal-run instruction context falls 76%, even counting all three conditional references. Only SKILL.md is required at trigger. Both old and new discovery initially load just name/description; the table measures activated skill instructions. Source/spec content, optional examples, system/tool overhead, image tokens, reasoning, caching and repeated turns are excluded. No dollar saving, 3–10× speedup or actual Claude/Copilot usage reduction is claimed. Measure matched real sessions in each client after corporate activation to establish those results.

## Audit: every old workflow cost point

| Old stage | What enters model context or repeats | Decision |
|---|---|---|
| Trigger | SKILL.md: 80 lines, ~2,434 tokens | Shortened; only name/description frontmatter retained |
| First-machine setup | Preflight output; README and long corporate handoff if blocked | Setup stays separate from routine runs |
| Storyline | Mandatory storyline.md read (~904 tokens) | Concise wording rules, decision/action-title judgment retained |
| Layout choice | Mandatory slide-types.md (~2,559) and anti-patterns.md (~1,427) | Compact catalogue; geometry, capacities, hierarchy and style in config/engine |
| Spec | Mandatory spec.md (~4,114), source data and content spec | Compact schema; source-bound numeric contract retained |
| Layout code | **None in the old ordinary workflow**; deck_builder.py already did this | Still zero; explicit no-code/no-script/no-package/template-read boundary |
| Build failures | Printed full rule error; no retry limit | Compact failure, full disk log; repair only affected entries |
| Check | Mandatory verification.md (~1,860), all-slide rendering, per-error output | Structural check defaults to no renderer; PASS or bounded slide/fix JSON |
| Visual review | Open every PNG after each check | One low-resolution final grid; selected slides on revisions |
| Fix loop | Rebuild/check/render/read images until pass, unbounded | Two repair rounds, then explicit unresolved result |
| Revision | No dependency-aware selective render path | Source-resolved diff with separate snapshots; conservative full list without history |
| Corporate adaptation | Read/render original guide/decks; text-bearing extract_style inventory; long procedure | Content-free structure inventory, local config/templates, sanitized human rules; human compares original |
| Maintenance/library discovery | Not required routinely, but not explicitly forbidden | Implementation/package exploration excluded from ordinary deck runs |

## What changed

- `.claude/skills/ppt-decks/SKILL.md` is the maintained discovery entrypoint for Claude Code and local VS Code Copilot. Three conditional references cover layout selection, spec fields and wording/number formats. Historical long references remain maintenance evidence, not prerequisites.
- `assets/brand.json` holds all provisional branding and independent ratio grids, slot overrides, character capacities and component recipes. Recipes select/reorder text, charts, tables, summaries, peers and bridges; no branch per slide type assembles a composition. Unconsumed content is rejected. Numeric evidence requires sources and FTE disclosure even in a cover recipe. Master binding can target recipe/type/default, separately by ratio.
- `build_deck.py` wraps the existing native PowerPoint writer. Neutral templates are synthetic, hash-pinned assets. Corporate originals/derived outputs remain local, and real-data builds still require approved template hashes.
- `check_deck.py` retains numeric, native object, font/palette, bounds/overflow, placeholder, source, chart workbook and formatting checks. It adds configurable banned phrases, text limits and footer requirements. Full reports stay on disk. PASS means structural/numeric success, not visual or corporate release approval.
- `render_grid.py` exports only selected pages through LibreOffice and rasterizes them into one PNG. It has no synthetic-image fallback; missing render dependencies return a concise nonzero incomplete-QA result. Core build/check require python-pptx (including its lxml/Pillow dependencies); optional rendering adds pypdfium2 and external LibreOffice.
- `diff_spec.py` compares resolved scenes plus source lineage; it catches data-only changes hidden by rounding. Separate source snapshots are required for selective history. Brand/template snapshots detect global changes; the instructions require full QA after config/template edits.
- `inventory_decks.py` returns structural profiles, placeholder and text-box geometry, font styles, palette, chart types and recurring pattern frequencies. It never emits slide text/data, client or arbitrary layout names, or filenames. Standard font families are allowlisted; unrecognized families are counted as withheld. Source hashes tie anonymous records to local templates. Geometry/style numbers are intentionally retained. Footer/source semantics and written guide rules cannot be inferred from structure; humans supply sanitized rules.

## Verification

- **240 tests passed** on Python 3.12/macOS, including existing arithmetic/editability/formatting tests and new layout consumption, source/FTE gate, portable templates, compact CLI, source-data diff, privacy, grouped geometry, lock-file and missing-renderer cases.
- Rebuilt all six historical examples in both ratios under a temporary output directory: **34 slides, all structural checks passed**. Existing baseline PNG/PDF artifacts are retained without claiming a fresh visual review of every historical slide.
- Built the complete current margin example through the new CLI in both ratios: **5 slides each, both PASS**. The included final grids were rendered with real LibreOffice and inspected: varied evidence structures, aligned typography, source labels, readable charts/tables, no observed crowding. A later manifest-only/source-gate update was verified to produce identical compiled objects; no second grid render was needed.
- Real selective-render smoke exported slides 1 and 3 only and verified the input PPTX hash was unchanged. Unit tests cover unavailable LibreOffice and missing rasterizer handling.
- Ran inventory recursively on examples: **8 decks, 44 slides, zero failures**. The safe JSON is included under examples.
- Skill frontmatter validator passed. Optional-copy installer and portable manifest checks passed. Detailed test logs remain local.
- Claude performed a scoped read-only code review. Confirmed findings fixed: unused layout content/source gate, template identity/index mapping, and temporary PowerPoint owner files. No second review or independent billing benchmark is claimed.

Current [4:3 deck](.claude/skills/ppt-decks/examples/example-4x3.pptx), [4:3 grid](.claude/skills/ppt-decks/examples/example-4x3-grid.png), [16:9 deck](.claude/skills/ppt-decks/examples/example-16x9.pptx), [16:9 grid](.claude/skills/ppt-decks/examples/example-16x9-grid.png), and [safe inventory](.claude/skills/ppt-decks/examples/inventory.json).

## Remaining acceptance

All CNB brand values remain explicitly provisional. Windows Store Python, the corporate proxy, enterprise Copilot discovery, installed font behavior and real CNB template compatibility need local acceptance. Follow the [46-line corporate handoff](.claude/skills/ppt-decks/references/corporate-setup.md): inventory originals without their content entering context, inventory/bind the actual template by hash, apply sanitized design rules to local config/layouts/checks, build a synthetic representative deck, check/grid once, and have a human compare it against an original. Keep the portable package pending; only the local approved brand enables real work. No original or confidential derived content is committed or published.
