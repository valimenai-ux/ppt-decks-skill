# First real deck — Copilot agent-mode measurement

Copy this blank template to `corporate-local/measurements/first-run.md`. Keep the completed record local. Include operational counts and sanitized causes only; no CNB slide text, business numbers, client names, filenames/paths, prompts, screenshots or raw logs.

User-reported baseline: approximately **1,000 credits per deck without the skill**. Diagnostic target: approximately **200 credits**; actual savings remain unmeasured until this record is completed.

| Measurement | Recorded value |
|---|---|
| Run date and start/end times (outline through final QA) | |
| Total credits, including repairs | |
| Number of model turns | |
| Cache hit % (as reported by Cache Explorer) | |
| Images sent to the model (include repeats) | |
| Files read (total reads / unique files; counts only) | |
| Fix rounds used | |

Use the Debug Logs/Cache Explorer and Chat Debug View for attribution. Mark unavailable values `unavailable`; do not guess. Local rendering does not count as an image sent unless the image entered model context.

## Three most expensive turns

| Rank | Turn number | Credits or explicitly labelled cost proxy | Observed cause (sanitized) | Script/config change supported by evidence |
|---|---|---|---|---|
| 1 | | | | |
| 2 | | | | |
| 3 | | | | |

Use per-turn credits where available. Otherwise identify the available cost proxy and its limits; token count alone is not necessarily credit cost. If fewer than three turns occurred, mark the remaining rows `not applicable`.

## Next decision

- Exceeded approximately 200 credits:
- Cause selected from the top three turns and supporting evidence:
- Next change in scripts or config (do not expand SKILL.md):
- Next-run credits and whether the selected cause improved:

If the run is within target, record that outcome; do not invent an optimization task.
