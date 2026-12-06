# Deck check: STRUCTURAL_ONLY

Deck: ../example-16x9.pptx
Slides: 5
Ratio: 16:9
Render: not_requested

## Failures

None.

## Review notes

- TEMPLATE_REVIEW (slide all): Inherited corporate master artwork and explicit guide exceptions require template visual review.
- VISUAL_REVIEW_REQUIRED (slide all): Inspect every rendered PNG for title/evidence agreement, legibility, crowding, alignment, and corporate template fidelity. Static lint cannot certify these.
- RENDER_SKIPPED (slide all): Structural-only result; this is not release verification

A passing structural check verifies the supported structural/data contract. See Render above for rendering status.
It does not certify the meaning, visual quality, or corporate approval of a deck.
Inspect the final QA grid and record acceptance in the build's visual-review record.
