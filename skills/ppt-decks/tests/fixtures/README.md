# Synthetic verification fixtures

All values, bank labels, controls and sources in this directory are invented.
`source.json` and `spec.json` exercise native charts, tables, peer statistics and
source-bound narrative without relying on the golden examples. The two `negative_`
files intentionally contain an unbound metric or a control total that does not tie.
`design_tokens.json` freezes generic test styling so corporate activation can
change live tokens without changing these unit fixtures. Pytest clears the two
corporate-template environment variables for each test.

Tests also generate modified PowerPoint files in pytest's temporary directory.
Checker mutations refresh the deck's manifest hash before inspection, so they
prove that actual native contents are validated rather than merely rejecting an
out-of-date hash. No corporate style guide, template or business data belongs here.
