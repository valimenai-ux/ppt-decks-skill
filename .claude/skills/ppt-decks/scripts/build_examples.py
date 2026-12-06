"""Build and validate the six synthetic golden decks with real rendering."""
from __future__ import annotations

import argparse
import json
import os
from pathlib import Path

from check_deck import check_deck
from deck_builder import build_deck
from deck_core import DEFAULT_TOKENS, ROOT, DeckError, read_json, sha256

EXAMPLES = ("margin-nim", "peer-analysis", "alco-funding")


def _current(output, spec, tokens_path, template):
    """True when the deck on disk was built from today's spec, data, tokens and template.

    A hand export is only valid for the exact file it came from, so the manual
    path must not rebuild a deck that is already current.
    """
    manifest_path = output.with_suffix(".manifest.json")
    if not output.is_file() or not manifest_path.is_file():
        return False
    manifest = read_json(manifest_path)
    if not template:
        neutral = read_json(tokens_path)["style"].get("neutral_templates", {}).get(manifest.get("ratio"))
        if neutral:
            template = ROOT / "assets" / neutral
    data_path = spec.parent / read_json(spec)["source_data"]
    return (manifest.get("spec_sha256") == sha256(spec) and manifest.get("data_sha256") == sha256(data_path)
            and manifest.get("tokens_sha256") == sha256(tokens_path) and manifest.get("pptx_sha256") == sha256(output)
            and manifest.get("template_sha256") == (sha256(template) if template else None))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", type=Path, default=ROOT / "examples" / "golden")
    parser.add_argument("--tokens", type=Path)
    parser.add_argument("--renderer", choices=("auto", "libreoffice", "powerpoint"), default="auto")
    parser.add_argument("--ratios", nargs="+", choices=("4:3", "16:9"), default=["4:3", "16:9"],
                        help="Ratios to build. Use '--ratios 4:3' when only the 4:3 corporate master exists.")
    parser.add_argument("--require-template", action="store_true",
                        help="Corporate acceptance: fail any ratio whose template environment variable is not set, "
                             "instead of silently building it without the master")
    parser.add_argument("--rendered-root", type=Path,
                        help="Folder holding one hand-exported PNG folder per deck (named like the deck) when no "
                             "automated renderer is permitted")
    args = parser.parse_args()
    tokens_path = Path(args.tokens or DEFAULT_TOKENS).resolve()
    template_env = read_json(tokens_path)["style"]["template_env"]
    results = []
    for name in EXAMPLES:
        for ratio in args.ratios:
            stem = f"{name}-{ratio.replace(':', 'x')}"
            output = args.output_dir / (stem + ".pptx")
            spec = ROOT / "examples" / name / "spec.json"
            try:
                if args.require_template and not os.environ.get(template_env[ratio]):
                    raise DeckError(f"No template configured for {ratio}: set {template_env[ratio]} or drop this ratio with --ratios")
                manual = args.rendered_root / stem if args.rendered_root else None
                if manual is None or not _current(output, spec, tokens_path, os.environ.get(template_env[ratio])):
                    build_deck(spec, output, ratio, args.tokens)
                if manual is not None and not manual.is_dir():
                    # The deck now exists; export it from PowerPoint into this folder and rerun.
                    raise DeckError(f"Built {output.name}. Export its slides as PNG into {manual} and run again")
                report = check_deck(output, spec, args.tokens, render=manual is None, renderer=args.renderer,
                                    output_dir=args.output_dir / stem, rendered_dir=manual)
                results.append({"deck": stem, "passed": report["passed"], "status": report["status"],
                                "slides": report.get("slide_count", 0), "report": f"{stem}/report.json"})
                print(f"{stem}: {report['status']} ({len(report['errors'])} errors)", flush=True)
                for issue in report["errors"]:
                    print(f"  {issue['code']} slide {issue['slide']}: {issue['message']}", flush=True)
            except (DeckError, OSError, ValueError, KeyError) as exc:
                results.append({"deck": stem, "passed": False, "status": "FAILED", "error": str(exc)})
                print(f"{stem}: FAILED {exc}", flush=True)
    args.output_dir.mkdir(parents=True, exist_ok=True)
    (args.output_dir / "verification.json").write_text(json.dumps(results, indent=2) + "\n", encoding="utf-8")
    return 0 if all(r["passed"] for r in results) else 1


if __name__ == "__main__":
    raise SystemExit(main())
