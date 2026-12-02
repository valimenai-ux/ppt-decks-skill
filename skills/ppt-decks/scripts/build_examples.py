"""Build and validate the six synthetic golden decks with real rendering."""
from __future__ import annotations

import argparse
import json
from pathlib import Path

from check_deck import check_deck
from deck_builder import build_deck
from deck_core import ROOT, DeckError


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", type=Path, default=ROOT / "examples" / "golden")
    parser.add_argument("--tokens", type=Path)
    parser.add_argument("--renderer", choices=("auto", "libreoffice", "powerpoint"), default="auto")
    args = parser.parse_args()
    results = []
    for name in ("margin-nim", "peer-analysis", "alco-funding"):
        for ratio in ("4:3", "16:9"):
            stem = f"{name}-{ratio.replace(':', 'x')}"
            output = args.output_dir / (stem + ".pptx")
            spec = ROOT / "examples" / name / "spec.json"
            try:
                build_deck(spec, output, ratio, args.tokens)
                report = check_deck(output, spec, args.tokens, renderer=args.renderer,
                                    output_dir=args.output_dir / stem)
                results.append({"deck": stem, "passed": report["passed"], "slides": report.get("slide_count", 0), "report": report["report_path"]})
                print(f"{stem}: {report['status']} ({len(report['errors'])} errors)", flush=True)
                for issue in report["errors"]:
                    print(f"  {issue['code']} slide {issue['slide']}: {issue['message']}", flush=True)
            except (DeckError, OSError, ValueError, KeyError) as exc:
                results.append({"deck": stem, "passed": False, "error": str(exc)})
                print(f"{stem}: FAILED {exc}", flush=True)
    args.output_dir.mkdir(parents=True, exist_ok=True)
    (args.output_dir / "verification.json").write_text(json.dumps(results, indent=2) + "\n", encoding="utf-8")
    return 0 if all(r["passed"] for r in results) else 1


if __name__ == "__main__":
    raise SystemExit(main())
