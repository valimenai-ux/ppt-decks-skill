"""Routine entrypoint: content spec and brand config to native editable PowerPoint."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import re
import traceback

from deck_builder import build_deck


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("spec", type=Path)
    parser.add_argument("--output", "-o", type=Path, required=True)
    parser.add_argument("--ratio", choices=("4:3", "16:9"), default="4:3")
    parser.add_argument("--brand", "--tokens", dest="brand", type=Path)
    parser.add_argument("--template", type=Path)
    args = parser.parse_args()
    log = args.output.with_suffix(".build.log")
    try:
        result = build_deck(args.spec, args.output, args.ratio, args.brand, args.template)
        log.write_text("PASS\n", encoding="utf-8")
    except Exception as exc:
        log.parent.mkdir(parents=True, exist_ok=True)
        log.write_text(traceback.format_exc(), encoding="utf-8")
        message = str(exc)
        slide = re.search(r"Slide (\d+)", message, re.I)
        print(json.dumps([{"slide": int(slide[1]) if slide else None,
                           "code": "BUILD_FAILED", "fix": message[:360], "log": str(log)}]))
        return 1
    print(f"BUILT {args.output} ({len(result['slides'])} slides; {result['ratio']})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
