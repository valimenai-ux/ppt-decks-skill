"""List changed 1-based slides using source-resolved scenes and data snapshots.

Keep old and new data files separate. Two specs pointing at one current source
cannot establish its historical contents; that case conservatively selects all
slides and reports source_snapshot_required. Config/template in-place changes
also require separate snapshots to be detected.
"""
from __future__ import annotations

import argparse
from difflib import SequenceMatcher
import json
from pathlib import Path
import traceback

from deck_core import DEFAULT_TOKENS, TOKEN, DeckError, compile_deck, load_bundle, sha256


def _references(value, data):
    """Include lineage changes even when display rounding hides a numeric edit."""
    keys = set(data.observations) | set(data.derived)
    found = set()
    if isinstance(value, str):
        found.update(key for key, _ in TOKEN.findall(value) if key in keys)
        if value in keys:
            found.add(value)
    elif isinstance(value, list):
        for child in value:
            found.update(_references(child, data))
    elif isinstance(value, dict):
        for child in value.values():
            found.update(_references(child, data))
    return found


def _lineage(slide, data):
    refs = _references(slide, data)
    for ref in tuple(refs):
        refs.update(data.leaves(ref))
    return {ref: {"record": data.record(ref), "value": str(data.value(ref))} for ref in sorted(refs)}


def diff_specs(old_path, new_path, *, ratio="4:3", old_data=None, new_data=None,
               brand=None, old_brand=None, new_brand=None, old_template=None, new_template=None):
    """Return render/build candidates; removed indexes refer to the old deck."""
    if bool(old_brand) != bool(new_brand):
        raise DeckError("Supply both --old-brand and --new-brand, or one shared --brand")
    if bool(old_template) != bool(new_template):
        raise DeckError("Supply both --old-template and --new-template snapshots")
    if brand and old_brand:
        raise DeckError("Use shared --brand or separate --old-brand/--new-brand, not both")
    old_config = old_brand or brand or DEFAULT_TOKENS
    new_config = new_brand or brand or DEFAULT_TOKENS
    old_spec, before_data, before_brand, old_source = load_bundle(old_path, old_config, data_path=old_data)
    new_spec, after_data, after_brand, new_source = load_bundle(new_path, new_config, data_path=new_data)
    before = compile_deck(old_spec, before_data, before_brand, ratio)
    after = compile_deck(new_spec, after_data, after_brand, ratio)
    reasons, limitations = [], []
    old_global = {key: value for key, value in old_spec.items() if key not in {"slides", "source_data"}}
    new_global = {key: value for key, value in new_spec.items() if key not in {"slides", "source_data"}}
    if old_global != new_global:
        reasons.append("deck_settings")
    if before_brand != after_brand:
        reasons.append("brand")
    if old_template and sha256(old_template) != sha256(new_template):
        reasons.append("template")
    shared_source = old_source.resolve() == new_source.resolve()
    if shared_source:
        reasons.append("source_snapshot_required")
        limitations.append("Both specs use one current source; preserve separate old/new data snapshots for a selective diff.")
    if Path(old_config).resolve() == Path(new_config).resolve():
        limitations.append("Shared current brand config cannot reveal prior in-place edits; use --old-brand/--new-brand snapshots.")
    if not old_template or Path(old_template).resolve() == Path(new_template).resolve():
        limitations.append("Template history is unverified; use separate --old-template/--new-template snapshots after template edits.")
    changed = []
    for index, scene in enumerate(after):
        if (reasons or index >= len(before) or before[index] != scene or
                _lineage(old_spec["slides"][index], before_data) != _lineage(new_spec["slides"][index], after_data)):
            changed.append(index + 1)
    old_ids = [json.dumps(slide, sort_keys=True) for slide in old_spec["slides"]]
    new_ids = [json.dumps(slide, sort_keys=True) for slide in new_spec["slides"]]
    removed = []
    for operation, old_start, old_end, new_start, new_end in SequenceMatcher(a=old_ids, b=new_ids, autojunk=False).get_opcodes():
        if operation == "delete":
            removed.extend(range(old_start + 1, old_end + 1))
        elif operation == "replace" and old_end - old_start > new_end - new_start:
            removed.extend(range(old_start + new_end - new_start + 1, old_end + 1))
    return {"slides": changed, "removed": removed,
            "status": "source_snapshot_required" if shared_source else "compared",
            "global_changes": reasons, "limitations": limitations}


class _Parser(argparse.ArgumentParser):
    def error(self, message):
        print(json.dumps({"slides": [], "removed": [], "status": "error",
                          "fix": " ".join(message.split())[:180] + "; see --help."}, separators=(",", ":")))
        raise SystemExit(2)


def main():
    parser = _Parser(description=__doc__)
    parser.add_argument("old", type=Path)
    parser.add_argument("new", type=Path)
    parser.add_argument("--ratio", choices=("4:3", "16:9"), default="4:3")
    parser.add_argument("--old-data", type=Path)
    parser.add_argument("--new-data", type=Path)
    parser.add_argument("--brand", "--tokens", dest="brand", type=Path)
    parser.add_argument("--old-brand", type=Path)
    parser.add_argument("--new-brand", type=Path)
    parser.add_argument("--old-template", type=Path)
    parser.add_argument("--new-template", type=Path)
    parser.add_argument("--output-dir", type=Path, help="Detailed report directory; default <new-spec-stem>-diff")
    args = parser.parse_args()
    directory = args.output_dir or args.new.parent / f"{args.new.stem}-diff"
    try:
        result = diff_specs(args.old, args.new, ratio=args.ratio, old_data=args.old_data, new_data=args.new_data,
                            brand=args.brand, old_brand=args.old_brand, new_brand=args.new_brand,
                            old_template=args.old_template, new_template=args.new_template)
        directory.mkdir(parents=True, exist_ok=True)
        (directory / "report.json").write_text(json.dumps(result, indent=2), encoding="utf-8")
    except Exception:
        logged = False
        try:
            directory.mkdir(parents=True, exist_ok=True)
            (directory / "error.log").write_text(traceback.format_exc(), encoding="utf-8")
            logged = True
        except OSError:
            pass
        print(json.dumps({"slides": [], "removed": [], "status": "error",
                          "fix": "Correct the input/config rule recorded in the diff output directory's error.log." if logged else
                          "Make the diff output directory writable and verify all inputs, then rerun."}, separators=(",", ":")))
        raise SystemExit(1)
    print(json.dumps(result, separators=(",", ":")))


if __name__ == "__main__":
    main()
