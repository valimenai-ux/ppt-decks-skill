"""Lean CLI contracts preserve the underlying structural and numeric checks."""
import json
import os
from pathlib import Path
import subprocess
import sys

from pptx import Presentation
from pptx.util import Pt
import pytest

import check_deck as checker
from deck_builder import build_deck
from deck_core import DEFAULT_TOKENS
from diff_spec import diff_specs
import diff_spec


def _run_check(spec, tokens, output, *extra):
    return subprocess.run([sys.executable, checker.__file__, str(output), "--spec", str(spec),
                           "--brand", str(tokens), *map(str, extra)], capture_output=True, text=True, timeout=30)


def test_default_check_is_pass_without_importing_renderer(bundle):
    spec, tokens, output = bundle()
    build_deck(spec, output, tokens_path=tokens)
    # Raise on renderer imports in the actual CLI process, including transitive imports.
    code = """import builtins, runpy, sys
original_import = builtins.__import__
def guarded(name, *args, **kwargs):
    if name in {'render_slides', 'pypdfium2'}:
        raise AssertionError('structural CLI imported rendering')
    return original_import(name, *args, **kwargs)
builtins.__import__ = guarded
sys.path.insert(0, sys.argv.pop(1))
runpy.run_module('check_deck', run_name='__main__')
"""
    result = subprocess.run([sys.executable, "-c", code, str(Path(checker.__file__).parent), str(output),
                             "--spec", str(spec), "--brand", str(tokens)], capture_output=True, text=True, timeout=30)
    assert result.returncode == 0, result.stdout + result.stderr
    assert result.stdout == "PASS\n" and result.stderr == ""
    report = json.loads((output.parent / "deck-check/report.json").read_text())
    assert report["render"]["status"] == "not_requested" and report["structural_passed"]


def test_cli_failure_is_short_actionable_json_and_full_report(bundle):
    spec, tokens, output = bundle()
    build_deck(spec, output, tokens_path=tokens)
    presentation = Presentation(output)
    for slide in presentation.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        run.font.size = Pt(3)
    presentation.save(output)
    result = _run_check(spec, tokens, output)
    assert result.returncode == 1 and result.stderr == ""
    issues = json.loads(result.stdout)
    assert len(issues) <= 9 and len(result.stdout) < 2000
    assert all(set(issue) == {"slide", "code", "fix"} and issue["fix"] for issue in issues)
    assert "FONT_TOO_SMALL" in {issue["code"] for issue in issues}
    assert any(issue["fix"].startswith("title:") for issue in issues)
    assert "Traceback" not in result.stdout
    saved = json.loads((output.parent / "deck-check/report.json").read_text())
    assert len(saved["errors"]) > len(issues)


def test_cli_invalid_input_never_leaks_traceback(bundle):
    spec, tokens, output = bundle()
    result = _run_check(spec, tokens, output)
    assert result.returncode == 1 and result.stderr == ""
    assert json.loads(result.stdout)[0]["code"] == "INPUT_OR_DATA_INVALID"


def test_cli_missing_source_footnote_identifies_the_slide(bundle):
    spec, tokens, output = bundle()
    build_deck(spec, output, tokens_path=tokens)
    document = json.loads(spec.read_text())
    del document["slides"][0]["source_note"]
    spec.write_text(json.dumps(document))
    result = _run_check(spec, tokens, output)
    assert result.returncode == 1
    assert json.loads(result.stdout)[0]["slide"] == 1


def test_empty_placeholder_is_rejected(bundle):
    spec, tokens, output = bundle()
    build_deck(spec, output, tokens_path=tokens)
    presentation = Presentation(output)
    presentation.slides.add_slide(presentation.slide_layouts[0])
    presentation.save(output)
    report = checker.check_deck(output, spec, tokens_path=tokens)
    assert "EMPTY_PLACEHOLDER" in {issue["code"] for issue in report["errors"]}


def test_checker_resolves_portable_template_path_from_deck_directory(bundle):
    spec, _, output = bundle()
    manifest = build_deck(spec, output, tokens_path=DEFAULT_TOKENS)
    template_path = Path(manifest["template_path"])
    if template_path.is_absolute():
        manifest["template_path"] = os.path.relpath(template_path, output.parent)
        output.with_suffix(".manifest.json").write_text(json.dumps(manifest))
    assert not Path(manifest["template_path"]).is_absolute()
    report = checker.check_deck(output, spec, tokens_path=DEFAULT_TOKENS)
    assert report["passed"], report["errors"]


@pytest.mark.parametrize("rules,code", [
    ({"banned_phrases": ["Margin rises"]}, "BRAND_BANNED_PHRASE"),
    ({"max_text_chars": 20}, "BRAND_TEXT_LENGTH"),
    ({"required_footer_words": ["Local required disclosure"]}, "BRAND_FOOTER_REQUIRED"),
])
def test_configured_brand_rules_run_locally(bundle, token_document, rules, code):
    token_document["check_rules"] = rules
    spec, tokens, output = bundle(tokens=token_document)
    build_deck(spec, output, tokens_path=tokens)
    result = _run_check(spec, tokens, output)
    assert result.returncode == 1
    assert code in {issue["code"] for issue in json.loads(result.stdout)}
    assert "Local required disclosure" not in result.stdout and "Margin rises" not in result.stdout


@pytest.fixture
def snapshots(tmp_path, spec_document, source_document, token_document):
    paths = {}
    for name, value in (("old", spec_document), ("new", spec_document),
                        ("old-data", source_document), ("new-data", source_document), ("brand", token_document)):
        paths[name] = tmp_path / f"{name}.json"
        paths[name].write_text(json.dumps(value), encoding="utf-8")
    return paths


def _diff(paths, **kwargs):
    return diff_specs(paths["old"], paths["new"], old_data=paths["old-data"], new_data=paths["new-data"],
                      brand=paths["brand"], **kwargs)


def test_diff_detects_data_only_changes_with_identical_spec(snapshots):
    data = json.loads(snapshots["new-data"].read_text())
    data["observations"]["nim_current"]["value"] = "0.033"
    snapshots["new-data"].write_text(json.dumps(data))
    result = _diff(snapshots)
    assert result["slides"] == [1, 3] and result["removed"] == [] and result["status"] == "compared"


def test_diff_detects_lineage_changes_hidden_by_rounding(snapshots):
    data = json.loads(snapshots["new-data"].read_text())
    data["observations"]["core_deposits"]["value"] = "70000.01"
    data["observations"]["wholesale_deposits"]["value"] = "29999.99"
    snapshots["new-data"].write_text(json.dumps(data))
    assert _diff(snapshots)["slides"] == [2]


def test_diff_shared_source_is_explicit_and_conservative(snapshots):
    result = diff_specs(snapshots["old"], snapshots["new"], brand=snapshots["brand"],
                        old_data=snapshots["old-data"], new_data=snapshots["old-data"])
    assert result["slides"] == [1, 2, 3] and result["status"] == "source_snapshot_required"


def test_diff_tracks_removed_old_index_and_shifted_current_slides(snapshots):
    spec = json.loads(snapshots["new"].read_text())
    spec["slides"].pop(0)
    snapshots["new"].write_text(json.dumps(spec))
    result = _diff(snapshots)
    assert result["removed"] == [1] and result["slides"] == [1, 2]


def test_config_and_template_changes_select_all_slides(snapshots, tmp_path):
    old_brand = snapshots["brand"]
    new_brand = tmp_path / "new-brand.json"
    brand = json.loads(old_brand.read_text())
    brand["palette"]["accent"] = "123456"
    new_brand.write_text(json.dumps(brand))
    result = diff_specs(snapshots["old"], snapshots["new"], old_data=snapshots["old-data"], new_data=snapshots["new-data"],
                        old_brand=old_brand, new_brand=new_brand)
    assert result["slides"] == [1, 2, 3] and "brand" in result["global_changes"]
    before, after = tmp_path / "old-template.pptx", tmp_path / "new-template.pptx"
    before.write_bytes(b"synthetic old template snapshot")
    after.write_bytes(b"synthetic new template snapshot")
    result = _diff(snapshots, old_template=before, new_template=after)
    assert result["slides"] == [1, 2, 3] and "template" in result["global_changes"]


def test_diff_cli_is_compact_json_and_rejects_invalid_data(snapshots):
    command = [sys.executable, diff_spec.__file__, str(snapshots["old"]), str(snapshots["new"]),
               "--old-data", str(snapshots["old-data"]), "--new-data", str(snapshots["new-data"]),
               "--brand", str(snapshots["brand"])]
    result = subprocess.run(command, capture_output=True, text=True, timeout=30)
    assert result.returncode == 0 and result.stderr == ""
    assert json.loads(result.stdout)["slides"] == []
    snapshots["new-data"].write_text("{broken")
    result = subprocess.run(command, capture_output=True, text=True, timeout=30)
    assert result.returncode == 1 and result.stderr == "" and "Traceback" not in result.stdout
    assert json.loads(result.stdout)["status"] == "error"
    assert (snapshots["new"].parent / "new-diff/error.log").is_file()
