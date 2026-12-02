"""Adversarial checks inspect saved deck content, not only a manifest hash."""
import io
import json
import subprocess
import sys
from pathlib import Path
import xml.etree.ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED

from PIL import Image
import pytest
from pptx import Presentation
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Inches, Pt

import check_deck as checker
from deck_builder import build_deck
from deck_core import sha256
from render_slides import RenderError


@pytest.fixture
def built(bundle):
    spec, tokens, output = bundle()
    build_deck(spec, output, tokens_path=tokens)
    return spec, tokens, output


def refresh_deck_hash(output):
    """Simulate a changed artifact with a correspondingly updated sidecar.

    Every mutation must still fail the content/structural check; a hash-only
    rejection would not prove actual chart/table inspection.
    """
    manifest_path = output.with_suffix(".manifest.json")
    manifest = json.loads(manifest_path.read_text())
    manifest["pptx_sha256"] = sha256(output)
    manifest_path.write_text(json.dumps(manifest), encoding="utf-8")


def check(built):
    spec, tokens, output = built
    return checker.check_deck(output, spec, tokens_path=tokens, render=False)


def codes(report):
    return {item["code"] for item in report["errors"]}


def test_overlapping_content_boxes_fail(built):
    def overlap(deck):
        note = shape(deck, "takeaway")
        chart = shape(deck, "chart")
        note.left = chart.left + Inches(1)
        note.top = chart.top + Inches(1)
    save_change(built, overlap)
    assert "OBJECT_OVERLAP" in codes(check(built))


def save_change(built, mutate):
    output = built[2]
    deck = Presentation(output)
    mutate(deck)
    deck.save(output)
    refresh_deck_hash(output)


def shape(deck, name, slide=0):
    return next(s for s in deck.slides[slide].shapes if s.name == "ppt-decks:" + name)


def rewrite_zip(blob, transform):
    result = io.BytesIO()
    with ZipFile(io.BytesIO(blob)) as source, ZipFile(result, "w", ZIP_DEFLATED) as output:
        for item in source.infolist():
            output.writestr(item, transform(item.filename, source.read(item.filename)))
    return result.getvalue()


def test_structural_check_passes_valid_native_deck_but_records_render_gap(built):
    report = check(built)
    assert report["passed"], report["errors"]
    assert report["structural_passed"]
    assert report["status"] == "STRUCTURAL_ONLY"
    assert report["render"]["status"] == "not_requested"
    assert report["visual_review_required"]
    assert "RENDER_SKIPPED" in {item["code"] for item in report["warnings"]}
    assert Path(report["report_path"]).is_file()


@pytest.mark.parametrize("mutation,expected", [
    ("font", "FONT_TOO_SMALL"),
    ("offgrid", "OFF_GRID"),
    ("offslide", "OFF_SLIDE"),
    ("overflow", "TEXT_OVERFLOW"),
    ("center", "CENTERED_NARRATIVE"),
    ("shrink", "AUTOFIT_SHRINK"),
    ("bullets", "BULLET_DENSITY"),
    ("filler", "CORPORATE_FILLER"),
    ("topic_title", "NON_ACTION_TITLE"),
    ("gradient", "GRADIENT"),
])
def test_structural_anti_patterns_fail_even_with_fresh_hash(built, mutation, expected):
    def mutate(deck):
        target = shape(deck, "title")
        if mutation == "font":
            target.text_frame.paragraphs[0].runs[0].font.size = Pt(8)
        elif mutation == "offgrid":
            target.left = Inches(0.523)
        elif mutation == "offslide":
            target.left = Inches(5)
        elif mutation == "overflow":
            target.height = Inches(0.1)
        elif mutation == "center":
            target.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        elif mutation == "shrink":
            target.text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        elif mutation == "bullets":
            target.text = "\n".join(["• Funding rises"] * 5)
        elif mutation == "filler":
            target.text = "Unlocking potential through seamless integration"
        elif mutation == "topic_title":
            target.text = "Overview"
        elif mutation == "gradient":
            target.fill.gradient()
    save_change(built, mutate)
    report = check(built)
    assert not report["passed"]
    assert expected in codes(report), report["errors"]
    assert "BUILD_HASH_MISMATCH" not in codes(report)


def test_table_number_mutation_is_found_independently(built):
    save_change(built, lambda deck: setattr(shape(deck, "table", 1).table.cell(3, 1), "text", "999,999"))
    assert "TABLE_DATA_MISMATCH" in codes(check(built))


def test_chart_replaced_with_image_is_rejected(built):
    def mutate(deck):
        original = shape(deck, "chart")
        image = io.BytesIO()
        Image.new("RGB", (30, 30), "white").save(image, format="PNG")
        image.seek(0)
        replacement = deck.slides[0].shapes.add_picture(image, original.left, original.top, original.width, original.height)
        replacement.name = original.name
        original._element.getparent().remove(original._element)
    save_change(built, mutate)
    report = check(built)
    assert {"CHART_AS_IMAGE", "UNAPPROVED_IMAGE"} <= codes(report)


def test_chart_cache_corruption_is_detected(built):
    def mutate(deck):
        chart = shape(deck, "chart").chart
        values = chart._chartSpace.findall(".//c:ser/c:val/c:numRef/c:numCache/c:pt/c:v", checker.NS)
        assert values
        values[0].text = "0.95"
    save_change(built, mutate)
    assert "CHART_DATA_MISMATCH" in codes(check(built))


def test_embedded_workbook_corruption_is_detected_with_unchanged_chart_cache(built):
    output = built[2]
    changed = False
    def transform_package(name, blob):
        nonlocal changed
        if name.startswith("ppt/embeddings/") and name.endswith(".xlsx") and not changed:
            changed = True
            def transform_workbook(sheet_name, sheet_blob):
                if sheet_name == "xl/worksheets/sheet1.xml":
                    root = ET.fromstring(sheet_blob)
                    value = root.find(".//s:c[@r='B2']/s:v", checker.NS)
                    assert value is not None
                    value.text = "0.95"
                    return ET.tostring(root, encoding="utf-8", xml_declaration=True)
                return sheet_blob
            return rewrite_zip(blob, transform_workbook)
        return blob
    output.write_bytes(rewrite_zip(output.read_bytes(), transform_package))
    assert changed
    refresh_deck_hash(output)
    report = check(built)
    assert "CHART_WORKBOOK_MISMATCH" in codes(report), report["errors"]
    assert "CHART_DATA_MISMATCH" not in codes(report)


def test_bad_workbook_reference_is_detected(built):
    def mutate(deck):
        formulas = shape(deck, "chart").chart._chartSpace.findall(".//c:f", checker.NS)
        formulas[0].text = "Sheet1!$Z$1"
    save_change(built, mutate)
    assert "CHART_FORMULA_MISMATCH" in codes(check(built))


def test_chart_visible_data_label_cannot_override_source_value(built):
    def mutate(deck):
        point = shape(deck, "chart").chart.series[0].points[1]
        point.data_label.has_text_frame = True
        point.data_label.text_frame.text = "99.9%"
    save_change(built, mutate)
    report = check(built)
    assert "CHART_LABEL_MISMATCH" in codes(report), report["errors"]
    assert "CHART_DATA_MISMATCH" not in codes(report)


def test_chart_display_format_cannot_silently_change_units(built):
    def mutate(deck):
        labels = shape(deck, "chart").chart.plots[0].data_labels
        labels.number_format = "0.000"
        labels.number_format_is_linked = False
    save_change(built, mutate)
    assert "CHART_FORMAT_MISMATCH" in codes(check(built))


def test_stale_source_is_recomputed_not_trusted_from_manifest(built):
    spec, _, output = built
    source = spec.parent / "source.json"
    data = json.loads(source.read_text())
    data["observations"]["nim_current"]["value"] = "0.035"
    source.write_text(json.dumps(data), encoding="utf-8")
    report = check(built)
    assert {"BUILD_HASH_MISMATCH", "CONTENT_MISMATCH", "CHART_DATA_MISMATCH"} <= codes(report)


def test_missing_manifest_fails(built):
    built[2].with_suffix(".manifest.json").unlink()
    assert "MANIFEST_MISSING" in codes(check(built))


def test_renderer_failure_is_nonpassing_and_reported(built, monkeypatch):
    def unavailable(*args, **kwargs):
        raise RenderError("Synthetic renderer-unavailable test")
    monkeypatch.setattr(checker, "render_slides", unavailable)
    spec, tokens, output = built
    report = checker.check_deck(output, spec, tokens_path=tokens, render=True)
    assert not report["passed"]
    assert report["render"]["status"] == "failed"
    assert "RENDER_FAILED" in codes(report)


def test_cli_no_render_does_not_claim_release_pass(built):
    spec, tokens, output = built
    script = Path(checker.__file__)
    command = [sys.executable, str(script), str(output), "--spec", str(spec), "--tokens", str(tokens)]
    no_render = subprocess.run(command + ["--no-render"], capture_output=True, text=True, timeout=30)
    assert no_render.returncode != 0
    assert "STRUCTURAL_ONLY" in no_render.stdout
    lint_only = subprocess.run(command + ["--lint-only"], capture_output=True, text=True, timeout=30)
    assert lint_only.returncode == 0, lint_only.stdout + lint_only.stderr


def test_checker_catches_corrupt_source_total(built):
    spec, _, _ = built
    source = spec.parent / "source.json"
    data = json.loads(source.read_text())
    data["observations"]["deposits_total"]["value"] = "100001"
    source.write_text(json.dumps(data), encoding="utf-8")
    report = check(built)
    assert "INPUT_OR_DATA_INVALID" in codes(report)
    assert any("Totals do not tie" in item["message"] for item in report["errors"])
