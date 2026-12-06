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


def test_cli_structural_aliases_pass_without_claiming_render_completion(built):
    spec, tokens, output = built
    script = Path(checker.__file__)
    command = [sys.executable, str(script), str(output), "--spec", str(spec), "--tokens", str(tokens)]
    no_render = subprocess.run(command + ["--no-render"], capture_output=True, text=True, timeout=30)
    assert no_render.returncode == 0
    assert no_render.stdout == "PASS\n"
    lint_only = subprocess.run(command + ["--lint-only"], capture_output=True, text=True, timeout=30)
    assert lint_only.returncode == 0, lint_only.stdout + lint_only.stderr
    saved = json.loads((output.parent / "deck-check" / "report.json").read_text())
    assert saved["status"] == "STRUCTURAL_ONLY" and saved["visual_review_required"]


def test_checker_catches_corrupt_source_total(built):
    spec, _, _ = built
    source = spec.parent / "source.json"
    data = json.loads(source.read_text())
    data["observations"]["deposits_total"]["value"] = "100001"
    source.write_text(json.dumps(data), encoding="utf-8")
    report = check(built)
    assert "INPUT_OR_DATA_INVALID" in codes(report)
    assert any("Totals do not tie" in item["message"] for item in report["errors"])


# --- Review additions: anti-patterns the checker claimed but did not catch ---------------------

from copy import deepcopy

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR

from deck_core import DeckError, read_json

A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
C_NS = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
FIXTURES = Path(__file__).resolve().parent / "fixtures"


def _background_gradient(deck):
    deck.slides[0].background.fill.gradient()


def _chart_gradient(deck):
    shape(deck, "chart").chart.series[0].marker.format.fill.gradient()


def _chart_shadow(deck):
    properties = shape(deck, "chart").chart.series[0]._element.find(C_NS + "spPr")
    effects = etree.SubElement(properties, A_NS + "effectLst")
    etree.SubElement(effects, A_NS + "outerShdw", blurRad="50800", dist="38100")


def _off_font(deck):
    for run in shape(deck, "title").text_frame.paragraphs[0].runs:
        run.font.name = "Comic Sans MS"


def _inherited_font(deck):
    run = shape(deck, "title").text_frame.paragraphs[0].runs[0]
    properties = run._r.find(A_NS + "rPr")
    properties.remove(properties.find(A_NS + "latin"))


def _off_palette_text(deck):
    shape(deck, "title").text_frame.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF, 0x00, 0xFF)


def _off_palette_series(deck):
    shape(deck, "chart").chart.series[0].format.line.color.rgb = RGBColor(0xFF, 0x00, 0xFF)


def _gridlines(deck):
    shape(deck, "chart").chart.value_axis.has_major_gridlines = True


def _truncated_bar_axis(deck):
    shape(deck, "peer_chart", 2).chart.value_axis.minimum_scale = 0.025


def _log_axis(deck):
    scaling = shape(deck, "peer_chart", 2).chart._chartSpace.find(f".//{C_NS}valAx/{C_NS}scaling")
    scaling.insert(0, etree.Element(C_NS + "logBase", val="10"))


def _table_grid(deck):
    for row in shape(deck, "table", 1).table.rows:
        for cell in row.cells:
            line = cell._tc.find(A_NS + "tcPr").find(A_NS + "lnB")
            for child in list(line):
                line.remove(child)
            fill = etree.SubElement(line, A_NS + "solidFill")
            etree.SubElement(fill, A_NS + "srgbClr", val="182C3C")


def _legend(deck):
    shape(deck, "chart").chart.has_legend = True


def _secondary_axis(deck):
    plot_area = shape(deck, "chart").chart._chartSpace.find(f".//{C_NS}plotArea")
    extra = deepcopy(plot_area.find(C_NS + "valAx"))
    extra.find(C_NS + "axId").set("val", "999")
    plot_area.append(extra)


def _hidden_slide(deck):
    deck.slides[0]._element.set("show", "0")


def _centred_vertically(deck):
    shape(deck, "takeaway").text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE


def _card(deck):
    target = shape(deck, "takeaway")
    target.fill.solid()
    target.fill.fore_color.rgb = RGBColor(0xEC, 0xF1, 0xF3)


def _outlined_box(deck):
    target = shape(deck, "takeaway")
    target.line.color.rgb = RGBColor(0x18, 0x2C, 0x3C)
    target.line.width = Pt(2)


def _icon(deck):
    deck.slides[0].shapes.add_shape(MSO_SHAPE.STAR_5_POINT, Inches(8.5), Inches(3), Inches(0.5), Inches(0.5))


def _smoothed(deck):
    shape(deck, "chart").chart.series[0].smooth = True


def _unsigned_bars(deck):
    for series in shape(deck, "peer_chart", 2).chart._chartSpace.iter(C_NS + "ser"):
        series.remove(series.find(C_NS + "invertIfNegative"))


def _swapped_focus(deck):
    points = list(shape(deck, "peer_chart", 2).chart._chartSpace.iter(C_NS + "dPt"))
    first, second = (point.find(f"{C_NS}spPr/{A_NS}solidFill/{A_NS}srgbClr") for point in points[:2])
    first_value, second_value = first.get("val"), second.get("val")
    assert first_value != second_value
    first.set("val", second_value)
    second.set("val", first_value)


def _labels_removed(deck):
    shape(deck, "chart").chart.plots[0].has_data_labels = False


def _cell_order_broken(deck):
    properties = shape(deck, "table", 1).table.cell(0, 0)._tc.find(A_NS + "tcPr")
    properties.append(properties.find(A_NS + "lnL"))


def _paragraph_order_broken(deck):
    properties = shape(deck, "title").text_frame.paragraphs[0]._p.find(A_NS + "pPr")
    properties.insert(0, properties.find(A_NS + "buNone"))


def _pattern_fill(deck):
    shape(deck, "takeaway").fill.patterned()


def _picture_fill(deck):
    properties = shape(deck, "takeaway")._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}spPr")
    for child in properties.findall(A_NS + "noFill"):
        properties.remove(child)
    properties.append(etree.Element(A_NS + "blipFill"))


def _grow_to_fit(deck):
    shape(deck, "takeaway").text_frame.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT


@pytest.mark.parametrize("mutate,expected", [
    (_pattern_fill, "PATTERN_FILL"), (_picture_fill, "PICTURE_FILL"), (_grow_to_fit, "AUTOFIT_EXPAND"),
    (_background_gradient, "BACKGROUND_FILL"), (_chart_gradient, "GRADIENT"), (_chart_shadow, "SHADOW"),
    (_off_font, "OFF_TOKEN_FONT"), (_inherited_font, "OFF_TOKEN_FONT"),
    (_off_palette_text, "OFF_PALETTE_COLOR"), (_off_palette_series, "OFF_PALETTE_COLOR"),
    (_gridlines, "CHART_STYLE"), (_truncated_bar_axis, "AXIS_SCALE_MISMATCH"), (_log_axis, "AXIS_SCALE_MISMATCH"),
    (_table_grid, "TABLE_BORDER"), (_legend, "CHART_STYLE"), (_secondary_axis, "CHART_AXIS_MISMATCH"),
    (_hidden_slide, "HIDDEN_SLIDE"), (_centred_vertically, "TEXT_ANCHOR"), (_card, "TEXT_BOX_STYLE"),
    (_outlined_box, "TEXT_BOX_STYLE"), (_icon, "UNEXPECTED_OBJECT"), (_smoothed, "CHART_STYLE"),
    (_unsigned_bars, "CHART_STYLE"), (_swapped_focus, "CHART_STYLE"), (_labels_removed, "CHART_LABEL_MISMATCH"),
    (_cell_order_broken, "OOXML_ORDER"), (_paragraph_order_broken, "OOXML_ORDER"),
], ids=lambda value: value.__name__.strip("_") if callable(value) else value)
def test_style_and_structure_anti_patterns_are_caught(built, mutate, expected):
    save_change(built, mutate)
    report = check(built)
    assert not report["passed"]
    assert expected in codes(report), report["errors"]
    assert "BUILD_HASH_MISMATCH" not in codes(report)


def build_fixture(bundle, name):
    spec, tokens, output = bundle(spec=read_json(FIXTURES / name))
    build_deck(spec, output, tokens_path=tokens)
    return spec, tokens, output


def test_prose_deck_fixture_fails_composition_check(bundle):
    report = check(build_fixture(bundle, "negative_prose_deck.json"))
    assert "REPEATED_TEXT_LAYOUT" in codes(report), report["errors"]


def test_one_summary_among_evidence_slides_is_fine(built):
    assert "REPEATED_TEXT_LAYOUT" not in codes(check(built))


def test_topic_title_fixture_fails_every_slide(bundle):
    report = check(build_fixture(bundle, "negative_topic_titles.json"))
    flagged = {item["slide"] for item in report["errors"] if item["code"] == "NON_ACTION_TITLE"}
    assert flagged == {1, 2, 3}, report["errors"]


@pytest.mark.parametrize("title", ["Margin rises as assets reprice", "CNB funding costs fall below the peer median",
                                   "Deposit outflows slow after pricing changes", "Liquidity coverage holds above the internal limit"])
def test_action_titles_are_not_flagged(built, title):
    save_change(built, lambda deck: setattr(shape(deck, "title").text_frame.paragraphs[0].runs[0], "text", title))
    assert "NON_ACTION_TITLE" not in codes(check(built))


@pytest.mark.parametrize("fixture", ["negative_fte_undisclosed.json", "negative_number_format.json"])
def test_unbuildable_fixtures_fail_the_build(bundle, fixture):
    spec, tokens, output = bundle(spec=read_json(FIXTURES / fixture))
    with pytest.raises(DeckError):
        build_deck(spec, output, tokens_path=tokens)
    assert not output.exists()


def test_rich_deck_mutations_on_new_objects(bundle, rich):
    source, spec = rich
    target = bundle(source=source, spec=spec)
    build_deck(target[0], target[2], tokens_path=target[1])
    assert check(target)["passed"]

    def mutate(deck):
        # A heavy rule reads as a banner, and a revealed secondary scale invites misreading.
        next(s for s in deck.slides[1].shapes if s.name == "ppt-decks:rule_kpi_1").line.width = Pt(6)
        combo = next(s.chart for s in deck.slides[2].shapes if s.has_chart)
        combo._chartSpace.findall(f".//{C_NS}valAx")[1].find(f"{C_NS}scaling/{C_NS}min").set("val", "0")
        bridge = next(s.chart for s in deck.slides[5].shapes if s.has_chart)
        bridge._chartSpace.find(f".//{C_NS}valAx/{C_NS}scaling/{C_NS}min").set("val", "0.0319")
    save_change(target, mutate)
    report = check(target)
    assert {"RULE_STYLE", "AXIS_SCALE_MISMATCH"} <= codes(report), report["errors"]
    assert {item["slide"] for item in report["errors"] if item["code"] == "AXIS_SCALE_MISMATCH"} == {3, 6}


# --- Manual PowerPoint export and portable reports ---------------------------------------------

def export_pngs(directory, count, size=(1440, 1080), pattern="Slide{}.PNG"):
    directory.mkdir(parents=True, exist_ok=True)
    for index in range(1, count + 1):
        Image.new("RGB", size, "white").save(directory / pattern.format(index), format="PNG")
    return directory


def test_manual_powerpoint_export_is_accepted_and_labelled(built, tmp_path):
    spec, tokens, output = built
    exported = export_pngs(tmp_path / "exported", 3)
    report = checker.check_deck(output, spec, tokens_path=tokens, render=False, rendered_dir=exported)
    assert report["passed"], report["errors"]
    assert report["status"] == "PASSED_MANUAL_RENDER"
    assert report["render"]["renderer"] == "manual-powerpoint-export"
    assert "MANUAL_RENDER" in {item["code"] for item in report["warnings"]}


@pytest.mark.parametrize("problem", ["missing", "ratio", "small", "stale", "extra"])
def test_manual_export_must_be_complete_current_and_the_right_shape(built, tmp_path, problem):
    import os
    spec, tokens, output = built
    exported = export_pngs(tmp_path / "exported", 2 if problem == "missing" else 3,
                           (1920, 1080) if problem == "ratio" else (640, 480) if problem == "small" else (1440, 1080))
    if problem == "stale":
        old = output.stat().st_mtime - 3600
        os.utime(exported / "Slide2.PNG", (old, old))
    if problem == "extra":
        Image.new("RGB", (1440, 1080), "white").save(exported / "slide-002.png")
    report = checker.check_deck(output, spec, tokens_path=tokens, render=False, rendered_dir=exported)
    assert report["status"] == "FAILED" and "RENDER_FAILED" in codes(report)


def test_cli_accepts_rendered_dir(built, tmp_path):
    spec, tokens, output = built
    exported = export_pngs(tmp_path / "exported", 3)
    result = subprocess.run([sys.executable, checker.__file__, str(output), "--spec", str(spec), "--tokens", str(tokens),
                             "--rendered-dir", str(exported)], capture_output=True, text=True, timeout=30)
    assert result.returncode == 0, result.stdout + result.stderr
    assert result.stdout == "PASS\n"
    saved = json.loads((output.parent / "deck-check" / "report.json").read_text())
    assert saved["status"] == "PASSED_MANUAL_RENDER"


def test_saved_report_carries_no_absolute_paths(built, tmp_path):
    spec, tokens, output = built
    exported = export_pngs(tmp_path / "exported", 3)
    report = checker.check_deck(output, spec, tokens_path=tokens, render=False, rendered_dir=exported)
    saved_text = Path(report["report_path"]).read_text(encoding="utf-8")
    saved = json.loads(saved_text)
    assert str(tmp_path) not in saved_text and str(Path.home()) not in saved_text
    assert saved["pptx"] == "../deck.pptx" and saved["spec"] == "../spec.json"
    assert saved["render"]["slides"][0].endswith("exported/Slide1.PNG")
    assert str(tmp_path) not in Path(report["report_path"]).with_suffix(".md").read_text(encoding="utf-8")
