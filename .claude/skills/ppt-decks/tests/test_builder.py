"""Saved OOXML behavior: dimensions, editable evidence, and template preservation."""
import json
from pathlib import Path
from zipfile import ZipFile

import pytest
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Inches

from deck_builder import build_deck
from deck_core import Data, DeckError, compile_deck, sha256


@pytest.mark.parametrize("ratio,width", [("4:3", 10), ("16:9", 13.333)])
def test_dimensions_native_objects_and_embedded_workbooks(bundle, ratio, width):
    spec, tokens, output = bundle()
    manifest = build_deck(spec, output, ratio, tokens)
    deck = Presentation(output)
    assert deck.slide_width == Inches(width)
    assert deck.slide_height == Inches(7.5)
    assert len(deck.slides) == 3
    charts = [s for slide in deck.slides for s in slide.shapes if s.has_chart]
    tables = [s for slide in deck.slides for s in slide.shapes if s.has_table]
    assert len(charts) == 2 and len(tables) == 2
    assert list(charts[0].chart.series[0].values) == [0.03, 0.032]
    assert tables[0].table.cell(3, 1).text == "100,000"
    assert tables[1].table.cell(2, 1).text == "3.00%"
    assert tables[1].table.cell(3, 1).text == "2 of 4"
    assert tables[1].table.cell(4, 1).text == "3.60%"
    with ZipFile(output) as package:
        workbooks = [name for name in package.namelist() if name.startswith("ppt/embeddings/") and name.endswith(".xlsx")]
        assert len(workbooks) == 2
        assert not any(name.startswith("ppt/media/") for name in package.namelist())
    assert manifest["pptx_sha256"] == sha256(output)
    assert manifest["lineage"]["core_share"]["source_observations"] == ["core_deposits", "deposits_total"]
    for slide in deck.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                assert shape.text_frame.auto_size == MSO_AUTO_SIZE.NONE


def test_ratio_reflows_independent_slots_instead_of_scaling(spec_document, source_document, token_document):
    standard = compile_deck(spec_document, Data(source_document), token_document, "4:3")
    wide = compile_deck(spec_document, Data(source_document), token_document, "16:9")
    def obj(scene, name):
        return next(o for o in scene[0]["objects"] if o["name"] == name)
    chart_a, chart_b = obj(standard, "chart"), obj(wide, "chart")
    assert chart_a["box"][1] == chart_b["box"][1]
    assert chart_a["box"][3] == chart_b["box"][3]
    assert chart_a["box"][2] != chart_b["box"][2]
    assert obj(standard, "title")["font_size"] != obj(wide, "title")["font_size"]
    assert chart_b["box"][0] / chart_a["box"][0] != pytest.approx(13.333 / 10)


def make_template(path, *, width=10, layout_name="Bank Content"):
    deck = Presentation()
    deck.slide_width = Inches(width)
    deck.slide_height = Inches(7.5)
    deck.slide_layouts[6].name = layout_name
    deck.slides.add_slide(deck.slide_layouts[6]).shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text = "Synthetic template sample"
    deck.save(path)


def test_template_master_layout_theme_preserved_and_original_untouched(bundle, tmp_path, token_document):
    template = tmp_path / "synthetic-template.pptx"
    make_template(template)
    template_digest = sha256(template)
    token_document["style"]["layouts"]["default"] = "Bank Content"
    spec, tokens, output = bundle(tokens=token_document)
    build_deck(spec, output, tokens_path=tokens, template_path=template)
    assert sha256(template) == template_digest
    deck = Presentation(output)
    assert len(deck.slides) == 3
    assert all(slide.slide_layout.name == "Bank Content" for slide in deck.slides)
    with ZipFile(template) as before, ZipFile(output) as after:
        names = [name for name in before.namelist() if name.startswith(("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/"))]
        for name in names:
            assert after.read(name) == before.read(name), name
    assert not any("Synthetic template sample" in shape.text for slide in deck.slides for shape in slide.shapes if shape.has_text_frame)


def test_wrong_ratio_template_and_overwrite_rejected(bundle, tmp_path, token_document):
    template = tmp_path / "synthetic-template.pptx"
    make_template(template, layout_name="Blank")
    spec, tokens, output = bundle()
    with pytest.raises(DeckError, match="dimensions mismatch"):
        build_deck(spec, output, "16:9", tokens, template)
    with pytest.raises(DeckError, match="Never overwrite"):
        build_deck(spec, template, "4:3", tokens, template)


def bridge_spec(spec_document):
    spec_document["slides"] = [{
        "type": "bridge", "title": "Asset repricing lifts margin", "subtitle": "NIM bridge, FTE basis",
        "source_note": "Source: {{meta.source:text}}.",
        "bridge": {"start": "nim_prior", "changes": ["asset_repricing", "funding_drag"], "end": "nim_current", "categories": ["Prior", "Asset yield", "Funding", "Current"], "number_format": "0.00%"},
        "takeaway": "Repricing adds {{asset_repricing:bps0}} and funding costs absorb {{funding_drag:bps0}}"
    }]
    return spec_document


def test_bridge_is_editable_stack_and_ties(bundle, spec_document):
    spec, tokens, output = bundle(spec=bridge_spec(spec_document))
    build_deck(spec, output, tokens_path=tokens)
    deck = Presentation(output)
    chart = next(s.chart for s in deck.slides[0].shapes if s.has_chart)
    assert chart.chart_type == XL_CHART_TYPE.COLUMN_STACKED
    assert len(chart.series) == 4
    assert list(chart.series[0].values) == pytest.approx([0, 0.03, 0.032, 0])
    assert list(chart.series[3].values) == pytest.approx([0.03, 0, 0, 0.032])


def test_bridge_endpoint_mismatch_and_below_zero_rejected(bundle, spec_document, source_document):
    spec_document = bridge_spec(spec_document)
    source_document["observations"]["nim_current"]["value"] = "0.031"
    spec, tokens, output = bundle(spec=spec_document, source=source_document)
    with pytest.raises(DeckError, match="does not tie"):
        build_deck(spec, output, tokens_path=tokens)
    source_document["observations"]["funding_drag"]["value"] = "-0.05"
    source_document["observations"]["nim_current"]["value"] = "-0.017"
    spec, tokens, output = bundle(spec=spec_document, source=source_document)
    with pytest.raises(DeckError, match="below zero"):
        build_deck(spec, output, tokens_path=tokens)


def test_real_flag_requires_template_after_approval(bundle, source_document, token_document):
    source_document["synthetic"] = False
    token_document["style"].update(status="APPROVED", unresolved=[], approved_by="Synthetic test", guide_sha256="a" * 64, classification="Internal", disclaimer="Test fixture")
    spec, tokens, output = bundle(source=source_document, tokens=token_document)
    with pytest.raises(DeckError, match="require the approved CNB"):
        build_deck(spec, output, tokens_path=tokens)


def test_real_flag_accepts_only_pinned_template(bundle, tmp_path, source_document, token_document):
    # Inputs are still invented test data; this flag exercises the real-build gate.
    source_document["synthetic"] = False
    approved = tmp_path / "approved-synthetic-template.pptx"
    unapproved = tmp_path / "unapproved-synthetic-template.pptx"
    make_template(approved, layout_name="Blank")
    make_template(unapproved, layout_name="Blank")
    different = Presentation(unapproved)
    different.core_properties.subject = "Different synthetic template"
    different.save(unapproved)
    token_document["style"].update(status="APPROVED", unresolved=[], approved_by="Synthetic test", guide_sha256="a" * 64, classification="Internal", disclaimer="Test fixture", approved_template_sha256={"4:3": sha256(approved), "16:9": None})
    spec, tokens, output = bundle(source=source_document, tokens=token_document)
    build_deck(spec, output, tokens_path=tokens, template_path=approved)
    assert output.is_file()
    with pytest.raises(DeckError, match="approved|hash|fingerprint"):
        build_deck(spec, output, tokens_path=tokens, template_path=unapproved)


# --- Review additions: OOXML validity and the new native objects ------------------------------

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
# ECMA-376 sequences, written out independently of the checker's own table.
PARAGRAPH_ORDER = ["lnSpc", "spcBef", "spcAft", "buClrTx", "buClr", "buSzTx", "buSzPct", "buSzPts", "buFontTx", "buFont",
                   "buNone", "buAutoNum", "buChar", "buBlip", "tabLst", "defRPr", "extLst"]
CELL_ORDER = ["lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D", "noFill", "solidFill", "gradFill", "blipFill",
              "pattFill", "grpFill", "headers", "extLst"]
BAR_SERIES_ORDER = ["idx", "order", "tx", "spPr", "invertIfNegative", "pictureOptions", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "shape", "extLst"]
LINE_SERIES_ORDER = ["idx", "order", "tx", "spPr", "marker", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "smooth", "extLst"]
LABELS_ORDER = ["dLbl", "delete", "numFmt", "spPr", "txPr", "dLblPos", "showLegendKey", "showVal", "showCatName", "showSerName",
                "showPercent", "showBubbleSize", "separator", "showLeaderLines", "leaderLines", "extLst"]


def in_order(element, sequence):
    names = [child.tag.split("}")[1] for child in element]
    assert all(name in sequence for name in names), names
    positions = [sequence.index(name) for name in names]
    return positions == sorted(positions)


@pytest.fixture
def rich_deck(bundle, rich):
    source, spec = rich
    spec_path, tokens, output = bundle(source=source, spec=spec)
    build_deck(spec_path, output, tokens_path=tokens)
    return spec_path, tokens, output


def chart_named(deck, slide, name):
    return next(s.chart for s in deck.slides[slide].shapes if s.name == "ppt-decks:" + name)


def test_every_paragraph_and_table_cell_is_schema_ordered(rich_deck):
    """PowerPoint repairs or rejects out-of-order children; LibreOffice hides the problem."""
    deck = Presentation(rich_deck[2])
    paragraphs = cells = 0
    for slide in deck.slides:
        for element in slide._element.iter(A + "pPr"):
            assert in_order(element, PARAGRAPH_ORDER), [c.tag for c in element]
            paragraphs += 1
        for element in slide._element.iter(A + "tcPr"):
            assert in_order(element, CELL_ORDER), [c.tag for c in element]
            cells += 1
    assert paragraphs > 40 and cells >= 16


def test_chart_parts_are_schema_ordered(rich_deck):
    deck = Presentation(rich_deck[2])
    charts = [shape.chart for slide in deck.slides for shape in slide.shapes if shape.has_chart]
    assert len(charts) == 6
    for chart in charts:
        root = chart._chartSpace
        # Chart groups first, then axes (which may interleave), then anything else.
        ranks = [0 if name == "layout" else 1 if name.endswith("Chart") else 2 if name.endswith("Ax") else 3
                 for name in (child.tag.split("}")[1] for child in root.find(f".//{C}plotArea"))]
        assert ranks == sorted(ranks)
        for series in root.iter(C + "ser"):
            parent = series.getparent().tag.split("}")[1]
            assert in_order(series, BAR_SERIES_ORDER if parent == "barChart" else LINE_SERIES_ORDER), parent
        for labels in root.iter(C + "dLbls"):
            assert in_order(labels, LABELS_ORDER)


def test_text_is_styled_at_run_level_without_trailing_space(rich_deck, token_document):
    deck = Presentation(rich_deck[2])
    runs = 0
    for slide in deck.slides:
        for run in slide._element.iter(A + "r"):
            properties = run.find(A + "rPr")
            assert properties is not None and properties.get("sz") and properties.find(A + "latin").get("typeface") == token_document["font"]["family"]
            assert properties.find(A + "solidFill") is not None
            runs += 1
        for shape in slide.shapes:
            if shape.has_text_frame:
                assert shape.text_frame.paragraphs[-1].space_after.pt == 0
    assert runs > 40
    # A blank spacer line carries its own size instead of the theme default.
    takeaway = next(s for s in deck.slides[2].shapes if s.name == "ppt-decks:takeaway")
    assert takeaway.text_frame.paragraphs[0].runs[0].font.size.pt == token_document["ratios"]["4:3"]["type"]["takeaway"]


def test_negative_bars_keep_their_sign_in_every_renderer(rich_deck):
    deck = Presentation(rich_deck[2])
    chart = chart_named(deck, 3, "chart")
    assert list(chart.series[0].values) == pytest.approx([-0.021, 0.008, 0.015])
    for other in (chart, chart_named(deck, 2, "chart"), chart_named(deck, 4, "chart_left"), chart_named(deck, 5, "bridge"), chart_named(deck, 6, "peer_chart")):
        for series in other._chartSpace.iter(C + "ser"):
            if series.getparent().tag == C + "barChart":
                assert series.find(C + "invertIfNegative").get("val") == "0"
        for point in other._chartSpace.iter(C + "dPt"):
            assert point.find(C + "invertIfNegative").get("val") == "0"
    category_axis = chart._chartSpace.find(f".//{C}catAx")
    assert category_axis.find(C + "tickLblPos").get("val") == "low"
    assert float(chart._chartSpace.find(f".//{C}valAx/{C}scaling/{C}min").get("val")) < -0.021


def test_combo_is_one_editable_chart_with_a_hidden_secondary_scale(rich_deck):
    deck = Presentation(rich_deck[2])
    chart = chart_named(deck, 2, "chart")
    assert [type(plot).__name__ for plot in chart.plots] == ["BarPlot", "LinePlot"]
    assert list(chart.plots[0].series[0].values) == [675, 702]
    assert list(chart.plots[1].series[0].values) == pytest.approx([0.03, 0.032])
    axes = chart._chartSpace.findall(f".//{C}valAx")
    assert len(axes) == 2
    for axis in axes:
        # Kept, not deleted: a deleted secondary axis moves the line onto the dollar scale in LibreOffice.
        assert axis.find(C + "delete").get("val") == "0" and axis.find(C + "tickLblPos").get("val") == "none"
    assert axes[1].find(C + "crosses").get("val") == "max" and axes[1].find(C + "numFmt").get("formatCode") == "0.00%"
    assert all(plot.has_data_labels for plot in chart.plots)
    formulas = [node.text for node in chart._chartSpace.iter(C + "f")]
    assert formulas == ["Sheet1!$B$1", "Sheet1!$A$2:$A$3", "Sheet1!$B$2:$B$3", "Sheet1!$C$1", "Sheet1!$A$2:$A$3", "Sheet1!$C$2:$C$3"]
    with ZipFile(rich_deck[2]) as package:
        assert len([n for n in package.namelist() if n.startswith("ppt/embeddings/") and n.endswith(".xlsx")]) == 6
        assert not any(n.startswith("ppt/media/") for n in package.namelist())


def test_lines_have_markers_masked_labels_and_no_duplicate_axis(rich_deck):
    deck = Presentation(rich_deck[2])
    chart = chart_named(deck, 4, "chart_right")
    assert chart.chart_type == XL_CHART_TYPE.LINE_MARKERS
    labels = chart._chartSpace.find(f".//{C}lineChart/{C}dLbls")
    assert labels.find(f"{C}spPr/{A}solidFill/{A}srgbClr").get("val") == "FFFFFF"
    assert chart._chartSpace.find(f".//{C}valAx/{C}tickLblPos").get("val") == "none"
    assert chart._chartSpace.find(f".//{C}catAx/{C}txPr/{A}bodyPr").get("rot") == "0"
    assert chart._chartSpace.find(f".//{C}ser/{C}smooth").get("val") == "0"


def test_dense_charts_use_a_light_axis_instead_of_labels(bundle, rich):
    source, spec = rich
    spec["slides"][4]["charts"][1]["series"].append({"name": "Peer", "refs": ["peer_b", "peer_a"]})
    spec_path, tokens, output = bundle(source=source, spec=spec)
    build_deck(spec_path, output, tokens_path=tokens)
    chart = chart_named(Presentation(output), 4, "chart_right")
    assert not chart.plots[0].has_data_labels and chart.has_legend
    axis = chart._chartSpace.find(f".//{C}valAx")
    assert axis.find(C + "majorGridlines") is not None and axis.find(C + "tickLblPos").get("val") == "nextTo"


def test_bridge_baseline_and_hidden_axis(rich_deck):
    chart = chart_named(Presentation(rich_deck[2]), 5, "bridge")
    axis = chart._chartSpace.find(f".//{C}valAx")
    assert float(axis.find(f"{C}scaling/{C}min").get("val")) == pytest.approx(0.025)
    assert axis.find(C + "tickLblPos").get("val") == "none"
    assert not chart.plots[0].has_data_labels


def test_rules_are_plain_thin_lines(rich_deck, token_document):
    deck = Presentation(rich_deck[2])
    rules = [shape for shape in deck.slides[1].shapes if shape.name.startswith("ppt-decks:rule_")]
    assert [shape.name.split(":")[1] for shape in rules] == ["rule_summary_2", "rule_kpi_1", "rule_kpi_2"]
    for shape in rules:
        assert shape.height == 0 and shape.line.width.pt == token_document["spacing"]["rule_pt"]
        assert shape._element.find(P + "style") is None  # no theme effect or accent reference


def test_table_total_row_alignment_and_borders(rich_deck):
    table = next(s.table for s in Presentation(rich_deck[2]).slides[8].shapes if s.has_table)
    last = len(table.rows) - 1
    for row_index, row in enumerate(table.rows):
        for column, cell in enumerate(row.cells):
            properties = cell._tc.find(A + "tcPr")
            top = properties.find(A + "lnT")
            assert (top.find(A + "solidFill") is not None) == (row_index == last)
            assert all(properties.find(A + edge).find(A + "noFill") is not None for edge in ("lnL", "lnR", "lnB"))
            run = cell.text_frame.paragraphs[0].runs[0]
            assert run.font.bold == (row_index in (0, last))
            assert (cell.text_frame.paragraphs[0].alignment == PP_ALIGN.RIGHT) == (column == 1)


@pytest.mark.parametrize("ratio", ["4:3", "16:9"])
def test_rich_deck_passes_structural_check_in_both_ratios(bundle, rich, ratio):
    import check_deck as checker
    source, spec = rich
    spec_path, tokens, output = bundle(source=source, spec=spec)
    build_deck(spec_path, output, ratio, tokens)
    report = checker.check_deck(output, spec_path, tokens_path=tokens, render=False)
    assert report["passed"], report["errors"]
    assert report["ratio"] == ratio


def test_potx_master_gets_an_actionable_message(bundle, tmp_path):
    import io
    template = tmp_path / "synthetic-template.pptx"
    make_template(template, layout_name="Blank")
    potx = tmp_path / "synthetic-template.potx"
    buffer = io.BytesIO()
    with ZipFile(template) as source, ZipFile(buffer, "w") as target:
        for item in source.infolist():
            blob = source.read(item.filename)
            if item.filename == "[Content_Types].xml":
                blob = blob.replace(b"presentationml.presentation.main+xml", b"presentationml.template.main+xml")
            target.writestr(item, blob)
    potx.write_bytes(buffer.getvalue())
    spec, tokens, output = bundle()
    with pytest.raises(DeckError, match="Save As"):
        build_deck(spec, output, tokens_path=tokens, template_path=potx)


def test_document_properties_carry_no_personal_names(rich_deck):
    properties = Presentation(rich_deck[2]).core_properties
    assert properties.author == "" and properties.last_modified_by == ""
    with ZipFile(rich_deck[2]) as package:
        assert b"Steve Canny" not in package.read("docProps/core.xml")
