"""Saved OOXML behavior: dimensions, editable evidence, and template preservation."""
import json
from pathlib import Path
from zipfile import ZipFile

import pytest
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import MSO_AUTO_SIZE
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
