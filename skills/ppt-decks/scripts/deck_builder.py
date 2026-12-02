"""Build editable financial decks from a source-bound JSON specification."""
from __future__ import annotations

import argparse
import json
import os
import tempfile
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.chart.datalabel import DataLabels
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_DATA_LABEL_POSITION, XL_LEGEND_POSITION, XL_TICK_MARK
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from deck_core import DEFAULT_TOKENS, DeckError, compile_deck, load_bundle, sha256


def color(hex_string):
    return RGBColor.from_string(hex_string)


def style_text_frame(frame, text, size, tokens, *, bold=False, ink="ink", align=PP_ALIGN.LEFT):
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.vertical_anchor = MSO_ANCHOR.TOP
    pad = Inches(tokens["spacing"]["text_padding"])
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = pad
    for i, line in enumerate(text.split("\n")):
        paragraph = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        paragraph.text = line
        paragraph.alignment = align
        paragraph.space_before = Pt(0)
        paragraph.space_after = Pt(tokens["spacing"]["paragraph_after_pt"])
        paragraph.line_spacing = 1.08
        paragraph.font.name = tokens["font"]["family"]
        paragraph.font.size = Pt(size)
        paragraph.font.bold = bold
        paragraph.font.color.rgb = color(tokens["palette"][ink])
        # Explicitly disable inherited bullet defaults from a corporate theme.
        ppr = paragraph._p.get_or_add_pPr()
        for tag in ("a:buChar", "a:buAutoNum", "a:buBlip"):
            for child in list(ppr):
                if child.tag == OxmlElement(tag).tag:
                    ppr.remove(child)
        ppr.append(OxmlElement("a:buNone"))


def add_text(slide, obj, tokens):
    shape = slide.shapes.add_textbox(*(Inches(v) for v in obj["box"]))
    shape.name = "ppt-decks:" + obj["name"]
    role = obj["role"]
    style_text_frame(shape.text_frame, obj["text"], obj["font_size"], tokens,
                     bold=role in ("title", "cover", "section"),
                     ink="muted" if role in ("note", "chart") else "ink",
                     align=PP_ALIGN.RIGHT if obj["name"] == "page" else PP_ALIGN.LEFT)
    return shape


def add_table(slide, obj, tokens):
    rows = obj["rows"]
    shape = slide.shapes.add_table(len(rows), len(rows[0]), *(Inches(v) for v in obj["box"]))
    shape.name = "ppt-decks:" + obj["name"]
    table = shape.table
    table.first_row = False
    table.horz_banding = False
    for i, width in enumerate(obj["widths"]):
        table.columns[i].width = Inches(obj["box"][2] * width)
    for row_index, row in enumerate(rows):
        table.rows[row_index].height = Inches(tokens["table"]["row_height"])
        for column, value in enumerate(row):
            cell = table.cell(row_index, column)
            cell.fill.solid()
            palette_key = tokens["table"]["header_fill"] if row_index == 0 else tokens["table"]["alternate_fill"] if row_index % 2 == 0 else tokens["table"]["body_fill"]
            cell.fill.fore_color.rgb = color(tokens["palette"][palette_key])
            style_text_frame(cell.text_frame, value, obj["font_size"], tokens,
                             bold=row_index == 0,
                             ink=tokens["table"]["header_text"] if row_index == 0 else "ink",
                             align=PP_ALIGN.LEFT if column == 0 else PP_ALIGN.RIGHT)
            cell.margin_left = cell.margin_right = Inches(0.1)
            cell.margin_top = cell.margin_bottom = Inches(0.08)
            # Avoid Office theme-driven thick borders; whitespace separates rows.
            tcpr = cell._tc.get_or_add_tcPr()
            for edge in ("lnL", "lnR", "lnT", "lnB"):
                existing = tcpr.find(OxmlElement("a:" + edge).tag)
                if existing is not None:
                    tcpr.remove(existing)
                line = OxmlElement("a:" + edge)
                line.append(OxmlElement("a:noFill"))
                tcpr.append(line)
    return shape


def add_chart(slide, obj, tokens):
    data = CategoryChartData()
    data.categories = obj["categories"]
    for series in obj["series"]:
        data.add_series(series["name"], series["values"], number_format=obj["number_format"])
    kinds = {"line": XL_CHART_TYPE.LINE, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
             "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
             "stacked_column": XL_CHART_TYPE.COLUMN_STACKED, "bridge": XL_CHART_TYPE.COLUMN_STACKED}
    shape = slide.shapes.add_chart(kinds[obj["chart_kind"]], *(Inches(v) for v in obj["box"]), data)
    shape.name = "ppt-decks:" + obj["name"]
    chart = shape.chart
    chart.has_title = False
    chart.font.name = tokens["font"]["family"]
    chart.font.size = Pt(obj["font_size"])
    chart.font.color.rgb = color(tokens["palette"]["muted"])
    is_bridge = obj["chart_kind"] == "bridge"
    chart.has_legend = len(obj["series"]) > 1 and not is_bridge
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.name = tokens["font"]["family"]
        chart.legend.font.size = Pt(obj["font_size"])
    for axis in (chart.category_axis, chart.value_axis):
        axis.tick_labels.font.name = tokens["font"]["family"]
        axis.tick_labels.font.size = Pt(obj["font_size"])
        axis.tick_labels.font.color.rgb = color(tokens["palette"]["muted"])
        axis.major_tick_mark = XL_TICK_MARK.NONE
        axis.minor_tick_mark = XL_TICK_MARK.NONE
        axis.format.line.fill.background()
        axis.has_major_gridlines = False
    chart.value_axis.tick_labels.number_format = obj["number_format"]
    chart.value_axis.tick_labels.number_format_is_linked = False
    if obj["chart_kind"] != "line":
        chart.value_axis.minimum_scale = min(0, min(v for s in obj["series"] for v in s["values"]))
    if obj["chart_kind"] == "bar":
        chart.category_axis.reverse_order = True
        # Direct labels provide exact values. A second set of axis values adds
        # clutter and can collide in the narrow 4:3 peer-comparison layout.
        chart.value_axis.visible = False
    plot = chart.plots[0]
    if hasattr(plot, "gap_width"):
        plot.gap_width = tokens["chart"]["gap_width"]
    if obj["chart_kind"] in ("bridge", "stacked_column"):
        plot.overlap = 100
    plot.has_data_labels = not is_bridge
    if not is_bridge:
        labels = plot.data_labels
        labels.font.name = tokens["font"]["family"]
        labels.font.size = Pt(obj["font_size"])
        labels.font.color.rgb = color(tokens["palette"]["ink"])
        labels.number_format = obj["number_format"]
        labels.number_format_is_linked = False
        labels.position = XL_DATA_LABEL_POSITION.ABOVE if obj["chart_kind"] == "line" else XL_DATA_LABEL_POSITION.OUTSIDE_END if obj["chart_kind"] in ("bar", "column") else XL_DATA_LABEL_POSITION.CENTER
    palette = tokens["palette"]
    for index, series in enumerate(chart.series):
        shade = ["accent", "comparison", "negative"][index % 3]
        if is_bridge:
            shade = ["background", "accent", "negative", "ink"][index]
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = color(palette[shade])
        series.format.line.color.rgb = color(palette[shade])
        series.format.line.width = Pt(tokens["chart"]["line_width_pt"] if obj["chart_kind"] == "line" else 0)
        if is_bridge and index == 0:
            series.format.fill.background()
            series.format.line.fill.background()
        if obj["chart_kind"] == "stacked_column":
            # Match foreground contrast to each series fill. Values stay native
            # data labels, linked to chart data rather than custom text.
            rgb = [int(palette[shade][i:i + 2], 16) / 255 for i in (0, 2, 4)]
            luminance = sum(c * w for c, w in zip(rgb, (0.2126, 0.7152, 0.0722)))
            series_labels = DataLabels(series._element.get_or_add_dLbls())
            series_labels.show_value = True
            series_labels.number_format = obj["number_format"]
            series_labels.number_format_is_linked = False
            series_labels.position = XL_DATA_LABEL_POSITION.CENTER
            series_labels.font.color.rgb = color(palette["background"] if luminance < 0.5 else palette["ink"])
            series_labels.font.name = tokens["font"]["family"]
            series_labels.font.size = Pt(obj["font_size"])
        if obj.get("highlight"):
            for category, point in zip(obj["categories"], series.points):
                point.format.fill.solid()
                point.format.fill.fore_color.rgb = color(palette["accent"] if category == obj["highlight"] else palette["comparison"])
                point.format.line.fill.background()
    return shape


def build_deck(spec_path, output_path, ratio="4:3", tokens_path=None, template_path=None):
    spec_path, output_path = Path(spec_path).resolve(), Path(output_path).resolve()
    tokens_path = Path(tokens_path or DEFAULT_TOKENS).resolve()
    spec, data, tokens, data_path = load_bundle(spec_path, tokens_path)
    scene = compile_deck(spec, data, tokens, ratio)
    grid = tokens["ratios"][ratio]
    template = template_path or os.environ.get(tokens["style"]["template_env"][ratio])
    if not data.document["synthetic"] and not template:
        raise DeckError("Corporate builds require the approved CNB master/template")
    if template:
        template = Path(template).expanduser().resolve()
        if template == output_path:
            raise DeckError("Never overwrite the corporate template")
        repo_root = Path(__file__).resolve().parents[3]
        if output_path.is_relative_to(repo_root) and not output_path.is_relative_to(repo_root / "corporate-local"):
            raise DeckError("Template-derived decks must stay outside the portable repo or under ignored corporate-local/")
        if not data.document["synthetic"] and sha256(template) != tokens["style"].get("approved_template_sha256", {}).get(ratio):
            raise DeckError("Template hash differs from the approved CNB master for this ratio")
        presentation = Presentation(str(template))
        if abs(presentation.slide_width / 914400 - grid["width"]) > 0.002 or abs(presentation.slide_height / 914400 - grid["height"]) > 0.002:
            raise DeckError("Template ratio/dimensions mismatch; supply an approved template for this ratio. Slides are never stretched.")
        # Remove source/sample slides from the OUTPUT only; preserve all master/layout parts.
        for slide_id in list(presentation.slides._sldIdLst):
            presentation.part.drop_rel(slide_id.rId)
            presentation.slides._sldIdLst.remove(slide_id)
        # Sections/custom shows reference removed source slides. Do not leave
        # dangling slide IDs in the new deck's presentation-level metadata.
        for element in list(presentation.part._element.iter()):
            if element.tag.rsplit("}", 1)[-1] in ("sectionLst", "custShowLst"):
                element.getparent().remove(element)
    else:
        presentation = Presentation()
        presentation.slide_width = Inches(grid["width"])
        presentation.slide_height = Inches(grid["height"])
    layouts = [layout for master in presentation.slide_masters for layout in master.slide_layouts]
    for slide_spec in scene:
        layout_name = tokens["style"]["layouts"].get(slide_spec["type"], tokens["style"]["layouts"]["default"])
        matches = [layout for layout in layouts if layout.name == layout_name]
        if len(matches) != 1:
            raise DeckError(f"Template layout must resolve uniquely: {layout_name!r}; available {[x.name for x in layouts]}")
        if tokens["style"].get("inherited_footer"):
            inherited_text = "\n".join(shape.text for part in (matches[0], matches[0].slide_master) for shape in part.shapes if shape.has_text_frame and not shape.is_placeholder)
            required = [tokens["style"].get(key, "") for key in ("classification", "disclaimer")]
            if not all(text and text in inherited_text for text in required):
                raise DeckError("Inherited footer requires exact classification/disclaimer in static master/layout text; footer placeholders are not inherited. Use explicit footer tokens.")
        slide = presentation.slides.add_slide(matches[0])
        for placeholder in list(slide.placeholders):
            element = placeholder._element
            element.getparent().remove(element)
        if not template:
            slide.background.fill.solid()
            slide.background.fill.fore_color.rgb = color(tokens["palette"]["background"])
        for obj in slide_spec["objects"]:
            {"text": add_text, "table": add_table, "chart": add_chart}[obj["kind"]](slide, obj, tokens)
        slide.notes_slide.notes_text_frame.text = slide_spec["notes"] + "\nSource lineage: " + json.dumps({"source_file": data_path.name, "reconciliations": data.checks}, ensure_ascii=False)
    presentation.core_properties.title = spec.get("name", "Financial review")
    presentation.core_properties.subject = "Synthetic example" if data.document["synthetic"] else "Financial analysis"
    presentation.core_properties.author = ""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=output_path.parent, suffix=".pptx", delete=False) as temp:
        temp_path = Path(temp.name)
    try:
        presentation.save(str(temp_path))
        temp_path.replace(output_path)
    finally:
        temp_path.unlink(missing_ok=True)
    manifest = {"schema_version": 1, "ratio": ratio, "synthetic": data.document["synthetic"],
                "spec_sha256": sha256(spec_path), "data_sha256": sha256(data_path), "tokens_sha256": sha256(tokens_path),
                "pptx_sha256": sha256(output_path), "template_sha256": sha256(template) if template else None,
                "template_path": str(template) if template else None, "spec_path": spec_path.name,
                "data_path": data_path.name, "slides": scene, "reconciliations": data.checks,
                "lineage": {key: {"value": str(data.value(key)), "source_observations": sorted(data.leaves(key))} for key in data.cache}}
    output_path.with_suffix(".manifest.json").write_text(json.dumps(manifest, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return manifest


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("spec", type=Path)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--ratio", choices=("4:3", "16:9"), default="4:3")
    parser.add_argument("--tokens", type=Path)
    parser.add_argument("--template", type=Path)
    args = parser.parse_args()
    try:
        result = build_deck(args.spec, args.output, args.ratio, args.tokens, args.template)
        print(f"Built {args.output}: {len(result['slides'])} slides, {result['ratio']}")
        return 0
    except (DeckError, OSError, KeyError, TypeError, ValueError) as exc:
        print(f"BUILD FAILED: {exc}")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
