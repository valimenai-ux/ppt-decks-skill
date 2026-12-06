"""Build editable financial decks from a source-bound JSON specification."""
from __future__ import annotations

import argparse
import json
import os
import tempfile
from pathlib import Path

from pptx import Presentation
from pptx.chart.axis import ValueAxis
from pptx.chart.data import CategoryChartData
from pptx.chart.datalabel import DataLabels
from pptx.dml.color import RGBColor
from pptx.enum.chart import (XL_CHART_TYPE, XL_DATA_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE,
                             XL_TICK_LABEL_POSITION, XL_TICK_MARK)
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from deck_core import DEFAULT_TOKENS, DeckError, compile_deck, load_bundle, sha256

CHART_NS = ('xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"')
SECONDARY_CATEGORY_AXIS, SECONDARY_VALUE_AXIS = 50010, 50020
BULLETS = ("a:buNone", "a:buAutoNum", "a:buChar", "a:buBlip")


def color(hex_string):
    return RGBColor.from_string(hex_string)


def style_text_frame(frame, text, size, tokens, *, bold=False, ink="ink", align=PP_ALIGN.LEFT):
    """Write text with run-level character properties and schema-ordered paragraph properties.

    PowerPoint validates element order, and run-level properties are the form every
    consumer honours. Do not append children to a:pPr by hand.
    """
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.vertical_anchor = MSO_ANCHOR.TOP
    pad = Inches(tokens["spacing"]["text_padding"])
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = pad
    lines = text.split("\n")
    for i, line in enumerate(lines):
        paragraph = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        paragraph.text = line
        paragraph.alignment = align
        paragraph.space_before = Pt(0)
        # Space only between paragraphs. Trailing space counts toward the text
        # height PowerPoint reports and would eat the box's margin for nothing.
        paragraph.space_after = Pt(tokens["spacing"]["paragraph_after_pt"] if i < len(lines) - 1 else 0)
        paragraph.line_spacing = 1.08
        # Explicitly disable inherited bullet defaults from a corporate theme.
        # The bullet group precedes tabLst/defRPr in CT_TextParagraphProperties.
        ppr = paragraph._p.get_or_add_pPr()
        for child in list(ppr):
            if child.tag in {qn(tag) for tag in BULLETS}:
                ppr.remove(child)
        ppr.insert_element_before(OxmlElement("a:buNone"), "a:tabLst", "a:defRPr", "a:extLst")
        fonts = [run.font for run in paragraph.runs]
        if not fonts:
            # An empty spacer line still needs a size, or it takes the theme default.
            end = paragraph._p.find(qn("a:endParaRPr"))
            if end is None:
                end = OxmlElement("a:endParaRPr")
                paragraph._p.append(end)
            end.set("sz", str(int(round(size * 100))))
        for font in fonts:
            font.name = tokens["font"]["family"]
            font.size = Pt(size)
            font.bold = bold
            font.color.rgb = color(tokens["palette"][ink])


def add_text(slide, obj, tokens):
    shape = slide.shapes.add_textbox(*(Inches(v) for v in obj["box"]))
    shape.name = "ppt-decks:" + obj["name"]
    role = obj["role"]
    style_text_frame(shape.text_frame, obj["text"], obj["font_size"], tokens,
                     bold=obj.get("bold", role in ("title", "cover", "section")),
                     ink=obj.get("ink", "muted" if role in ("note", "chart") else "ink"),
                     align=PP_ALIGN.RIGHT if obj["name"] == "page" else PP_ALIGN.LEFT)
    return shape


def add_rule(slide, obj, tokens):
    """A thin horizontal rule that separates findings; never a banner or a box."""
    x, y, width, _ = obj["box"]
    shape = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y), Inches(x + width), Inches(y))
    shape.name = "ppt-decks:" + obj["name"]
    shape.line.color.rgb = color(tokens["palette"]["rule"])
    shape.line.width = Pt(tokens["spacing"]["rule_pt"])
    # The default connector style references theme line/effect slots; a
    # corporate theme could turn that into a shadow or an accent colour.
    style = shape._element.find(qn("p:style"))
    if style is not None:
        shape._element.remove(style)
    return shape


def add_table(slide, obj, tokens):
    rows = obj["rows"]
    shape = slide.shapes.add_table(len(rows), len(rows[0]), *(Inches(v) for v in obj["box"]))
    shape.name = "ppt-decks:" + obj["name"]
    table = shape.table
    table.first_row = False
    table.horz_banding = False
    palette, settings = tokens["palette"], tokens["table"]
    for i, width in enumerate(obj["widths"]):
        table.columns[i].width = Inches(obj["box"][2] * width)
    total_index = len(rows) - 1 if obj.get("total_row") else None
    for row_index, row in enumerate(rows):
        table.rows[row_index].height = Inches(settings["row_height"])
        for column, value in enumerate(row):
            cell = table.cell(row_index, column)
            cell.margin_left = cell.margin_right = Inches(0.1)
            cell.margin_top = cell.margin_bottom = Inches(0.08)
            # Borders first, fill second: CT_TableCellProperties is an ordered
            # sequence and PowerPoint rejects a fill that precedes the lines.
            # Whitespace separates rows; only a total row carries a rule.
            tcpr = cell._tc.get_or_add_tcPr()
            for child in list(tcpr):
                tcpr.remove(child)
            for edge in ("lnL", "lnR", "lnT", "lnB"):
                line = OxmlElement("a:" + edge)
                if edge == "lnT" and row_index == total_index:
                    line.set("w", str(int(Pt(settings.get("total_rule_pt", 1.0)))))
                    fill = OxmlElement("a:solidFill")
                    rgb = OxmlElement("a:srgbClr")
                    rgb.set("val", palette["ink"])
                    fill.append(rgb)
                    line.append(fill)
                else:
                    line.append(OxmlElement("a:noFill"))
                tcpr.append(line)
            palette_key = settings["header_fill"] if row_index == 0 else settings["alternate_fill"] if row_index % 2 == 0 else settings["body_fill"]
            cell.fill.solid()
            cell.fill.fore_color.rgb = color(palette[palette_key])
            style_text_frame(cell.text_frame, value, obj["font_size"], tokens,
                             bold=row_index in (0, total_index),
                             ink=settings["header_text"] if row_index == 0 else "ink",
                             align=PP_ALIGN.RIGHT if obj.get("align", ["l"] + ["r"] * len(row))[column] == "r" else PP_ALIGN.LEFT)
    return shape


def _split_combo(chart, obj):
    """Move the line series onto its own plot and secondary axes.

    The embedded workbook is untouched, so Edit Data still shows every series.
    Both value axes stay in the file with labels switched off rather than being
    deleted: a deleted secondary axis is dropped by LibreOffice, which would put
    a percentage line on a dollar scale.
    """
    plot_area = chart._chartSpace.chart.plotArea
    bar = plot_area.find(qn("c:barChart"))
    line = parse_xml(f'<c:lineChart {CHART_NS}><c:grouping val="standard"/><c:varyColors val="0"/><c:marker val="1"/>'
                     f'<c:axId val="{SECONDARY_CATEGORY_AXIS}"/><c:axId val="{SECONDARY_VALUE_AXIS}"/></c:lineChart>')
    moved = 0
    for element, series in zip(bar.findall(qn("c:ser")), obj["series"]):
        if series.get("plot") != "line":
            continue
        for child in element.findall(qn("c:invertIfNegative")):
            element.remove(child)
        bar.remove(element)
        line.insert(2 + moved, element)
        moved += 1
    bar.addnext(line)
    scale = obj["secondary_axis"]
    category = parse_xml(
        f'<c:catAx {CHART_NS}><c:axId val="{SECONDARY_CATEGORY_AXIS}"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
        f'<c:delete val="1"/><c:axPos val="b"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
        f'<c:crossAx val="{SECONDARY_VALUE_AXIS}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/>'
        f'<c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>')
    value = parse_xml(
        f'<c:valAx {CHART_NS}><c:axId val="{SECONDARY_VALUE_AXIS}"/><c:scaling><c:orientation val="minMax"/>'
        f'<c:max val="{scale["max"]!r}"/><c:min val="{scale["min"]!r}"/></c:scaling><c:delete val="0"/><c:axPos val="r"/>'
        f'<c:numFmt formatCode="{obj["line_number_format"]}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/>'
        f'<c:tickLblPos val="none"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:crossAx val="{SECONDARY_CATEGORY_AXIS}"/>'
        f'<c:crosses val="max"/><c:crossBetween val="between"/></c:valAx>')
    last = plot_area.findall(qn("c:valAx"))[-1]
    last.addnext(category)
    category.addnext(value)


def _mask_labels(labels, hex_fill):
    """Give line labels a background-coloured box so the line never strikes through a number."""
    element = labels._element
    for old in element.findall(qn("c:spPr")):
        element.remove(old)
    box = parse_xml(f'<c:spPr {CHART_NS}><a:solidFill><a:srgbClr val="{hex_fill}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>')
    element.insert_element_before(box, "c:txPr", "c:dLblPos", "c:showLegendKey", "c:showVal", "c:showCatName", "c:showSerName",
                                  "c:showPercent", "c:showBubbleSize", "c:separator", "c:showLeaderLines", "c:leaderLines", "c:extLst")


def _explicit_sign(element, before):
    """PowerPoint always writes invertIfNegative; without it LibreOffice draws |value|."""
    for old in element.findall(qn("c:invertIfNegative")):
        element.remove(old)
    flag = OxmlElement("c:invertIfNegative")
    flag.set("val", "0")
    element.insert_element_before(flag, *before)


def add_chart(slide, obj, tokens):
    kind = obj["chart_kind"]
    palette, settings = tokens["palette"], tokens["chart"]
    family, size = tokens["font"]["family"], Pt(obj["font_size"])
    data = CategoryChartData()
    data.categories = obj["categories"]
    for series in obj["series"]:
        data.add_series(series["name"], series["values"],
                        number_format=obj["line_number_format"] if series.get("plot") == "line" else obj["number_format"])
    kinds = {"line": XL_CHART_TYPE.LINE_MARKERS, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
             "column": XL_CHART_TYPE.COLUMN_CLUSTERED, "combo": XL_CHART_TYPE.COLUMN_CLUSTERED,
             "stacked_column": XL_CHART_TYPE.COLUMN_STACKED, "bridge": XL_CHART_TYPE.COLUMN_STACKED}
    shape = slide.shapes.add_chart(kinds[kind], *(Inches(v) for v in obj["box"]), data)
    shape.name = "ppt-decks:" + obj["name"]
    chart = shape.chart
    if kind == "combo":
        _split_combo(chart, obj)
    # chart.value_axis returns the second value axis once two exist; address the primary directly.
    category_axis = chart.category_axis
    value_axis = ValueAxis(chart._chartSpace.chart.plotArea.findall(qn("c:valAx"))[0])
    chart.has_title = False
    chart.font.name = family
    chart.font.size = size
    chart.font.color.rgb = color(palette["muted"])
    chart.has_legend = obj["legend"]
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.name = family
        chart.legend.font.size = size
    for axis in (category_axis, value_axis):
        axis.tick_labels.font.name = family
        axis.tick_labels.font.size = size
        axis.tick_labels.font.color.rgb = color(palette["muted"])
        axis.major_tick_mark = XL_TICK_MARK.NONE
        axis.minor_tick_mark = XL_TICK_MARK.NONE
        axis.has_major_gridlines = False
    # One thin baseline anchors the marks. Labels stay horizontal: a renderer
    # that rotates them is hiding a label that should have been shortened.
    category_axis.format.line.color.rgb = color(palette["rule"])
    category_axis.format.line.width = Pt(settings["axis_line_pt"])
    body = category_axis._element.find(qn("c:txPr")).find(qn("a:bodyPr"))
    body.set("rot", "0")
    body.set("vert", "horz")
    if obj["signed"]:
        category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    if kind == "bar":
        category_axis.reverse_order = True
    value_axis.format.line.fill.background()
    value_axis.tick_labels.number_format = obj["number_format"]
    value_axis.tick_labels.number_format_is_linked = False
    if obj["axis"]["min"] is not None:
        value_axis.minimum_scale = obj["axis"]["min"]
    if obj["axis"]["max"] is not None:
        value_axis.maximum_scale = obj["axis"]["max"]
    if obj["labels"] == "axis":
        # Dense charts are read from a light scale instead of a pile of labels.
        value_axis.has_major_gridlines = True
        value_axis.major_gridlines.format.line.color.rgb = color(palette["rule"])
        value_axis.major_gridlines.format.line.width = Pt(settings["gridline_pt"])
    else:
        # Values are labelled directly (or in bridge categories), so a second
        # copy on an axis is clutter. The axis stays in the file to hold its scale.
        value_axis.tick_label_position = XL_TICK_LABEL_POSITION.NONE
    plots = list(chart.plots)
    if hasattr(plots[0], "gap_width"):
        plots[0].gap_width = settings["gap_width"]
    if kind in ("bridge", "stacked_column"):
        plots[0].overlap = 100

    def label(plot, number_format, position):
        plot.has_data_labels = True
        labels = plot.data_labels
        labels.font.name = family
        labels.font.size = size
        labels.font.color.rgb = color(palette["ink"])
        labels.number_format = number_format
        labels.number_format_is_linked = False
        labels.position = position
        return labels

    for plot in plots:
        plot.has_data_labels = False
    if obj["labels"] == "direct":
        if kind == "combo":
            label(plots[0], obj["number_format"], XL_DATA_LABEL_POSITION.INSIDE_END)
            _mask_labels(label(plots[1], obj["line_number_format"], XL_DATA_LABEL_POSITION.ABOVE), palette["background"])
        elif kind == "line":
            _mask_labels(label(plots[0], obj["number_format"], XL_DATA_LABEL_POSITION.ABOVE), palette["background"])
        else:
            label(plots[0], obj["number_format"],
                  XL_DATA_LABEL_POSITION.CENTER if kind == "stacked_column" else XL_DATA_LABEL_POSITION.OUTSIDE_END)
    shades = ["comparison", "muted"] if kind == "combo" else ["accent", "comparison", "negative"]
    for index, (series, wanted) in enumerate(zip(chart.series, obj["series"])):
        is_line = kind == "line" or wanted.get("plot") == "line"
        shade = ["background", "accent", "negative", "ink"][index] if kind == "bridge" else "accent" if wanted.get("plot") == "line" else shades[index % len(shades)]
        if is_line:
            series.format.line.color.rgb = color(palette[shade])
            series.format.line.width = Pt(settings["line_width_pt"])
            series.smooth = False
            series.marker.style = XL_MARKER_STYLE.CIRCLE
            series.marker.size = settings["marker_size"]
            series.marker.format.fill.solid()
            series.marker.format.fill.fore_color.rgb = color(palette[shade])
            series.marker.format.line.color.rgb = color(palette[shade])
            continue
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = color(palette[shade])
        series.format.line.fill.background()
        if kind == "bridge" and index == 0:
            series.format.fill.background()
        if obj["labels"] == "direct" and kind in ("stacked_column", "combo"):
            # Match foreground contrast to each series fill. Values stay native
            # data labels, linked to chart data rather than custom text.
            rgb = [int(palette[shade][i:i + 2], 16) / 255 for i in (0, 2, 4)]
            luminance = sum(c * w for c, w in zip(rgb, (0.2126, 0.7152, 0.0722)))
            series_labels = DataLabels(series._element.get_or_add_dLbls())
            series_labels.show_value = True
            series_labels.number_format = obj["number_format"]
            series_labels.number_format_is_linked = False
            series_labels.position = XL_DATA_LABEL_POSITION.CENTER if kind == "stacked_column" else XL_DATA_LABEL_POSITION.INSIDE_END
            series_labels.font.color.rgb = color(palette["background"] if luminance < 0.5 else palette["ink"])
            series_labels.font.name = family
            series_labels.font.size = size
        colors = obj.get("point_colors")
        if colors:
            for category, point in zip(obj["categories"], series.points):
                point.format.fill.solid()
                point.format.fill.fore_color.rgb = color(palette[colors.get(category, "comparison")])
                point.format.line.fill.background()
            for point in series._element.findall(qn("c:dPt")):
                _explicit_sign(point, ("c:marker", "c:bubble3D", "c:explosion", "c:spPr", "c:pictureOptions", "c:extLst"))
        _explicit_sign(series._element, ("c:pictureOptions", "c:dPt", "c:dLbls", "c:trendline", "c:errBars", "c:cat", "c:val", "c:shape", "c:extLst"))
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
    # Neutral assets are synthetic fixtures; corporate templates still remain local.
    neutral_path = Path(__file__).resolve().parents[1] / "assets" / tokens["style"].get("neutral_templates", {}).get(ratio, "absent")
    if not template and data.document["synthetic"] and neutral_path.is_file():
        template = neutral_path
    if template:
        template = Path(template).expanduser().resolve()
        is_neutral = (template == neutral_path.resolve() and
                      sha256(template) == tokens["style"].get("neutral_template_sha256", {}).get(ratio))
        if template == output_path:
            raise DeckError("Never overwrite the corporate template")
        repo_root = Path(__file__).resolve().parents[4]
        if not is_neutral and output_path.is_relative_to(repo_root) and not output_path.is_relative_to(repo_root / "corporate-local"):
            raise DeckError("Template-derived decks must stay outside the portable repo or under ignored corporate-local/")
        if not data.document["synthetic"] and sha256(template) != tokens["style"].get("approved_template_sha256", {}).get(ratio):
            raise DeckError("Template hash differs from the approved CNB master for this ratio")
        try:
            presentation = Presentation(str(template))
        except ValueError as exc:
            # python-pptx opens presentations, not .potx templates.
            raise DeckError(f"Cannot open {template.name} as a presentation ({exc}). If the master is a .potx, open it in "
                            "PowerPoint and use File > Save As > PowerPoint Presentation (.pptx) outside this repository, then approve that file's hash.") from exc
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
        bindings = tokens["style"]["layouts"].get(ratio, tokens["style"]["layouts"])
        layout_name = bindings.get(slide_spec["layout"], bindings.get(slide_spec["type"], bindings["default"]))
        if isinstance(layout_name, dict):
            # Privacy-preserving inventory uses local indexes, not possibly sensitive names.
            try:
                matches = [presentation.slide_masters[layout_name["master"]].slide_layouts[layout_name["layout"]]]
            except (KeyError, IndexError, TypeError):
                raise DeckError("Template layout indexes are invalid")
        else:
            matches = [layout for layout in layouts if layout.name == layout_name]
        if len(matches) != 1:
            raise DeckError("Configured template layout must resolve uniquely; run inventory_decks.py locally for layout indexes")
        if tokens["style"].get("inherited_footer"):
            inherited_text = "\n".join(shape.text for part in (matches[0], matches[0].slide_master) for shape in part.shapes if shape.has_text_frame and not shape.is_placeholder)
            required = [tokens["style"].get(key, "") for key in ("classification", "disclaimer")]
            if not all(text and text in inherited_text for text in required):
                raise DeckError("Inherited footer requires exact classification/disclaimer in static master/layout text; footer placeholders are not inherited. Use explicit footer tokens.")
        slide = presentation.slides.add_slide(matches[0])
        for placeholder in list(slide.placeholders):
            element = placeholder._element
            element.getparent().remove(element)
        if not template or is_neutral:
            slide.background.fill.solid()
            slide.background.fill.fore_color.rgb = color(tokens["palette"]["background"])
        for obj in slide_spec["objects"]:
            {"text": add_text, "table": add_table, "chart": add_chart, "rule": add_rule}[obj["kind"]](slide, obj, tokens)
        slide.notes_slide.notes_text_frame.text = slide_spec["notes"] + "\nSource lineage: " + json.dumps({"source_file": data_path.name, "reconciliations": data.checks}, ensure_ascii=False)
    presentation.core_properties.title = spec.get("name", "Financial review")
    presentation.core_properties.subject = "Synthetic example" if data.document["synthetic"] else "Financial analysis"
    presentation.core_properties.author = ""
    # python-pptx's default template names its own author here; a corporate
    # template may name a designer. Neither belongs in a distributed deck.
    presentation.core_properties.last_modified_by = ""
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
                "template_path": (os.path.relpath(template, output_path.parent) if is_neutral else str(template)) if template else None,
                "spec_path": spec_path.name,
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
