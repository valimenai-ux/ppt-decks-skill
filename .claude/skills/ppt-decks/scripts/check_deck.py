"""Check source ties and native PowerPoint structure; write full reports to disk.

The CLI defaults to structural checks and prints PASS or compact JSON issues.
Rendering is optional. Structural checks do not certify visual appearance.
"""
from __future__ import annotations

import argparse
from decimal import Decimal, InvalidOperation
import io
import json
import os
from pathlib import Path
import posixpath
import re
import traceback
import xml.etree.ElementTree as ET
import zipfile

from pptx import Presentation
from pptx.exc import PackageNotFoundError
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from lxml.etree import XMLSyntaxError
from deck_core import DEFAULT_TOKENS, DeckError, compile_deck, load_bundle, read_json, sha256

EMU = 914400
NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
      "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
FILLER = ("unlocking potential", "strategic overview", "seamless integration",
          "synergy", "game-changing", "transformative excellence", "leverage synergies")
TOPIC_TITLES = {"overview", "financial overview", "key metrics", "executive summary",
                "margin review", "peer analysis", "funding update", "net interest margin",
                "performance highlights", "key takeaways", "business update"}
# A title that ends on one of these nouns, or opens "<noun> of/for ...", names a
# subject instead of stating a result. Heuristic only; semantic review still applies.
TOPIC_NOUNS = ("overview", "update", "review", "summary", "highlights", "analysis", "agenda",
               "discussion", "snapshot", "dashboard", "trends", "drivers", "comparison", "metrics")
TOPIC_PATTERN = re.compile(r"(?:^|\s)(?:%s)(?:\s+(?:of|for|by|on)\s|\s*:)" % "|".join(TOPIC_NOUNS))
DECORATION = (("gradFill", "GRADIENT"), ("outerShdw", "SHADOW"), ("innerShdw", "SHADOW"),
              ("scene3d", "THREE_DIMENSIONAL"), ("sp3d", "THREE_DIMENSIONAL"),
              ("pattFill", "PATTERN_FILL"), ("blipFill", "PICTURE_FILL"))
# ECMA-376 child order. PowerPoint repairs or rejects a part that breaks it;
# LibreOffice does not, so a LibreOffice render cannot reveal the problem.
SEQUENCES = {
    "pPr": ("lnSpc", "spcBef", "spcAft", "buClrTx", "buClr", "buSzTx", "buSzPct", "buSzPts", "buFontTx", "buFont",
            "buNone", "buAutoNum", "buChar", "buBlip", "tabLst", "defRPr", "extLst"),
    "tcPr": ("lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D", "noFill", "solidFill", "gradFill",
             "blipFill", "pattFill", "grpFill", "headers", "extLst"),
}


def _issue(code, slide, message):
    if slide is None and (match := re.match(r"Slide (\d+)\b", message)):
        slide = int(match.group(1))
    return {"code": code, "slide": slide, "message": message}


def render_slides(*args, **kwargs):
    """Keep rendering dependencies outside the normal checker import path."""
    from render_slides import render_slides as render
    return render(*args, **kwargs)


def _all_shapes(shapes):
    for shape in shapes:
        yield shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _all_shapes(shape.shapes)


def _inches(value):
    return float(value) / EMU


def _role(shape):
    return shape.name.lower().replace("-", "_").split(":")[-1]


def _minimum_font(shape, tokens, table=False):
    font = tokens.get("font", {})
    name = _role(shape)
    if table:
        return float(font.get("min_table", 13))
    if any(part in name for part in ("source", "footer", "page", "note", "subtitle")):
        return float(font.get("min_note", 10))
    if any(part in name for part in ("subtitle", "label", "caption")):
        return float(font.get("min_chart", 12))
    return float(font.get("min_body", 17))


_FONT_CACHE = {}


def _get_font(family, size, bold=False, italic=False):
    """Use installed font metrics where possible, not text-length magic numbers."""
    key = (family, round(size * 4), bool(bold), bool(italic))
    if key in _FONT_CACHE:
        return _FONT_CACHE[key]
    from PIL import ImageFont
    family = family or "Arial"
    style = (" Bold" if bold else "") + (" Italic" if italic else "")
    candidates = [family + style + ".ttf", family + ".ttf"]
    if family.casefold() == "arial":
        filename = "Arial" + style + ".ttf"
        win_filename = "arial" + ("bi" if bold and italic else "bd" if bold else "i" if italic else "") + ".ttf"
        candidates += [str(Path("/System/Library/Fonts/Supplemental") / filename),
                       str(Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts" / win_filename),
                       "/usr/share/fonts/truetype/msttcorefonts/Arial.ttf"]
    for candidate in candidates:
        try:
            font = ImageFont.truetype(candidate, key[1])
            _FONT_CACHE[key] = font
            return font
        except OSError:
            pass
    _FONT_CACHE[key] = None
    return None


def _measure(text, family, size, bold=False, italic=False):
    font = _get_font(family, size, bold, italic)
    if font is not None:
        return font.getlength(text) / 4
    # Conservative fallback; reported as an estimate, never as a measured render.
    return sum(0.28 if c in " il.,:;'!|" else 0.9 if c in "MW@%" else 0.56 for c in text) * size


def _text_frame_checks(frame, width, height, minimum, family, slide_number,
                       name, errors, warnings, narrative=True, cell=None):
    margins = cell if cell is not None else frame
    available_width = width * 72 - (margins.margin_left + margins.margin_right) / 12700
    available_height = height * 72 - (margins.margin_top + margins.margin_bottom) / 12700
    if frame.auto_size == MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE:
        errors.append(_issue("AUTOFIT_SHRINK", slide_number, f"{name}: text autofit can shrink fonts"))
    if frame.auto_size == MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT:
        errors.append(_issue("AUTOFIT_EXPAND", slide_number, f"{name}: shape autofit can break the grid"))
    if not frame.text.strip():
        return
    total_height = 0.0
    bullet_count = 0
    for paragraph in frame.paragraphs:
        if not paragraph.text:
            # A blank spacer line still occupies a line at its own size.
            end = paragraph._p.find("a:endParaRPr", NS)
            spacer = float(end.get("sz")) / 100 if end is not None and end.get("sz") else minimum
            total_height += spacer * 1.08 * 1.12 + (paragraph.space_after.pt if paragraph.space_after else 0)
            continue
        if paragraph.alignment == PP_ALIGN.CENTER and narrative:
            errors.append(_issue("CENTERED_NARRATIVE", slide_number, f"{name}: left-align narrative text"))
        pxml = paragraph._p.xml
        if "buChar" in pxml or "buAutoNum" in pxml or paragraph.level > 0 or paragraph.text.lstrip().startswith(("•", "- ")):
            bullet_count += 1
        sizes = []
        fonts = []
        for run in paragraph.runs:
            size = run.font.size or paragraph.font.size
            if size is not None:
                point_size = size.pt
                sizes.append(point_size)
                if point_size + 0.01 < minimum:
                    errors.append(_issue("FONT_TOO_SMALL", slide_number,
                                         f"{name}: {point_size:g} pt is below {minimum:g} pt minimum"))
            else:
                sizes.append(minimum)
            fonts.append(run.font.name or paragraph.font.name or family)
        point_size = max(sizes, default=paragraph.font.size.pt if paragraph.font.size else minimum)
        font_name = fonts[0] if fonts else (paragraph.font.name or family)
        bold = bool(paragraph.font.bold or any(run.font.bold for run in paragraph.runs))
        italic = bool(paragraph.font.italic or any(run.font.italic for run in paragraph.runs))
        lines = 0
        for segment in paragraph.text.split("\v"):
            if frame.word_wrap is False:
                lines += 1
                if _measure(segment, font_name, point_size, bold, italic) > available_width + 2:
                    errors.append(_issue("TEXT_OVERFLOW", slide_number, f"{name}: unwrapped text exceeds box width"))
                continue
            line = ""
            lines += 1
            for word in segment.split():
                if _measure(word, font_name, point_size, bold, italic) > available_width + 2:
                    errors.append(_issue("TEXT_OVERFLOW", slide_number, f"{name}: a word exceeds box width"))
                candidate = (line + " " + word).strip()
                if line and _measure(candidate, font_name, point_size, bold, italic) > available_width:
                    lines += 1
                    line = word
                else:
                    line = candidate
        spacing = paragraph.line_spacing
        if hasattr(spacing, "pt"):
            line_height = spacing.pt
        elif isinstance(spacing, (int, float)):
            line_height = point_size * float(spacing) * 1.12
        else:
            line_height = point_size * 1.12
        total_height += max(lines, 1) * line_height
        total_height += (paragraph.space_before.pt if paragraph.space_before else 0)
        total_height += (paragraph.space_after.pt if paragraph.space_after else 0)
    # Paragraph-after spacing does not need to fit below the last paragraph.
    if frame.paragraphs and frame.paragraphs[-1].space_after:
        total_height -= frame.paragraphs[-1].space_after.pt
    if total_height > available_height + 3:
        errors.append(_issue("TEXT_OVERFLOW", slide_number,
                             f"{name}: estimated {total_height:.1f} pt of text exceeds {available_height:.1f} pt"))
    if bullet_count > 3:
        errors.append(_issue("BULLET_DENSITY", slide_number, f"{name}: more than three bullet paragraphs"))


def _xlsx_cells(blob):
    """Canonical workbook values, independent of chart cache and formatting."""
    result = {}
    with zipfile.ZipFile(io.BytesIO(blob)) as workbook:
        shared = []
        if "xl/sharedStrings.xml" in workbook.namelist():
            root = ET.fromstring(workbook.read("xl/sharedStrings.xml"))
            shared = ["".join(node.itertext()) for node in root.findall("s:si", NS)]
        for name in sorted(workbook.namelist()):
            if not re.fullmatch(r"xl/worksheets/sheet\d+\.xml", name):
                continue
            root = ET.fromstring(workbook.read(name))
            cells = {}
            for cell in root.findall(".//s:sheetData/s:row/s:c", NS):
                address = cell.attrib["r"]
                value = cell.find("s:v", NS)
                kind = cell.attrib.get("t", "n")
                if kind == "s" and value is not None:
                    data = ("text", shared[int(value.text)])
                elif kind == "inlineStr":
                    data = ("text", "".join(cell.find("s:is", NS).itertext()))
                elif value is None:
                    continue
                elif kind == "n":
                    data = ("number", Decimal(value.text))
                else:
                    data = (kind, value.text)
                formula = cell.find("s:f", NS)
                if formula is not None:
                    data = ("formula", formula.text, data)
                cells[address] = data
            result[name] = cells
    return result


def _chart_workbooks(chart):
    return [_xlsx_cells(rel.target_part.blob) for rel in chart.part.rels.values()
            if not rel.is_external and rel.reltype.endswith("/package")]


def _chart_values(chart):
    result = []
    for plot in chart.plots:
        categories = [str(category.label) for category in plot.categories]
        series = [(item.name, [None if value is None else Decimal(str(value)) for value in item.values])
                  for item in plot.series]
        result.append((categories, series))
    return result


def _shape_kind(shape):
    if shape.has_chart:
        return "chart"
    if shape.has_table:
        return "table"
    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        return "image"
    if shape.shape_type == MSO_SHAPE_TYPE.LINE:
        return "rule"
    if shape.has_text_frame:
        return "text"
    return str(shape.shape_type)


def _table_cells(shape):
    return [[cell.text for cell in row.cells] for row in shape.table.rows]


def _close_numbers(actual, expected):
    if isinstance(expected, Decimal):
        return isinstance(actual, Decimal) and abs(actual - expected) <= Decimal("0.000000000001")
    if isinstance(expected, (list, tuple)):
        return isinstance(actual, (list, tuple)) and len(actual) == len(expected) and all(
            _close_numbers(a, b) for a, b in zip(actual, expected))
    if isinstance(expected, dict):
        return isinstance(actual, dict) and actual.keys() == expected.keys() and all(
            _close_numbers(actual[key], expected[key]) for key in expected)
    return actual == expected


def _column_name(number):
    result = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        result = chr(65 + remainder) + result
    return result


def _expected_workbook(obj):
    cells = {}
    for row, category in enumerate(obj["categories"], 2):
        cells[f"A{row}"] = ("text", category)
    for column, series in enumerate(obj["series"], 2):
        letter = _column_name(column)
        cells[f"{letter}1"] = ("text", series["name"])
        for row, value in enumerate(series["values"], 2):
            cells[f"{letter}{row}"] = ("number", Decimal(str(value)))
    return [{"xl/worksheets/sheet1.xml": cells}]


def _same_scale(node, expected):
    if expected is None:
        return node is None
    return node is not None and abs(float(node.get("val")) - expected) <= 1e-9 * max(1.0, abs(expected))


def _chart_presentation_checks(chart, wanted, number, name, errors, palette):
    """Check what a reader sees: formats, labels, axes, scale and styling, not only cached values."""
    root = chart._chartSpace
    kind, mode = wanted["chart_kind"], wanted["labels"]
    combo = kind == "combo"
    plots = [plot._element for plot in chart.plots]
    value_axes = root.findall(".//c:valAx", NS)
    wanted_axes = 2 if combo else 1
    if (len(plots) != wanted_axes or len(value_axes) != wanted_axes or len(root.findall(".//c:catAx", NS)) != wanted_axes
            or root.findall(".//c:dateAx", NS) or root.findall(".//c:serAx", NS)):
        errors.append(_issue("CHART_AXIS_MISMATCH", number,
                             f"{name}: unexpected plot or axis; a secondary axis is only allowed in the supported combo chart"))
        return
    formats = [wanted["number_format"]] + ([wanted["line_number_format"]] if combo else [])
    consistent = not root.findall(".//c:dispUnits", NS)
    for axis, plot, expected in zip(value_axes, plots, formats):
        node = axis.find("c:numFmt", NS)
        consistent &= node is not None and node.get("formatCode") == expected and node.get("sourceLinked") == "0"
        consistent &= all(item.get("formatCode") == expected and item.get("sourceLinked") == "0" for item in plot.findall(".//c:numFmt", NS))
        consistent &= all(item.text == expected for item in plot.findall(".//c:numCache/c:formatCode", NS))
    if not consistent:
        errors.append(_issue("CHART_FORMAT_MISMATCH", number,
                             f"{name}: native axis/label formats must explicitly match {' and '.join(repr(x) for x in formats)}"))
    # The scale is part of the claim: bars start at zero unless the scene discloses otherwise.
    scales = [wanted["axis"]] + ([wanted["secondary_axis"]] if combo else [])
    for axis, expected in zip(value_axes, scales):
        scaling = axis.find("c:scaling", NS)
        orientation = scaling.find("c:orientation", NS) if scaling is not None else None
        if (scaling is None or scaling.find("c:logBase", NS) is not None
                or (orientation is not None and orientation.get("val") != "minMax")
                or not _same_scale(scaling.find("c:min", NS), expected["min"])
                or not _same_scale(scaling.find("c:max", NS), expected["max"])):
            errors.append(_issue("AXIS_SCALE_MISMATCH", number,
                                 f"{name}: value-axis scale differs from the source-bound layout (truncated, reversed or logarithmic axis)"))
    if root.findall(".//c:title", NS):
        errors.append(_issue("CHART_LABEL_MISMATCH", number, f"{name}: unexpected chart or axis title"))
    # Styling the tokens decide: legend, gridlines, smoothing, sign handling, focal colours.
    if (root.find(".//c:legend", NS) is not None) != bool(wanted["legend"]):
        errors.append(_issue("CHART_STYLE", number, f"{name}: legend presence differs from the layout"))
    grids = [bool(axis.findall("c:majorGridlines", NS)) for axis in value_axes]
    if (grids[0] != (mode == "axis") or any(grids[1:]) or root.findall(".//c:minorGridlines", NS)
            or root.findall(".//c:catAx/c:majorGridlines", NS)):
        errors.append(_issue("CHART_STYLE", number, f"{name}: gridlines differ from the layout (light value gridlines only on axis-labelled charts)"))
    if any(node.get("val") not in ("0", "false") for node in root.findall(".//c:ser/c:smooth", NS)):
        errors.append(_issue("CHART_STYLE", number, f"{name}: smoothed lines draw values that were never observed"))
    for series in root.findall(".//c:barChart/c:ser", NS):
        flag = series.find("c:invertIfNegative", NS)
        if flag is None or flag.get("val") not in ("0", "false"):
            errors.append(_issue("CHART_STYLE", number, f"{name}: bar series need an explicit invertIfNegative=0 so negative values keep their sign in every renderer"))
            break
    colors = wanted.get("point_colors")
    if colors:
        points = {point.find("c:idx", NS).get("val"): point.find("c:spPr/a:solidFill/a:srgbClr", NS)
                  for point in root.findall(".//c:ser/c:dPt", NS)}
        for index, category in enumerate(wanted["categories"]):
            node = points.get(str(index))
            if node is None or node.get("val", "").upper() != palette[colors.get(category, "comparison")].upper():
                errors.append(_issue("CHART_STYLE", number, f"{name}: focal bar colours differ from the layout"))
                break
    # Labels. No chart in this contract carries custom label text.
    shown = [node for node in root.findall(".//c:showVal", NS) if node.get("val") not in ("0", "false")]
    if root.findall(".//c:dLbl", NS) or root.findall(".//a:t", NS):
        errors.append(_issue("CHART_LABEL_MISMATCH", number,
                             f"{name}: custom or per-point data-label text is not source-bound"))
    for flag in ("showPercent", "showBubbleSize", "showCatName", "showSerName"):
        if any(node.get("val") not in ("0", "false") for node in root.findall(f".//c:{flag}", NS)):
            errors.append(_issue("CHART_LABEL_MISMATCH", number, f"{name}: unrequested {flag} label is enabled"))
    if mode in ("category", "axis"):
        # Bridge values live in source-bound category strings; dense charts are
        # read from the axis. Neither carries value labels.
        if shown or any(plot.find("c:dLbls", NS) is not None for plot in plots):
            errors.append(_issue("CHART_LABEL_MISMATCH", number,
                                 f"{name}: this chart must not carry value labels; value-label overrides are prohibited"))
        return
    for plot in plots:
        labels = plot.find("c:dLbls", NS)
        if labels is None or labels.find("c:showVal", NS) is None or labels.find("c:showVal", NS).get("val") != "1":
            errors.append(_issue("CHART_LABEL_MISMATCH", number, f"{name}: expected native data labels are missing or hidden"))
            break


def _xml_semantics(blob, *, relationships=False):
    root = ET.fromstring(blob)
    def signature(node):
        children = [signature(child) for child in node]
        if relationships:
            children.sort(key=repr)
        text = node.text or ""
        if not text.strip() and not node.tag.endswith("}t"):
            text = ""
        return node.tag, tuple(sorted(node.attrib.items())), text, tuple(children)
    return signature(root)


def _template_preservation_checks(source_path, output_path, errors):
    """Compare master/layout/theme XML and their artwork dependencies locally."""
    roots = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/")
    with zipfile.ZipFile(source_path) as source, zipfile.ZipFile(output_path) as output:
        source_names, output_names = set(source.namelist()), set(output.namelist())
        pending = [name for name in source_names if name.startswith(roots)]
        retained = set()
        while pending:
            name = pending.pop()
            if name in retained:
                continue
            retained.add(name)
            if name.endswith(".rels"):
                owning_part = name.replace("/_rels/", "/")[:-5]
                relations = ET.fromstring(source.read(name))
                for relation in relations:
                    if relation.get("TargetMode") == "External":
                        continue
                    target = relation.get("Target", "")
                    destination = target.lstrip("/") if target.startswith("/") else posixpath.normpath(
                        posixpath.join(posixpath.dirname(owning_part), target))
                    if destination in source_names:
                        pending.append(destination)
            else:
                rels = posixpath.join(posixpath.dirname(name), "_rels", posixpath.basename(name) + ".rels")
                if rels in source_names:
                    pending.append(rels)
        for name in sorted(retained):
            if name not in output_names:
                errors.append(_issue("TEMPLATE_PART_MISSING", None, f"Original template part is absent: {name}"))
                continue
            original, current = source.read(name), output.read(name)
            if original == current:
                continue
            if name.endswith((".xml", ".rels")) and _xml_semantics(original, relationships=name.endswith(".rels")) == _xml_semantics(current, relationships=name.endswith(".rels")):
                continue
            errors.append(_issue("TEMPLATE_PART_CHANGED", None, f"Original template master/layout/theme or artwork changed: {name}"))


def _compare_scene(actual, expected, errors, palette):
    from pptx.enum.chart import XL_CHART_TYPE
    chart_types = {"line": XL_CHART_TYPE.LINE_MARKERS, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
                   "column": XL_CHART_TYPE.COLUMN_CLUSTERED, "combo": XL_CHART_TYPE.COLUMN_CLUSTERED,
                   "stacked_column": XL_CHART_TYPE.COLUMN_STACKED,
                   "bridge": XL_CHART_TYPE.COLUMN_STACKED}
    if len(actual.slides) != len(expected):
        errors.append(_issue("SLIDE_COUNT", None, f"Found {len(actual.slides)} slides; expected {len(expected)}"))
    for number, (slide, reference) in enumerate(zip(actual.slides, expected), 1):
        actual_shapes = {shape.name: shape for shape in slide.shapes}
        expected_shapes = {f"ppt-decks:{obj['name']}": obj for obj in reference["objects"]}
        if len(actual_shapes) != len(slide.shapes):
            errors.append(_issue("DUPLICATE_SHAPE_NAME", number, "Duplicate shape names conceal object identity"))
        for name in sorted(actual_shapes.keys() - expected_shapes.keys()):
            errors.append(_issue("UNEXPECTED_OBJECT", number, f"Unexpected object {name}; source lineage is unverified"))
        for name in sorted(expected_shapes.keys() - actual_shapes.keys()):
            errors.append(_issue("MISSING_OBJECT", number, f"Missing expected object {name}"))
        for name in actual_shapes.keys() & expected_shapes.keys():
            shape, wanted = actual_shapes[name], expected_shapes[name]
            actual_kind, expected_kind = _shape_kind(shape), wanted["kind"]
            if actual_kind != expected_kind:
                code = "CHART_AS_IMAGE" if expected_kind == "chart" and actual_kind == "image" else "OBJECT_TYPE"
                errors.append(_issue(code, number, f"{name}: expected native {expected_kind}, found {actual_kind}"))
                continue
            for attribute, coordinate in zip(("left", "top", "width", "height"), wanted["box"]):
                if abs(_inches(getattr(shape, attribute)) - coordinate) > 0.012:
                    errors.append(_issue("LAYOUT_MISMATCH", number, f"{name}: {attribute} differs from the ratio-specific layout"))
                    break
            if shape.has_text_frame and shape.text != wanted["text"]:
                errors.append(_issue("CONTENT_MISMATCH", number, f"{name}: text differs from the source-bound spec"))
            if shape.has_table and _table_cells(shape) != wanted["rows"]:
                errors.append(_issue("TABLE_DATA_MISMATCH", number, f"{name}: table cells differ from source data"))
            if shape.has_table:
                # Whitespace separates rows. The only rule is above a declared total row.
                last = len(shape.table.rows) - 1
                for row_index, row in enumerate(shape.table.rows):
                    for cell in row.cells:
                        properties = cell._tc.find("a:tcPr", NS)
                        for edge in ("lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr"):
                            line = properties.find(f"a:{edge}", NS) if properties is not None else None
                            ruled = edge == "lnT" and wanted.get("total_row") and row_index == last
                            if edge.startswith("lnTl") or edge.startswith("lnBl"):
                                bad = line is not None and line.find("a:noFill", NS) is None
                            elif ruled:
                                bad = line is None or line.find("a:solidFill", NS) is None
                            else:
                                bad = line is None or line.find("a:noFill", NS) is None
                            if bad:
                                errors.append(_issue("TABLE_BORDER", number, f"{name}: cell borders differ from the layout (no grid; one rule above a total row)"))
                                break
                        else:
                            continue
                        break
                    else:
                        continue
                    break
            if shape.has_chart:
                try:
                    _chart_presentation_checks(shape.chart, wanted, number, name, errors, palette)
                    plot_kinds = [type(plot).__name__ for plot in shape.chart.plots]
                    if shape.chart.chart_type != chart_types[wanted["chart_kind"]] or (
                            wanted["chart_kind"] == "combo" and plot_kinds != ["BarPlot", "LinePlot"]):
                        errors.append(_issue("CHART_TYPE_MISMATCH", number, f"{name}: chart type differs from spec"))
                    groups = [[s for s in wanted["series"] if s.get("plot") != "line"],
                              [s for s in wanted["series"] if s.get("plot") == "line"]]
                    expected_values = [(wanted["categories"], [
                        (series["name"], [Decimal(str(value)) for value in series["values"]])
                        for series in group]) for group in groups if group]
                    if not _close_numbers(_chart_values(shape.chart), expected_values):
                        errors.append(_issue("CHART_DATA_MISMATCH", number, f"{name}: cached chart data differs from source data"))
                    workbooks = _chart_workbooks(shape.chart)
                    if not workbooks:
                        errors.append(_issue("CHART_NOT_EDITABLE", number, f"{name}: no embedded workbook"))
                    elif not _close_numbers(workbooks, _expected_workbook(wanted)):
                        errors.append(_issue("CHART_WORKBOOK_MISMATCH", number, f"{name}: embedded workbook differs from source data"))
                    # Validate cache-to-workbook links too: a correct cache can hide
                    # a bad formula until a user opens Edit Data in PowerPoint.
                    series_nodes = shape.chart._chartSpace.findall(".//c:ser", NS)
                    final_row = len(wanted["categories"]) + 1
                    for column, node in enumerate(series_nodes, 2):
                        letter = _column_name(column)
                        formulas = [item.text for item in node.findall(".//c:f", NS)]
                        expected_formulas = [f"Sheet1!${letter}$1", f"Sheet1!$A$2:$A${final_row}",
                                             f"Sheet1!${letter}$2:${letter}${final_row}"]
                        if formulas != expected_formulas:
                            errors.append(_issue("CHART_FORMULA_MISMATCH", number, f"{name}: chart references unexpected workbook cells"))
                except (ValueError, KeyError, IndexError, AttributeError, InvalidOperation,
                        zipfile.BadZipFile, ET.ParseError) as exc:
                    errors.append(_issue("CHART_DATA_INVALID", number, f"{name}: invalid native chart data ({exc})"))


def _local(node):
    return node.tag.rsplit("}", 1)[-1] if isinstance(node.tag, str) else ""


def _token_style_checks(root, number, name, palette, families, errors):
    """Every colour and typeface on a generated object comes from the tokens."""
    for node in root.iter():
        tag = _local(node)
        if tag == "srgbClr" and node.get("val", "").upper() not in palette:
            errors.append(_issue("OFF_PALETTE_COLOR", number, f"{name}: colour {node.get('val')} is not a design token"))
        elif tag in ("schemeClr", "prstClr", "sysClr", "hslClr", "scrgbClr"):
            errors.append(_issue("OFF_PALETTE_COLOR", number, f"{name}: theme or preset colour used instead of a design token"))
        elif tag == "latin" and node.get("typeface") not in families:
            errors.append(_issue("OFF_TOKEN_FONT", number, f"{name}: typeface {node.get('typeface')!r} is not the token font"))


def _order_checks(root, number, errors):
    for node in root.iter():
        sequence = SEQUENCES.get(_local(node))
        if not sequence or not node.tag.startswith("{" + NS["a"] + "}"):
            continue
        positions = [sequence.index(_local(child)) for child in node if _local(child) in sequence]
        if positions != sorted(positions):
            errors.append(_issue("OOXML_ORDER", number,
                                 f"a:{_local(node)} children are out of schema order; PowerPoint may repair or reject the file"))
            return


def _manual_render(directory, source, count, ratio):
    """Validate a hand-made PowerPoint PNG export. This proves the slides were
    exported and are current, not that anyone has looked at them."""
    from PIL import Image
    from render_slides import RenderError
    directory = Path(directory).resolve()
    if not directory.is_dir():
        raise RenderError(f"Rendered directory not found: {directory}")
    numbered = {}
    for path in directory.iterdir():
        match = re.search(r"(\d+)$", path.stem)
        if path.suffix.lower() == ".png" and match:
            numbered.setdefault(int(match.group(1)), []).append(path)
    if sorted(numbered) != list(range(1, count + 1)) or any(len(paths) != 1 for paths in numbered.values()):
        raise RenderError(f"Expected exactly {count} PNG files numbered 1 to {count} (for example Slide1.PNG) in {directory}")
    paths, dimensions = [], []
    for index in range(1, count + 1):
        path = numbered[index][0]
        if path.stat().st_mtime + 1 < source.stat().st_mtime:
            raise RenderError(f"{path.name} is older than the deck; export the current file again")
        try:
            with Image.open(path) as image:
                image.verify()
            with Image.open(path) as image:
                width, height = image.size
        except (OSError, SyntaxError) as exc:
            raise RenderError(f"{path.name} is not a readable PNG: {exc}") from exc
        if width < 960 or abs(width / height - ratio) > 0.01 * ratio:
            raise RenderError(f"{path.name} is {width}x{height}; export full slides at this deck's aspect ratio, at least 960 px wide")
        paths.append(str(path))
        dimensions.append([width, height])
    return {"status": "manual_export", "renderer": "manual-powerpoint-export", "slides": paths,
            "dimensions": dimensions, "metrics": {}, "visual_review_required": True}


def _structural_checks(prs, spec, tokens, ratio, errors, warnings):
    config = tokens["ratios"][ratio]
    width, height = config["width"], config["height"]
    grid = float(tokens.get("spacing", {}).get("grid", 0.05))
    family = tokens.get("font", {}).get("family", "Arial")
    types = [item.get("type", "") for item in spec.get("slides", [])]
    palette = {value.upper() for value in tokens["palette"].values()}
    families = {tokens["font"]["family"], tokens["font"].get("fallback", tokens["font"]["family"])}
    rule_width = float(tokens.get("spacing", {}).get("rule_pt", 0.75)) * 12700
    for number, slide in enumerate(prs.slides, 1):
        if slide._element.get("show") in ("0", "false"):
            errors.append(_issue("HIDDEN_SLIDE", number, "Hidden slides are not rendered or reviewed; remove the slide or show it"))
        background = slide._element.find("p:cSld/p:bg", NS)
        if background is not None:
            for node in background.iter():
                if _local(node) in ("gradFill", "blipFill", "pattFill"):
                    errors.append(_issue("BACKGROUND_FILL", number, "Slide background uses a gradient, picture or pattern fill"))
            _token_style_checks(background, number, "slide background", palette, families, errors)
        _order_checks(slide._element, number, errors)
        if tokens["style"].get("inherited_footer"):
            inherited_text = "\n".join(shape.text
                                       for surface in (slide.slide_layout, slide.slide_layout.slide_master)
                                       for shape in surface.shapes
                                       if shape.has_text_frame and not shape.is_placeholder)
            required = [tokens["style"].get(key, "") for key in ("classification", "disclaimer")]
            if not all(text and text in inherited_text for text in required):
                errors.append(_issue("INHERITED_FOOTER_UNSUPPORTED", number,
                                     "Required classification/disclaimer are absent from inherited static text; footer placeholders are not sufficient"))
        text_words = 0
        objects = list(slide.shapes)
        for index, left in enumerate(objects):
            for right in objects[index + 1:]:
                overlap_w = min(left.left + left.width, right.left + right.width) - max(left.left, right.left)
                overlap_h = min(left.top + left.height, right.top + right.height) - max(left.top, right.top)
                if _inches(overlap_w) > 0.08 and _inches(overlap_h) > 0.08:
                    errors.append(_issue("OBJECT_OVERLAP", number,
                                         f"{left.name} and {right.name}: content boxes overlap"))
        for shape in _all_shapes(slide.shapes):
            x, y, w, h = [_inches(getattr(shape, prop)) for prop in ("left", "top", "width", "height")]
            name = shape.name
            if shape.is_placeholder and (not shape.has_text_frame or not shape.text.strip()):
                errors.append(_issue("EMPTY_PLACEHOLDER", number, f"{name}: remove or populate the empty placeholder"))
            if x < -0.005 or y < -0.005 or x + w > width + 0.005 or y + h > height + 0.005:
                errors.append(_issue("OFF_SLIDE", number, f"{name}: element exceeds slide bounds"))
            if grid and any(abs(value / grid - round(value / grid)) * grid > 0.012 for value in (x, y, w, h)):
                errors.append(_issue("OFF_GRID", number, f"{name}: element does not follow the {grid:g}-inch grid"))
            if abs(shape.rotation) > 0.01:
                errors.append(_issue("ROTATED_ELEMENT", number, f"{name}: rotated elements are not supported"))
            xml = shape._element.xml
            for tag, code in DECORATION:
                if f":{tag}" in xml:
                    errors.append(_issue(code, number, f"{name}: decorative {tag} is prohibited"))
            _token_style_checks(shape._element, number, name, palette, families, errors)
            for run in shape._element.iter("{%s}r" % NS["a"]):
                if run.find("a:rPr/a:latin", NS) is None:
                    errors.append(_issue("OFF_TOKEN_FONT", number, f"{name}: a text run inherits the theme font instead of the token font"))
                    break
            if shape.shape_type == MSO_SHAPE_TYPE.LINE:
                line = shape._element.find("p:spPr/a:ln", NS)
                if line is None or abs(float(line.get("w", 0)) - rule_width) > 200 or line.find("a:prstDash", NS) is not None:
                    errors.append(_issue("RULE_STYLE", number, f"{name}: rules are thin solid separators at the token weight"))
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                errors.append(_issue("UNAPPROVED_IMAGE", number, f"{name}: slide-level images need a verified corporate-template exception"))
            if shape.has_text_frame:
                properties = shape._element.find("p:spPr", NS)
                outline = properties.find("a:ln", NS) if properties is not None else None
                if properties is not None and (properties.find("a:solidFill", NS) is not None or
                                               (outline is not None and outline.find("a:noFill", NS) is None)):
                    errors.append(_issue("TEXT_BOX_STYLE", number, f"{name}: filled or outlined text boxes read as cards and banners"))
                body = shape._element.find("p:txBody/a:bodyPr", NS)
                if body is not None and body.get("anchor", "t") != "t":
                    errors.append(_issue("TEXT_ANCHOR", number, f"{name}: text is anchored away from the top of its slot"))
                role = _role(shape)
                is_note = any(word in role for word in ("source", "footer", "page", "note"))
                _text_frame_checks(shape.text_frame, w, h, _minimum_font(shape, tokens), family,
                                   number, name, errors, warnings, narrative=not is_note)
                if not is_note:
                    text_words += len(shape.text.split())
                lower = shape.text.casefold()
                for phrase in FILLER:
                    if phrase in lower:
                        errors.append(_issue("CORPORATE_FILLER", number, f"{name}: filler phrase '{phrase}'"))
                if role == "title" and number <= len(types) and types[number - 1] not in {"title", "section_divider", "appendix"}:
                    plain = lower.strip().rstrip(".")
                    if (plain in TOPIC_TITLES or len(plain.split()) < 4 or plain.endswith("?")
                            or plain.split()[-1].strip(",;:") in TOPIC_NOUNS or TOPIC_PATTERN.search(plain)):
                        errors.append(_issue("NON_ACTION_TITLE", number, f"{name}: title names a topic instead of stating a clear takeaway"))
            if shape.has_table:
                if len(shape.table.rows) > tokens.get("table", {}).get("max_rows", 7):
                    errors.append(_issue("TABLE_DENSITY", number, f"{name}: too many rows for the table layout"))
                for row_index, row in enumerate(shape.table.rows):
                    for column_index, cell in enumerate(row.cells):
                        _text_frame_checks(cell.text_frame, _inches(shape.table.columns[column_index].width),
                                           _inches(row.height), _minimum_font(shape, tokens, table=True),
                                           family, number, f"{name} [{row_index + 1},{column_index + 1}]",
                                           errors, warnings, narrative=False, cell=cell)
            if shape.has_chart:
                chart = shape.chart
                cxml = chart._chartSpace.xml
                if any(tag in cxml for tag in ("pieChart", "doughnutChart", "3DChart", "view3D", "surfaceChart")):
                    errors.append(_issue("CHART_ANTI_PATTERN", number, f"{name}: pie, donut, 3D, or surface chart"))
                # Chart styling lives in its own part, not in the slide's shape XML.
                for tag, code in DECORATION:
                    if f":{tag}" in cxml:
                        errors.append(_issue(code, number, f"{name}: decorative {tag} inside the chart is prohibited"))
                _token_style_checks(chart._chartSpace, number, name, palette, families, errors)
                for node in chart._chartSpace.iter():
                    if node.tag.endswith("}rPr") or node.tag.endswith("}defRPr"):
                        size = node.get("sz")
                        if size is not None and float(size) / 100 < tokens.get("font", {}).get("min_chart", 12):
                            errors.append(_issue("FONT_TOO_SMALL", number, f"{name}: chart label is below minimum font size"))
                limits = tokens.get("chart", {})
                for plot in chart.plots:
                    horizontal = type(plot).__name__ == "BarPlot" and plot._element.find("c:barDir", NS).get("val") == "bar"
                    limit = limits.get("max_bar_categories", limits.get("max_categories", 8)) if horizontal else limits.get("max_categories", 8)
                    if len(plot.categories) > limit:
                        errors.append(_issue("CHART_DENSITY", number, f"{name}: too many categories"))
        if text_words > 145:
            errors.append(_issue("TEXT_DENSITY", number, f"{text_words} narrative words exceed the supported slide capacity"))
    # Whole-deck composition: prose must not dominate, and evidence should vary.
    body = [kind for kind in types if kind not in ("title", "section_divider")]
    prose = [kind == "exec_summary" for kind in body]
    if (len(body) >= 3 and sum(prose) * 3 > len(body)) or any(a and b for a, b in zip(prose, prose[1:])):
        errors.append(_issue("REPEATED_TEXT_LAYOUT", None,
                             "Prose slides dominate or run back to back; prove each claim with a chart, bridge, peer or table slide"))
    run = longest = 1
    for previous, current in zip(body, body[1:]):
        run = run + 1 if current == previous else 1
        longest = max(longest, run)
    if longest > 3:
        warnings.append(_issue("REPEATED_LAYOUT", None,
                               f"{longest} consecutive slides share one layout; check that the sequence does not read as a template"))
    warnings.append(_issue("VISUAL_REVIEW_REQUIRED", None,
                           "Inspect every rendered PNG for title/evidence agreement, legibility, crowding, alignment, and corporate template fidelity. Static lint cannot certify these."))


def _configured_checks(prs, tokens, errors):
    """Apply local brand rules without putting their contents in CLI output."""
    rules = tokens.get("check_rules", {})
    if not isinstance(rules, dict):
        raise DeckError("check_rules must be an object")
    allowed = {"banned_phrases", "max_text_chars", "required_footer_words"}
    if set(rules) - allowed:
        raise DeckError("Unknown check_rules key; use banned_phrases, max_text_chars or required_footer_words")
    for key in ("banned_phrases", "required_footer_words"):
        values = rules.get(key, [])
        if not isinstance(values, list) or any(not isinstance(value, str) or not value.strip() for value in values):
            raise DeckError(f"check_rules.{key} must be a list of nonempty strings")
    maximum = rules.get("max_text_chars")
    if maximum is not None and (isinstance(maximum, bool) or not isinstance(maximum, int) or maximum < 1):
        raise DeckError("check_rules.max_text_chars must be a positive integer or null")
    for number, slide in enumerate(prs.slides, 1):
        shapes = list(_all_shapes(slide.shapes))
        texts = [(shape.name, shape.text) for shape in shapes if shape.has_text_frame]
        texts += [(shape.name, cell.text) for shape in shapes if shape.has_table
                  for row in shape.table.rows for cell in row.cells]
        texts += [(shape.name, " ".join(node.text or "" for node in shape.chart._chartSpace.iter()
                                        if _local(node) in {"t", "v"})) for shape in shapes if shape.has_chart]
        for name, text in texts:
            for index, phrase in enumerate(rules.get("banned_phrases", []), 1):
                if phrase.casefold() in text.casefold():
                    errors.append(_issue("BRAND_BANNED_PHRASE", number, f"{name}: remove phrase #{index} from check_rules.banned_phrases"))
            if maximum is not None and len(text) > maximum:
                errors.append(_issue("BRAND_TEXT_LENGTH", number, f"{name}: shorten {len(text)} characters to check_rules.max_text_chars ({maximum})"))
        footer = "\n".join(shape.text for shape in shapes if shape.has_text_frame and "footer" in _role(shape))
        if tokens["style"].get("inherited_footer"):
            footer += "\n" + "\n".join(shape.text for surface in (slide.slide_layout, slide.slide_layout.slide_master)
                                      for shape in _all_shapes(surface.shapes) if shape.has_text_frame and not shape.is_placeholder)
        for index, word in enumerate(rules.get("required_footer_words", []), 1):
            if word.casefold() not in footer.casefold():
                errors.append(_issue("BRAND_FOOTER_REQUIRED", number, f"Restore required footer text #{index} from check_rules.required_footer_words"))


def _portable(path, base):
    """Paths in a saved report are relative to it, so reports carry no machine or user names."""
    try:
        return os.path.relpath(path, base).replace(os.sep, "/")
    except ValueError:  # different Windows drive
        return Path(path).name


def _write_report(report, directory):
    directory.mkdir(parents=True, exist_ok=True)
    report_path = directory / "report.json"
    saved = dict(report)
    for key in ("pptx", "spec", "tokens"):
        saved[key] = _portable(report[key], directory)
    saved["render"] = dict(report["render"])
    if "slides" in saved["render"]:
        saved["render"]["slides"] = [_portable(path, directory) for path in saved["render"]["slides"]]
    report_path.write_text(json.dumps(saved, indent=2, ensure_ascii=False), encoding="utf-8")
    report["report_path"] = str(report_path)
    lines = [f"# Deck check: {report['status']}", "", f"Deck: {saved['pptx']}",
             f"Slides: {report.get('slide_count', 0)}", f"Ratio: {report.get('ratio', 'unknown')}",
             f"Render: {report['render']['status']}", ""]
    for label, key in (("Failures", "errors"), ("Review notes", "warnings")):
        lines += [f"## {label}", ""]
        lines += [f"- {issue['code']} (slide {issue['slide'] or 'all'}): {issue['message']}"
                  for issue in report[key]] or ["None."]
        lines.append("")
    lines += ["A passing structural check verifies the supported structural/data contract. See Render above for rendering status.",
              "It does not certify the meaning, visual quality, or corporate approval of a deck.",
              "Inspect the final QA grid and record acceptance in the build's visual-review record.", ""]
    (directory / "report.md").write_text("\n".join(lines), encoding="utf-8")


def check_deck(pptx_path, spec_path, tokens_path=None, render=False, renderer="auto", output_dir=None, rendered_dir=None):
    """Return/write a report. render=False is a structural test, never release QA.

    rendered_dir accepts PNGs exported by hand from desktop PowerPoint when no
    automated renderer is permitted. The result is labelled as a manual render.
    """
    source = Path(pptx_path).resolve()
    spec_file = Path(spec_path).resolve()
    token_file = Path(tokens_path or DEFAULT_TOKENS).resolve()
    directory = Path(output_dir).resolve() if output_dir else source.parent / f"{source.stem}-check"
    report = {"schema_version": 1, "pptx": str(source), "spec": str(spec_file),
              "tokens": str(token_file), "passed": False, "structural_passed": False,
              "status": "FAILED", "errors": [], "warnings": [],
              "render": {"status": "not_requested" if not render and rendered_dir is None else "not_run"},
              "visual_review_required": True}
    errors, warnings = report["errors"], report["warnings"]
    prs = None
    try:
        spec, data, tokens, data_path = load_bundle(spec_file, token_file)
        report["reconciliations"] = data.checks
        report["synthetic"] = data.document["synthetic"]
        prs = Presentation(str(source))
        report["slide_count"] = len(prs.slides)
        width, height = _inches(prs.slide_width), _inches(prs.slide_height)
        candidates = [key for key, config in tokens["ratios"].items()
                      if abs(width - config["width"]) < 0.005 and abs(height - config["height"]) < 0.005]
        if len(candidates) != 1:
            raise DeckError(f"Slide dimensions {width:g} x {height:g} do not match a supported ratio")
        ratio = report["ratio"] = candidates[0]
        expected = compile_deck(spec, data, tokens, ratio)
        manifest_path = source.with_suffix(".manifest.json")
        if not manifest_path.is_file():
            errors.append(_issue("MANIFEST_MISSING", None, "Build manifest is required; rebuild this deck from its source spec"))
        else:
            manifest = read_json(manifest_path)
            if manifest.get("schema_version") != 1:
                errors.append(_issue("MANIFEST_INVALID", None, "Unsupported manifest schema"))
            for key, path in (("spec_sha256", spec_file), ("data_sha256", data_path),
                              ("tokens_sha256", token_file), ("pptx_sha256", source)):
                if manifest.get(key) != sha256(path):
                    errors.append(_issue("BUILD_HASH_MISMATCH", None, f"{key}: file changed since the recorded build"))
            if manifest.get("ratio") != ratio:
                errors.append(_issue("RATIO_MISMATCH", None, "Manifest ratio differs from slide dimensions"))
            template = manifest.get("template_path")
            if template:
                template_file = Path(template)
                if not template_file.is_absolute():
                    template_file = (source.parent / template_file).resolve()
                if not template_file.is_file():
                    errors.append(_issue("TEMPLATE_UNAVAILABLE", None, "The original corporate template is required for local validation"))
                else:
                    template_digest = sha256(template_file)
                    if template_digest != manifest.get("template_sha256"):
                        errors.append(_issue("TEMPLATE_CHANGED", None, "Corporate template changed after the build"))
                    if not data.document["synthetic"]:
                        approved_templates = tokens["style"].get("approved_template_sha256", {})
                        approved_hash = approved_templates.get(ratio) if isinstance(approved_templates, dict) else None
                        if not isinstance(approved_hash, str) or not re.fullmatch(r"[a-f0-9]{64}", approved_hash) or approved_hash != template_digest:
                            errors.append(_issue("TEMPLATE_NOT_APPROVED", None,
                                                 "Template does not match the corporate-approved SHA-256 for this ratio"))
                    _template_preservation_checks(template_file, source, errors)
                    # Native template artwork is inherited and intentionally exempt
                    # from slide-content bans. Its corporate conformity is reviewed
                    # against the guide during activation.
                    warnings.append(_issue("TEMPLATE_REVIEW", None,
                                           "Inherited corporate master artwork and explicit guide exceptions require template visual review."))
            elif not data.document["synthetic"]:
                errors.append(_issue("TEMPLATE_REQUIRED", None, "Real-data decks must build on a corporate template"))
        _compare_scene(prs, expected, errors, tokens["palette"])
        _structural_checks(prs, spec, tokens, ratio, errors, warnings)
        _configured_checks(prs, tokens, errors)
        report["structural_passed"] = not errors
    except (DeckError, KeyError, TypeError, ValueError, OSError, zipfile.BadZipFile,
            PackageNotFoundError, XMLSyntaxError, ET.ParseError) as exc:
        errors.append(_issue("INPUT_OR_DATA_INVALID", None, str(exc)))

    if rendered_dir is not None and prs is not None:
        try:
            report["render"] = _manual_render(rendered_dir, source, len(prs.slides), prs.slide_width / prs.slide_height)
            warnings.append(_issue("MANUAL_RENDER", None,
                                   "Slides were exported by hand from PowerPoint. The checker verified count, aspect ratio, size and freshness only; text-bounds measurement was not available."))
        except (RuntimeError, OSError, ValueError) as exc:
            report["render"] = {"status": "failed", "renderer": "manual-powerpoint-export", "message": str(exc)}
            errors.append(_issue("RENDER_FAILED", None, str(exc)))
    elif render and prs is not None:
        try:
            report["render"] = render_slides(source, directory / "slides", renderer=renderer,
                                              expected_count=len(prs.slides))
            for bounds in report["render"].get("metrics", {}).get("text_bounds", []):
                if (bounds["text_height"] > bounds["available_height"] + 2 or
                        bounds["text_width"] > bounds["available_width"] + 2):
                    errors.append(_issue("RENDERED_TEXT_OVERFLOW", bounds["slide"],
                                         f"{bounds['name']}: PowerPoint reports text beyond its bounds"))
        except (OSError, ValueError, RuntimeError, ImportError) as exc:
            report["render"] = {"status": "failed", "renderer": renderer, "message": str(exc)}
            errors.append(_issue("RENDER_FAILED", None, str(exc)))
    elif not render and rendered_dir is None:
        warnings.append(_issue("RENDER_SKIPPED", None, "Structural-only result; this is not release verification"))

    # Collapse identical run-level font findings without hiding distinct failures.
    for key in ("errors", "warnings"):
        seen = set()
        report[key] = [item for item in report[key]
                       if not ((identity := (item["code"], item["slide"], item["message"])) in seen or seen.add(identity))]
    report["passed"] = not report["errors"]
    report["status"] = ("FAILED" if not report["passed"] else "PASSED_MANUAL_RENDER" if rendered_dir is not None
                        else "PASSED" if render else "STRUCTURAL_ONLY")
    _write_report(report, directory)
    return report


_FIXES = {
    "INPUT_OR_DATA_INVALID": "Correct the spec/source/config rule recorded in report.json, then rebuild.",
    "BUILD_HASH_MISMATCH": "Rebuild from the current spec, source and brand config.",
    "MANIFEST_MISSING": "Rebuild to create the required .manifest.json sidecar.",
    "FONT_TOO_SMALL": "Shorten or split the content; restore the configured minimum font size.",
    "TEXT_OVERFLOW": "Shorten or split the overflowing text; keep the font floor.",
    "OFF_SLIDE": "Move the object inside its configured slide bounds.",
    "OBJECT_OVERLAP": "Separate the overlapping objects in the configured layout.",
    "OFF_TOKEN_FONT": "Use the font defined in the brand config, then rebuild.",
    "OFF_PALETTE_COLOR": "Use colors defined in the brand config, then rebuild.",
    "EMPTY_PLACEHOLDER": "Populate or remove the empty placeholder.",
    "MISSING_OBJECT": "Restore the required object or source footnote, then rebuild.",
    "CONTENT_MISMATCH": "Rebuild the slide from its current source-bound spec.",
    "CHART_AS_IMAGE": "Rebuild the chart as a native editable PowerPoint chart.",
    "OBJECT_TYPE": "Restore the native object required by the slide spec.",
    "BRAND_BANNED_PHRASE": "Remove the configured banned phrase identified in report.json.",
    "BRAND_TEXT_LENGTH": "Shorten the text to check_rules.max_text_chars.",
    "BRAND_FOOTER_REQUIRED": "Restore check_rules.required_footer_words in the footer.",
    "RENDER_FAILED": "Fix the renderer/export issue recorded in report.json and rerun.",
}

_GENERATED_OBJECT = re.compile(
    r"\bppt-decks:(title|subtitle|source|footer|page|takeaway|chart(?:_[12])?|table(?:_note)?|"
    r"peer_(?:chart|table|note)|bridge(?:_note)?|label_[12]|summary_(?:lead_)?[1-9]|"
    r"kpi_[1-9]_(?:value|label|caption)|rule_[a-z_1-9]+)(?=[:\s]|$)")


def short_issues(errors, limit=8):
    """Bound stdout; the full error list remains in the on-disk report."""
    unique, seen = [], set()
    for issue in errors:
        key = (issue["slide"], issue["code"])
        if key in seen:
            continue
        seen.add(key)
        code = issue["code"]
        fix = _FIXES.get(code)
        if fix is None:
            fix = ("Correct the source mapping and rebuild the native chart/table."
                   if code.startswith(("CHART_", "TABLE_DATA")) else
                   "Correct this rule using report.json, then rebuild and check again.")
        if match := _GENERATED_OBJECT.search(issue.get("message", "")):
            fix = f"{match.group(1)}: {fix}"
        unique.append({"slide": issue["slide"], "code": code, "fix": fix})
    shown = unique[:limit]
    if len(unique) > limit:
        shown.append({"slide": None, "code": "MORE_ISSUES",
                      "fix": f"See report.json for {len(unique) - limit} additional slide/code findings."})
    return shown


class _CompactParser(argparse.ArgumentParser):
    def error(self, message):
        print(json.dumps([{"slide": None, "code": "ARGUMENT_INVALID",
                           "fix": " ".join(message.split())[:180] + "; see --help."}], separators=(",", ":")))
        raise SystemExit(2)


def main():
    parser = _CompactParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("--spec", type=Path, required=True)
    parser.add_argument("--tokens", "--brand", dest="tokens", type=Path)
    parser.add_argument("--output-dir", type=Path)
    parser.add_argument("--renderer", choices=("auto", "libreoffice", "powerpoint"), help="Opt in to rendering with this backend")
    parser.add_argument("--render", action="store_true", help="Opt in to rendering (otherwise checks are structural only)")
    parser.add_argument("--no-render", action="store_true", help="Explicit structural check (the default)")
    parser.add_argument("--lint-only", action="store_true", help="Alias for --no-render")
    parser.add_argument("--rendered-dir", type=Path,
                        help="Folder of PNGs exported by hand from desktop PowerPoint (File > Export > PNG, all slides) when no automated renderer is permitted")
    args = parser.parse_args()
    try:
        result = check_deck(args.pptx, args.spec, args.tokens,
                            render=bool(args.render or args.renderer) and not (args.no_render or args.lint_only or args.rendered_dir),
                            renderer=args.renderer or "auto", output_dir=args.output_dir, rendered_dir=args.rendered_dir)
    except Exception:
        # Malformed packages and filesystem failures must not flood model context.
        directory = args.output_dir or args.pptx.parent / f"{args.pptx.stem}-check"
        logged = False
        try:
            directory.mkdir(parents=True, exist_ok=True)
            (directory / "error.log").write_text(traceback.format_exc(), encoding="utf-8")
            logged = True
        except OSError:
            pass
        print(json.dumps([{"slide": None, "code": "CHECK_FAILED",
                           "fix": "Inspect error.log in the check output directory." if logged else
                           "Make the check output directory writable and verify the input files, then rerun."}], separators=(",", ":")))
        raise SystemExit(1)
    print("PASS" if result["passed"] else json.dumps(short_issues(result["errors"]), separators=(",", ":")))
    raise SystemExit(0 if result["passed"] else 1)


if __name__ == "__main__":
    main()
