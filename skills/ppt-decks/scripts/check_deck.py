"""Validate deck contents against sources, inspect native objects, and render PNGs.

Structural estimates do not replace inspecting every rendered slide. Check output
contains that limitation explicitly. A missing renderer is a release-check error.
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
import xml.etree.ElementTree as ET
import zipfile

from pptx import Presentation
from pptx.exc import PackageNotFoundError
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from lxml.etree import XMLSyntaxError
from deck_core import DeckError, compile_deck, load_bundle, read_json, sha256
from render_slides import RenderError, render_slides

EMU = 914400
NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
      "s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
DEFAULT_TOKENS = Path(__file__).resolve().parents[1] / "tokens/design_tokens.json"
FILLER = ("unlocking potential", "strategic overview", "seamless integration",
          "synergy", "game-changing", "transformative excellence", "leverage synergies")
TOPIC_TITLES = {"overview", "financial overview", "key metrics", "executive summary",
                "margin review", "peer analysis", "funding update", "net interest margin",
                "performance highlights", "key takeaways", "business update"}


def _issue(code, slide, message):
    return {"code": code, "slide": slide, "message": message}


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


def _chart_presentation_checks(chart, wanted, number, name, errors):
    """Check visible labels as well as numeric caches and editable workbooks."""
    root = chart._chartSpace
    expected_format = wanted["number_format"]
    category_labels = wanted["chart_kind"] == "bridge" and wanted.get("label_mode") == "category"
    format_nodes = root.findall(".//c:numFmt", NS)
    # The builder sets an explicit, unlinked format on both the value axis and
    # plot-level labels. Implicit formats can change meaning when Office updates.
    value_axes = root.findall(".//c:valAx", NS)
    plot = chart.plots[0]._element
    global_labels = plot.find("c:dLbls", NS)
    required_formats = [axis.find("c:numFmt", NS) for axis in value_axes]
    if not category_labels:
        required_formats.append(global_labels.find("c:numFmt", NS) if global_labels is not None else None)
    if (not value_axes or any(node is None for node in required_formats) or
            root.findall(".//c:dispUnits", NS) or
            any(node.get("formatCode") != expected_format or node.get("sourceLinked") != "0"
                for node in format_nodes) or
            any(node.text != expected_format for node in root.findall(".//c:numCache/c:formatCode", NS))):
        errors.append(_issue("CHART_FORMAT_MISMATCH", number,
                             f"{name}: native axis/label formats must explicitly match {expected_format!r}"))
    if root.findall(".//c:title", NS):
        errors.append(_issue("CHART_LABEL_MISMATCH", number, f"{name}: unexpected chart or axis title"))
    if category_labels:
        # The bridge labels live in native category strings, already checked
        # against source-bound categories and embedded workbook cells. This
        # avoids renderer-dependent placement of labels on thin floating bars.
        if (global_labels is not None or root.findall(".//c:dLbl", NS) or
                root.findall(".//a:t", NS) or any(node.get("val") not in ("0", "false")
                for node in root.findall(".//c:showVal", NS))):
            errors.append(_issue("CHART_LABEL_MISMATCH", number,
                                 f"{name}: bridge uses source-bound category labels; value-label overrides are prohibited"))
        return
    if global_labels is None or global_labels.find("c:showVal", NS) is None or global_labels.find("c:showVal", NS).get("val") != "1":
        errors.append(_issue("CHART_LABEL_MISMATCH", number, f"{name}: expected native data labels are missing or hidden"))
    if global_labels is not None and global_labels.findall("c:dLbl", NS):
        errors.append(_issue("CHART_LABEL_MISMATCH", number, f"{name}: unexpected plot-level point-label overrides"))
    # No percentage-of-total calculations or extra label text are requested by
    # this spec. Percentage units are controlled by number_format instead.
    for flag in ("showPercent", "showBubbleSize", "showCatName", "showSerName"):
        if any(node.get("val") not in ("0", "false") for node in root.findall(f".//c:{flag}", NS)):
            errors.append(_issue("CHART_LABEL_MISMATCH", number, f"{name}: unrequested {flag} label is enabled"))
    if wanted["chart_kind"] != "bridge":
        if root.findall(".//c:dLbl", NS) or root.findall(".//a:t", NS):
            errors.append(_issue("CHART_LABEL_MISMATCH", number,
                                 f"{name}: custom data-label text is not source-bound for this chart"))
        return
    errors.append(_issue("CHART_LABEL_MISMATCH", number,
                         f"{name}: bridge must use the supported source-bound category-label mode"))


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


def _compare_scene(actual, expected, errors):
    from pptx.enum.chart import XL_CHART_TYPE
    chart_types = {"line": XL_CHART_TYPE.LINE, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
                   "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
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
            if shape.has_chart:
                try:
                    _chart_presentation_checks(shape.chart, wanted, number, name, errors)
                    if shape.chart.chart_type != chart_types[wanted["chart_kind"]]:
                        errors.append(_issue("CHART_TYPE_MISMATCH", number, f"{name}: chart type differs from spec"))
                    expected_values = [(wanted["categories"], [
                        (series["name"], [Decimal(str(value)) for value in series["values"]])
                        for series in wanted["series"]])]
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


def _structural_checks(prs, spec, tokens, ratio, errors, warnings):
    config = tokens["ratios"][ratio]
    width, height = config["width"], config["height"]
    grid = float(tokens.get("spacing", {}).get("grid", 0.05))
    family = tokens.get("font", {}).get("family", "Arial")
    types = [item.get("type", "") for item in spec.get("slides", [])]
    for number, slide in enumerate(prs.slides, 1):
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
            if x < -0.005 or y < -0.005 or x + w > width + 0.005 or y + h > height + 0.005:
                errors.append(_issue("OFF_SLIDE", number, f"{name}: element exceeds slide bounds"))
            if grid and any(abs(value / grid - round(value / grid)) * grid > 0.012 for value in (x, y, w, h)):
                errors.append(_issue("OFF_GRID", number, f"{name}: element does not follow the {grid:g}-inch grid"))
            if abs(shape.rotation) > 0.01:
                errors.append(_issue("ROTATED_ELEMENT", number, f"{name}: rotated elements are not supported"))
            xml = shape._element.xml
            for tag, code in (("gradFill", "GRADIENT"), ("outerShdw", "SHADOW"), ("innerShdw", "SHADOW"),
                              ("scene3d", "THREE_DIMENSIONAL"), ("sp3d", "THREE_DIMENSIONAL")):
                if f":{tag}" in xml:
                    errors.append(_issue(code, number, f"{name}: decorative {tag} is prohibited"))
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                errors.append(_issue("UNAPPROVED_IMAGE", number, f"{name}: slide-level images need a verified corporate-template exception"))
            if shape.has_text_frame:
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
                    if lower.strip().rstrip(".") in TOPIC_TITLES or len(shape.text.split()) < 4 or shape.text.strip().endswith("?"):
                        errors.append(_issue("NON_ACTION_TITLE", number, f"{name}: title does not state a clear takeaway"))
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
                for node in chart._chartSpace.iter():
                    if node.tag.endswith("}rPr") or node.tag.endswith("}defRPr"):
                        size = node.get("sz")
                        if size is not None and float(size) / 100 < tokens.get("font", {}).get("min_chart", 12):
                            errors.append(_issue("FONT_TOO_SMALL", number, f"{name}: chart label is below minimum font size"))
                for plot in chart.plots:
                    if len(plot.categories) > tokens.get("chart", {}).get("max_categories", 8):
                        errors.append(_issue("CHART_DENSITY", number, f"{name}: too many categories"))
        if text_words > 145:
            errors.append(_issue("TEXT_DENSITY", number, f"{text_words} narrative words exceed the supported slide capacity"))
    warnings.append(_issue("VISUAL_REVIEW_REQUIRED", None,
                           "Inspect every rendered PNG for title/evidence agreement, legibility, crowding, alignment, and corporate template fidelity. Static lint cannot certify these."))


def _write_report(report, directory):
    directory.mkdir(parents=True, exist_ok=True)
    report_path = directory / "report.json"
    report["report_path"] = str(report_path)
    report_path.write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
    lines = [f"# Deck check: {report['status']}", "", f"Deck: {report['pptx']}",
             f"Slides: {report.get('slide_count', 0)}", f"Ratio: {report.get('ratio', 'unknown')}",
             f"Render: {report['render']['status']}", ""]
    for label, key in (("Failures", "errors"), ("Review notes", "warnings")):
        lines += [f"## {label}", ""]
        lines += [f"- {issue['code']} (slide {issue['slide'] or 'all'}): {issue['message']}"
                  for issue in report[key]] or ["None."]
        lines.append("")
    lines += ["A passing automated check verifies the supported structural/data contract and rendering completion.",
              "It does not certify the meaning, visual quality, or corporate approval of a deck.",
              "Inspect every rendered PNG and record acceptance in the build's visual-review record.", ""]
    (directory / "report.md").write_text("\n".join(lines), encoding="utf-8")


def check_deck(pptx_path, spec_path, tokens_path=None, render=True, renderer="auto", output_dir=None):
    """Return/write a report. render=False is a structural test, never release QA."""
    source = Path(pptx_path).resolve()
    spec_file = Path(spec_path).resolve()
    token_file = Path(tokens_path or DEFAULT_TOKENS).resolve()
    directory = Path(output_dir).resolve() if output_dir else source.parent / f"{source.stem}-check"
    report = {"schema_version": 1, "pptx": str(source), "spec": str(spec_file),
              "tokens": str(token_file), "passed": False, "structural_passed": False,
              "status": "FAILED", "errors": [], "warnings": [],
              "render": {"status": "not_requested" if not render else "not_run"},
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
        _compare_scene(prs, expected, errors)
        _structural_checks(prs, spec, tokens, ratio, errors, warnings)
        report["structural_passed"] = not errors
    except (DeckError, KeyError, TypeError, ValueError, OSError, zipfile.BadZipFile,
            PackageNotFoundError, XMLSyntaxError, ET.ParseError) as exc:
        errors.append(_issue("INPUT_OR_DATA_INVALID", None, str(exc)))

    if render and prs is not None:
        try:
            report["render"] = render_slides(source, directory / "slides", renderer=renderer,
                                              expected_count=len(prs.slides))
            for bounds in report["render"].get("metrics", {}).get("text_bounds", []):
                if (bounds["text_height"] > bounds["available_height"] + 2 or
                        bounds["text_width"] > bounds["available_width"] + 2):
                    errors.append(_issue("RENDERED_TEXT_OVERFLOW", bounds["slide"],
                                         f"{bounds['name']}: PowerPoint reports text beyond its bounds"))
        except (RenderError, OSError, ValueError, RuntimeError) as exc:
            report["render"] = {"status": "failed", "renderer": renderer, "message": str(exc)}
            errors.append(_issue("RENDER_FAILED", None, str(exc)))
    elif not render:
        warnings.append(_issue("RENDER_SKIPPED", None, "Structural-only result; this is not release verification"))

    # Collapse identical run-level font findings without hiding distinct failures.
    for key in ("errors", "warnings"):
        seen = set()
        report[key] = [item for item in report[key]
                       if not ((identity := (item["code"], item["slide"], item["message"])) in seen or seen.add(identity))]
    report["passed"] = not report["errors"]
    report["status"] = "PASSED" if report["passed"] and render else "STRUCTURAL_ONLY" if report["passed"] else "FAILED"
    _write_report(report, directory)
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("--spec", type=Path, required=True)
    parser.add_argument("--tokens", type=Path)
    parser.add_argument("--output-dir", type=Path)
    parser.add_argument("--renderer", choices=("auto", "libreoffice", "powerpoint"), default="auto")
    parser.add_argument("--no-render", action="store_true", help="Skip rendering; returns nonzero because release QA is incomplete")
    parser.add_argument("--lint-only", action="store_true", help="Explicit structural-only check; may return zero without a render")
    args = parser.parse_args()
    result = check_deck(args.pptx, args.spec, args.tokens,
                        render=not (args.no_render or args.lint_only), renderer=args.renderer,
                        output_dir=args.output_dir)
    print(f"{result['status']}: {len(result['errors'])} errors; report {result['report_path']}")
    for issue in result["errors"]:
        print(f"  {issue['code']} [slide {issue['slide'] or 'all'}]: {issue['message']}")
    raise SystemExit(0 if result["passed"] and (not args.no_render or args.lint_only) else 1)


if __name__ == "__main__":
    main()
