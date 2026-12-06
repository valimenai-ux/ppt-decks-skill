#!/usr/bin/env python3
"""Inventory a local corporate PPTX without copying its artwork or uploading data.

This is evidence for style-guide interpretation, not automatic brand approval.
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path, PurePosixPath
import re
from zipfile import BadZipFile, ZipFile

from lxml import etree

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}


def under(path: Path, parent: Path) -> bool:
    try:
        path.relative_to(parent)
        return True
    except ValueError:
        return False


def inventory(path: Path) -> dict:
    report = {"input_name": path.name, "limitations": [
        "Explicit XML values may be inherited or overridden; inspect the rendered guide and template.",
        "Logo geometry is inventoried; image artwork is not copied or inferred.",
        "Extracted text may contain confidential corporate rules. Keep this inventory on the corporate machine.",
        "Interpret approved usage, chart/table rules, classification and disclaimers manually; do not infer approval from frequency."],
        "slide_size": {}, "themes": [], "parts": [], "charts": [], "table_styles": []}
    with ZipFile(path) as archive:
        for name in archive.namelist():
            if not name.endswith(".xml"):
                continue
            if name == "ppt/presentation.xml":
                root = etree.fromstring(archive.read(name))
                size = root.find("p:sldSz", NS)
                if size is not None:
                    report["slide_size"] = {"width_in": int(size.get("cx")) / 914400,
                                             "height_in": int(size.get("cy")) / 914400}
            if re.fullmatch(r"ppt/theme/theme\d+\.xml", name):
                root = etree.fromstring(archive.read(name))
                colors = []
                for element in root.xpath(".//a:clrScheme/*", namespaces=NS):
                    colors.append({"slot": etree.QName(element).localname,
                                   "values": [dict(child.attrib) for child in element]})
                report["themes"].append({"part": name, "name": root.get("name"),
                    "fonts": [dict(element.attrib) for element in root.xpath(".//a:fontScheme//*", namespaces=NS) if element.get("typeface")],
                    "colors": colors})
            if re.fullmatch(r"ppt/charts/chart\d+\.xml", name):
                root = etree.fromstring(archive.read(name))
                report["charts"].append({"part": name,
                    "chart_types": [etree.QName(element).localname for element in root.xpath(".//c:plotArea/*", namespaces=NS)],
                    "style_ids": root.xpath(".//c:style/@val", namespaces=NS),
                    "fonts": sorted(set(root.xpath(".//a:latin/@typeface", namespaces=NS))),
                    "sizes_pt": sorted({int(value) / 100 for value in root.xpath(".//a:rPr/@sz | .//a:defRPr/@sz | .//a:endParaRPr/@sz", namespaces=NS)}),
                    "colors": sorted(set(root.xpath(".//a:srgbClr/@val | .//a:schemeClr/@val", namespaces=NS))),
                    "settings": [{"name": etree.QName(element).localname, **dict(element.attrib)} for element in root.xpath(".//*[@val]", namespaces=NS)]})
            if name == "ppt/tableStyles.xml":
                report["table_styles"].append(archive.read(name).decode("utf-8"))
            if not re.fullmatch(r"ppt/(slides/slide|slideMasters/slideMaster|slideLayouts/slideLayout|notesSlides/notesSlide)\d+\.xml", name):
                continue
            root = etree.fromstring(archive.read(name))
            shapes = []
            for shape in root.xpath(".//p:spTree/p:sp | .//p:spTree/p:pic | .//p:spTree/p:graphicFrame", namespaces=NS):
                text = shape.xpath(".//a:t/text()", namespaces=NS)
                positions = [dict(element.attrib) for element in shape.xpath(".//a:xfrm/* | .//p:xfrm/*", namespaces=NS)]
                props = shape.xpath(".//p:cNvPr", namespaces=NS)
                shapes.append({"kind": etree.QName(shape).localname,
                    "name": props[0].get("name") if props else None,
                    "text": text, "position_emu": positions,
                    "image_relationship_ids": shape.xpath(".//a:blip/@r:embed", namespaces=NS),
                    "placeholders": [dict(element.attrib) for element in shape.xpath(".//p:ph", namespaces=NS)],
                    "table_style_ids": shape.xpath(".//a:tableStyleId/text()", namespaces=NS),
                    "table_settings": [dict(element.attrib) for element in shape.xpath(".//a:tblPr | .//a:tr | .//a:gridCol", namespaces=NS)],
                    "fonts": sorted(set(shape.xpath(".//a:latin/@typeface | .//a:ea/@typeface | .//a:cs/@typeface", namespaces=NS))),
                    "sizes_pt": sorted({int(value) / 100 for value in shape.xpath(".//a:rPr/@sz | .//a:defRPr/@sz | .//a:endParaRPr/@sz", namespaces=NS)}),
                    "colors": sorted(set(shape.xpath(".//a:srgbClr/@val | .//a:schemeClr/@val | .//a:sysClr/@lastClr", namespaces=NS)))})
            common = root.find("p:cSld", NS)
            part_path = PurePosixPath(name)
            rel_name = str(part_path.parent / "_rels" / (part_path.name + ".rels"))
            relationships = []
            if rel_name in archive.namelist():
                relationships = [dict(element.attrib) for element in etree.fromstring(archive.read(rel_name))]
            report["parts"].append({"part": name, "name": common.get("name") if common is not None else None,
                "layout_type": root.get("type"), "shapes": shapes,
                "relationships": relationships,
                "all_text": root.xpath(".//a:t/text()", namespaces=NS),
                "default_text_styles_xml": [etree.tostring(element, encoding="unicode") for element in root.xpath(".//p:txStyles", namespaces=NS)]})
        report["chart_parts"] = [name for name in archive.namelist() if re.fullmatch(r"ppt/charts/chart\d+\.xml", name)]
        report["media_names"] = [name for name in archive.namelist() if name.startswith("ppt/media/")]
    return report


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args()
    if args.input.suffix.lower() != ".pptx":
        parser.error("Input must be a .pptx guide or template")
    repo = next((parent for parent in Path(__file__).resolve().parents
                 if (parent / ".claude" / "skills" / "ppt-decks" / "SKILL.md").is_file()), Path(__file__).resolve().parents[4])
    output = args.output.expanduser().resolve()
    if under(output, repo) and not under(output, repo / "corporate-local"):
        parser.error("Inventory output must be outside this repository or inside its ignored corporate-local directory")
    if output == args.input.resolve():
        parser.error("Output must not replace the input")
    try:
        result = inventory(args.input)
        output.parent.mkdir(parents=True, exist_ok=True)
        output.write_text(json.dumps(result, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    except (OSError, ValueError, BadZipFile, etree.XMLSyntaxError) as exc:
        parser.exit(2, f"extract_style: {exc}\n")
    print(f"Inventory saved locally: {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
