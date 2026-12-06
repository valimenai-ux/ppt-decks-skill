"""Inventory PPTX structure without reading text, chart values, names, or filenames.

Font output is an allowlist of standard family names: arbitrary custom typefaces
are counted as withheld. Layout indices are zero-based within each master;
master 0 layout indices match Presentation.slide_layouts. Geometry is in inches.
Identical master/layout geometry is stored once in master_profiles; each deck
records its master index, profile ID, and layout_usage by zero-based index.
Pattern geometry is normalized to slide width/height, with at most 32 distinct
boxes per pattern. Font style frequencies count explicit OOXML attributes;
inherited sizes and weights are not resolved.
Bottom-text candidates are location hints, never evidence of source semantics.
"""
from __future__ import annotations

import argparse
from collections import Counter
import hashlib
from io import BytesIO
import json
import math
from pathlib import Path
import re

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml import parse_xml

EMU_PER_INCH = 914400
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
# A regex alone permits customer names to masquerade as typefaces.
FONT_NAMES = {
    name.casefold(): name for name in (
        "Aptos", "Aptos Display", "Aptos Narrow", "Arial", "Arial Narrow", "Arial Black",
        "Calibri", "Calibri Light", "Cambria", "Cambria Math", "Candara", "Century Gothic",
        "Consolas", "Constantia", "Corbel", "Courier New", "Franklin Gothic Medium",
        "Garamond", "Georgia", "Helvetica", "Helvetica Neue", "Impact", "Inter",
        "Liberation Sans", "Liberation Serif", "Lucida Sans Unicode", "Noto Sans",
        "Noto Serif", "Palatino Linotype", "Roboto", "Segoe UI", "Symbol", "Tahoma",
        "Times New Roman", "Trebuchet MS", "Verdana", "Webdings", "Wingdings",
    )
}
THEME_FONTS = {"+mj-lt", "+mn-lt", "+mj-ea", "+mn-ea", "+mj-cs", "+mn-cs"}
SCHEME_COLORS = {"accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "bg1", "bg2",
                 "tx1", "tx2", "dk1", "dk2", "lt1", "lt2", "hlink", "folHlink", "phClr"}
PLACEHOLDER_ROLES = {"title", "body", "ctrTitle", "subTitle", "dt", "sldNum", "ftr", "hdr", "obj",
                     "chart", "tbl", "clipArt", "dgm", "media", "sldImg", "pic"}
CHART_TYPES = {"areaChart", "area3DChart", "barChart", "bar3DChart", "bubbleChart", "doughnutChart",
               "lineChart", "line3DChart", "ofPieChart", "pieChart", "pie3DChart", "radarChart",
               "scatterChart", "stockChart", "surfaceChart", "surface3DChart"}


class InventoryError(RuntimeError):
    """A content-free failure suitable for stdout or stderr."""


def _box(shape):
    return [round(int(value or 0) / EMU_PER_INCH, 3)
            for value in (shape.left, shape.top, shape.width, shape.height)]


def _role(shape):
    if not shape.is_placeholder:
        return None
    ph = next(shape.element.iter(P + "ph"), None)
    if ph is None:
        return None
    value = ph.get("type", "obj")
    return value if value in PLACEHOLDER_ROLES else "other"


def _placeholders(shapes):
    result = []
    for shape in shapes:
        if shape.is_placeholder:
            result.append({"idx": int(shape.placeholder_format.idx), "role": _role(shape), "box": _box(shape)})
    return result


def _compose(left, right):
    a, b, c, d, e, f = left
    g, h, i, j, k, l = right
    return (a*g + c*h, b*g + d*h, a*i + c*j, b*i + d*j, a*k + c*l + e, b*k + d*l + f)


def _orientation(shape, x, y, width, height):
    angle = math.radians(shape.rotation)
    cosine, sine = math.cos(angle), math.sin(angle)
    center_x, center_y = x + width / 2, y + height / 2
    return (cosine, sine, -sine, cosine,
            center_x - cosine * center_x + sine * center_y,
            center_y - sine * center_x - cosine * center_y)


def _walk(shapes, parent=(1, 0, 0, 1, 0, 0)):
    """Yield slide-space bounding boxes, including scaled/rotated group children."""
    for shape in shapes:
        x, y, width, height = (int(v or 0) for v in (shape.left, shape.top, shape.width, shape.height))
        orientation = _orientation(shape, x, y, width, height)
        a, b, c, d, e, f = _compose(parent, orientation)
        corners = [(a*px + c*py + e, b*px + d*py + f)
                   for px, py in ((x, y), (x + width, y), (x, y + height), (x + width, y + height))]
        left, top = min(p[0] for p in corners), min(p[1] for p in corners)
        box = [left, top, max(p[0] for p in corners) - left, max(p[1] for p in corners) - top]
        yield shape, box
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            xfrm = shape.element.find(P + "grpSpPr").find(A + "xfrm")
            offset, extent = xfrm.find(A + "chOff"), xfrm.find(A + "chExt")
            child_x, child_y = int(offset.get("x")), int(offset.get("y"))
            child_w, child_h = int(extent.get("cx")), int(extent.get("cy"))
            sx, sy = width / child_w if child_w else 1, height / child_h if child_h else 1
            fx = -1 if xfrm.get("flipH") in {"1", "true"} else 1
            fy = -1 if xfrm.get("flipV") in {"1", "true"} else 1
            flip = (fx, 0, 0, fy, (2*x + width) if fx == -1 else 0, (2*y + height) if fy == -1 else 0)
            child = (sx, 0, 0, sy, x - sx * child_x, y - sy * child_y)
            yield from _walk(shape.shapes, _compose(parent, _compose(orientation, _compose(flip, child))))


def _style(root, fonts, colors, scheme, withheld, sizes, weights):
    # Deliberately inspect only these attributes; never XML text or arbitrary names.
    for element in root.iter():
        if element.tag in {A + "latin", A + "ea", A + "cs", A + "sym"}:
            name = element.get("typeface", "")
            if name.casefold() in FONT_NAMES:
                fonts[FONT_NAMES[name.casefold()]] += 1
            elif name in THEME_FONTS:
                fonts[name] += 1
            elif name:
                withheld["font_references"] += 1
        elif element.tag in {A + "srgbClr", A + "sysClr"}:
            value = element.get("val" if element.tag == A + "srgbClr" else "lastClr", "")
            if re.fullmatch(r"[0-9a-fA-F]{6}", value):
                colors[value.upper()] += 1
        elif element.tag == A + "schemeClr":
            value = element.get("val")
            if value in SCHEME_COLORS:
                scheme[value] += 1
        elif element.tag in {A + "rPr", A + "defRPr", A + "endParaRPr"}:
            size = element.get("sz", "")
            if re.fullmatch(r"[0-9]{1,6}", size) and 0 < int(size) <= 400000:
                sizes[f"{int(size) / 100:g}"] += 1
            weight = element.get("b")
            if weight in {"1", "true", "0", "false"}:
                weights["bold" if weight in {"1", "true"} else "regular"] += 1


def _charts(shape):
    if not shape.has_chart:
        return []
    return sorted({element.tag[len(C):] for element in shape.chart.element.iter()
                   if element.tag.startswith(C) and element.tag[len(C):] in CHART_TYPES})


def _counts(counter, limit=None):
    pairs = sorted(counter.items(), key=lambda pair: (-pair[1], pair[0]))
    return dict(pairs[:limit] if limit is not None else pairs)


def inventory_decks(folder) -> dict:
    folder = Path(folder)
    if not folder.is_dir():
        raise InventoryError("A folder of PPTX files is required")
    files = sorted(path for path in folder.rglob("*") if path.is_file() and path.suffix.lower() == ".pptx"
                   and not path.name.startswith(("~$", "._")))
    if not files:
        raise InventoryError("No PPTX files found")
    fonts, colors, scheme, withheld, charts, sizes, weights = (Counter() for _ in range(7))
    patterns, footer_boxes, footer_roles = Counter(), Counter(), Counter()
    decks, failed, bottom_slides, total_slides = [], 0, 0, 0
    for number, path in enumerate(files, 1):
        try:
            source_bytes = path.read_bytes()
            prs = Presentation(BytesIO(source_bytes))
            source_sha256 = hashlib.sha256(source_bytes).hexdigest()
            width, height = int(prs.slide_width), int(prs.slide_height)
            if width <= 0 or height <= 0:
                raise ValueError("invalid dimensions")
            master_map, layout_map, masters = {}, {}, []
            for mi, master in enumerate(prs.slide_masters):
                master_info = {"index": mi, "slides": 0, "placeholders": _placeholders(master.shapes), "layouts": []}
                master_map[master.part.partname] = master_info
                for li, layout in enumerate(master.slide_layouts):
                    info = {"index": li, "slides": 0, "placeholders": _placeholders(layout.shapes)}
                    master_info["layouts"].append(info)
                    layout_map[layout.part.partname] = info
                masters.append(master_info)
            local_patterns, local_charts, local_footers, local_roles = (Counter() for _ in range(4))
            local_bottom = 0
            for slide in prs.slides:
                layout_map[slide.slide_layout.part.partname]["slides"] += 1
                master_map[slide.slide_layout.slide_master.part.partname]["slides"] += 1
                kinds, zones, slide_charts, geometry = (Counter() for _ in range(4))
                has_title, has_bottom = False, False
                for shape, box in _walk(slide.shapes):
                    role = _role(shape)
                    has_title |= role in {"title", "ctrTitle"}
                    if shape.has_chart:
                        kind = "chart"
                        slide_charts.update(_charts(shape))
                    elif shape.has_table:
                        kind = "table"
                    elif shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                        kind = "group"
                    elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                        kind = "picture"
                    elif shape.has_text_frame:
                        kind = "text"
                    else:
                        kind = "other"
                    kinds[kind] += 1
                    normalized = [round(v / d, 3) for v, d in zip(box, (width, height, width, height))]
                    geometry[json.dumps({"kind": kind, "role": role or "none", "box": normalized},
                                        sort_keys=True, separators=(",", ":"))] += 1
                    y = box[1] / height
                    zones["top" if y < .2 else "bottom" if y >= .8 else "middle"] += 1
                    if role in {"ftr", "sldNum", "dt"}:
                        local_roles[role] += 1
                    if shape.has_text_frame and (y >= .8 or role in {"ftr", "sldNum", "dt"}):
                        has_bottom = True
                        local_footers[json.dumps({"role": role or "bottom_text_candidate", "box": normalized}, separators=(",", ":"))] += 1
                geometry_items = sorted(geometry.items(), key=lambda pair: (-pair[1], pair[0]))
                signature = {"aspect": round(width / height, 3), "shapes": dict(sorted(kinds.items())),
                             "zones": dict(sorted(zones.items())), "title_placeholder": has_title,
                             "charts": dict(sorted(slide_charts.items())),
                             "geometry": [{"count": count, **json.loads(key)} for key, count in geometry_items[:32]],
                             "geometry_omitted": max(0, len(geometry_items) - 32)}
                local_patterns[json.dumps(signature, sort_keys=True, separators=(",", ":"))] += 1
                local_charts.update(slide_charts)
                local_bottom += int(has_bottom)
            # Traverse style-bearing parts, excluding workbooks, notes, metadata, and content values.
            local_fonts, local_colors, local_scheme, local_withheld, local_sizes, local_weights = (Counter() for _ in range(6))
            for part in prs.part.package.iter_parts():
                content_type = part.content_type
                if any(content_type.endswith(suffix) for suffix in (
                    "presentationml.slide+xml", "presentationml.slideMaster+xml", "presentationml.slideLayout+xml",
                    "drawingml.chart+xml", "officedocument.theme+xml",
                )):
                    root = part._element if hasattr(part, "_element") else parse_xml(part.blob)
                    _style(root, local_fonts, local_colors, local_scheme, local_withheld, local_sizes, local_weights)
            fonts.update(local_fonts)
            colors.update(local_colors)
            scheme.update(local_scheme)
            withheld.update(local_withheld)
            sizes.update(local_sizes)
            weights.update(local_weights)
            patterns.update(local_patterns)
            charts.update(local_charts)
            footer_boxes.update(local_footers)
            footer_roles.update(local_roles)
            bottom_slides += local_bottom
            total_slides += len(prs.slides)
            decks.append({"id": f"d{number:03d}", "source_sha256": source_sha256,
                          "size_in": [round(width / EMU_PER_INCH, 3), round(height / EMU_PER_INCH, 3)],
                          "slides": len(prs.slides), "masters": masters})
        except Exception:
            # Parser messages can contain filenames, XML text, or arbitrary attribute values.
            failed += 1
    pattern_items = sorted(patterns.items(), key=lambda pair: (-pair[1], pair[0]))
    footer_items = sorted(footer_boxes.items(), key=lambda pair: (-pair[1], pair[0]))
    profile_ids, profiles = {}, []
    for deck in decks:
        compact_masters = []
        for master in deck["masters"]:
            definition = {"placeholders": master["placeholders"],
                          "layouts": [{"index": layout["index"], "placeholders": layout["placeholders"]}
                                      for layout in master["layouts"]]}
            key = json.dumps(definition, sort_keys=True, separators=(",", ":"))
            if key not in profile_ids:
                profile_ids[key] = f"m{len(profiles) + 1:03d}"
                profiles.append({"id": profile_ids[key], **definition})
            compact_masters.append({"index": master["index"], "profile": profile_ids[key], "slides": master["slides"],
                                    "layout_usage": {str(layout["index"]): layout["slides"]
                                                     for layout in master["layouts"] if layout["slides"]}})
        deck["masters"] = compact_masters
    return {"schema_version": 1, "decks_scanned": len(decks), "decks_failed": failed, "slides": total_slides,
            "decks": decks, "master_profiles": profiles, "fonts": _counts(fonts), "withheld_font_references": withheld["font_references"],
            "font_styles": {"size_pt": _counts(sizes, 32), "sizes_omitted": max(0, len(sizes) - 32),
                            "weight": _counts(weights), "interpretation": "Explicit style attributes; inheritance unresolved"},
            "palette": _counts(colors, 32), "palette_colors_omitted": max(0, len(colors) - 32),
            "theme_color_references": _counts(scheme), "chart_types": _counts(charts),
            "patterns": [{"id": f"p{i:03d}", "slides": count, **json.loads(key)}
                         for i, (key, count) in enumerate(pattern_items[:32], 1)],
            "patterns_omitted": max(0, len(pattern_items) - 32),
            "footer_source_conventions": {"interpretation": "Geometry and placeholder roles only; source semantics unverified",
                "slides_with_bottom_text": bottom_slides, "placeholder_roles": _counts(footer_roles),
                "positions": [{"count": count, **json.loads(key)} for key, count in footer_items[:12]],
                "positions_omitted": max(0, len(footer_items) - 12)}}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("folder", type=Path)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    try:
        result = inventory_decks(args.folder)
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(json.dumps(result, separators=(",", ":")) + "\n", encoding="utf-8")
    except (InventoryError, OSError):
        parser.exit(1, "Inventory failed: check the input folder and output access\n")
    print(json.dumps({key: result[key] for key in ("decks_scanned", "decks_failed", "slides")}, separators=(",", ":")))
    return 1 if result["decks_failed"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
