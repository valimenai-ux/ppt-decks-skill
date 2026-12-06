"""Render one compact slide grid with LibreOffice and optional pypdfium2.

--slides uses one-based slide numbers (for example 1,3). The selected pages are
exported directly to PDF, then rasterized into memory; no per-slide PNGs are
written. The source is never modified. Detailed diagnostics stay in a log file.
"""
from __future__ import annotations

import argparse
import json
import math
from pathlib import Path
import subprocess
import tempfile
import traceback

from pptx import Presentation
from PIL import Image, ImageDraw, ImageOps

from render_slides import RenderError, find_soffice


def _selection(slides, count):
    if slides is None:
        return list(range(1, count + 1))
    if isinstance(slides, str):
        try:
            values = [int(value.strip()) for value in slides.split(",")]
        except ValueError as exc:
            raise RenderError("Use comma-separated slide numbers, such as --slides 1,3") from exc
    else:
        values = list(slides)
    if not values or any(type(value) is not int or value < 1 or value > count for value in values):
        raise RenderError("Selected slide numbers are outside the deck")
    return sorted(set(values))


def _geometry(count, aspect, max_px, columns):
    columns = columns or max(1, min(count, round(math.sqrt(count / aspect))))
    rows = math.ceil(count / columns)
    margin, gap, label = 12, 12, 20
    width_limit = (max_px - 2 * margin - gap * (columns - 1)) / columns
    height_limit = (max_px - 2 * margin - gap * (rows - 1)) / rows - label
    tile_w = math.floor(min(width_limit, height_limit * aspect))
    tile_h = math.floor(tile_w / aspect)
    if tile_w < 16 or tile_h < 16:
        raise RenderError("Too many slides for this grid size; select fewer slides")
    width = 2 * margin + columns * tile_w + (columns - 1) * gap
    height = 2 * margin + rows * (tile_h + label) + (rows - 1) * gap
    return columns, margin, gap, label, tile_w, tile_h, width, height


def render_grid(pptx_path, output, *, slides=None, max_px=1600, columns=None, timeout=120, log_path=None) -> dict:
    source, destination = Path(pptx_path).resolve(), Path(output).resolve()
    log_path = Path(log_path).resolve() if log_path else destination.with_suffix(".log")
    if source == destination or log_path in {source, destination}:
        raise RenderError("Input, grid, and log must be separate files")
    if destination.suffix.lower() != ".png":
        raise RenderError("Grid output must be a .png file")
    destination.parent.mkdir(parents=True, exist_ok=True)
    log_path.parent.mkdir(parents=True, exist_ok=True)
    with log_path.open("w", encoding="utf-8") as log:
        try:
            if source.suffix.lower() != ".pptx" or not source.is_file():
                raise RenderError("A readable PPTX file is required")
            if type(max_px) is not int or not 128 <= max_px <= 1600:
                raise RenderError("--max-px must be between 128 and 1600")
            if type(timeout) is not int or timeout <= 0:
                raise RenderError("--timeout must be a positive integer")
            try:
                prs = Presentation(source)
            except Exception as exc:
                raise RenderError("The PPTX could not be opened; see the log") from exc
            count = len(prs.slides)
            if not count:
                raise RenderError("The deck has no slides")
            selected = _selection(slides, count)
            if columns is not None and (type(columns) is not int or not 1 <= columns <= len(selected)):
                raise RenderError("--columns must be between 1 and the selected slide count")
            soffice = find_soffice()
            if not soffice:
                raise RenderError("LibreOffice is unavailable; install it or set SOFFICE_PATH")
            try:
                import pypdfium2 as pdfium
            except ImportError as exc:
                raise RenderError("Install requirements-render.txt for PDF rasterization") from exc
            # A fresh profile and staging directory prevent stale exports or an open
            # LibreOffice session from satisfying this render.
            with tempfile.TemporaryDirectory(prefix="ppt-grid-", dir=destination.parent) as temporary:
                stage = Path(temporary)
                # Use an opaque filename for renderer output and keep the original read-only.
                staged_source = stage / "input.pptx"
                staged_source.write_bytes(source.read_bytes())
                options = {"PageRange": {"type": "string", "value": ",".join(map(str, selected))},
                           "ExportHiddenSlides": {"type": "boolean", "value": "true"}}
                command = [soffice, f"-env:UserInstallation={(stage / 'profile').as_uri()}", "--headless",
                           "--convert-to", "pdf:impress_pdf_Export:" + json.dumps(options, separators=(",", ":")),
                           "--outdir", str(stage), str(staged_source)]
                log.write("LibreOffice selected pages: " + ",".join(map(str, selected)) + "\n")
                log.flush()
                try:
                    result = subprocess.run(command, stdout=log, stderr=log, timeout=timeout, check=False)
                except subprocess.TimeoutExpired as exc:
                    raise RenderError("LibreOffice timed out; see the log") from exc
                except OSError as exc:
                    raise RenderError("LibreOffice could not start; see the log") from exc
                if result.returncode:
                    raise RenderError("LibreOffice export failed; see the log")
                pdf = stage / "input.pdf"
                if not pdf.is_file() or not pdf.stat().st_size:
                    raise RenderError("LibreOffice produced no PDF; see the log")
                document = pdfium.PdfDocument(str(pdf))
                try:
                    if len(document) != len(selected):
                        raise RenderError("LibreOffice page selection was not honored; see the log")
                    aspect = int(prs.slide_width) / int(prs.slide_height)
                    cols, margin, gap, label, tile_w, tile_h, width, height = _geometry(len(selected), aspect, max_px, columns)
                    grid = Image.new("RGB", (width, height), "#eeeeee")
                    draw = ImageDraw.Draw(grid)
                    for index, slide_number in enumerate(selected):
                        page = document[index]
                        bitmap = None
                        try:
                            page_width, page_height = page.get_size()
                            scale = min(tile_w / page_width, tile_h / page_height)
                            bitmap = page.render(scale=scale)
                            tile = ImageOps.contain(bitmap.to_pil().convert("RGB"), (tile_w, tile_h), Image.Resampling.LANCZOS)
                            x = margin + (index % cols) * (tile_w + gap)
                            y = margin + (index // cols) * (tile_h + label + gap)
                            draw.text((x, y + 2), f"Slide {slide_number}", fill="#333333")
                            grid.paste(tile, (x + (tile_w - tile.width) // 2, y + label + (tile_h - tile.height) // 2))
                            tile.close()
                        finally:
                            if bitmap is not None:
                                bitmap.close()
                            page.close()
                    rendered = stage / "grid.png"
                    grid.save(rendered, format="PNG")
                    grid.close()
                    # Replace only after the new PDF and every selected page rendered.
                    rendered.replace(destination)
                finally:
                    document.close()
            log.write("Grid rendered successfully.\n")
            return {"status": "rendered", "renderer": "libreoffice", "slides": selected,
                    "grid": str(destination), "size_px": [width, height], "log": str(log_path),
                    "visual_review_required": True}
        except Exception as exc:
            traceback.print_exc(file=log)
            if isinstance(exc, RenderError):
                raise
            raise RenderError("Grid rendering failed; see the log") from exc


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--slides", help="One-based slide numbers, for example 1,3")
    parser.add_argument("--max-px", type=int, default=1600)
    parser.add_argument("--columns", type=int)
    parser.add_argument("--timeout", type=int, default=120)
    parser.add_argument("--log", type=Path)
    args = parser.parse_args()
    try:
        result = render_grid(args.pptx, args.output, slides=args.slides, max_px=args.max_px,
                             columns=args.columns, timeout=args.timeout, log_path=args.log)
    except (RenderError, OSError) as exc:
        reason = str(exc) if isinstance(exc, RenderError) else "Cannot access input or output files"
        print(json.dumps({"status": "failed", "reason": reason}, separators=(",", ":")))
        return 1
    print(json.dumps(result, separators=(",", ":")))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
