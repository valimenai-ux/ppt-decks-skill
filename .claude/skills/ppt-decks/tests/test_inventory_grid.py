"""Synthetic-only privacy, inventory, and bounded grid rendering checks."""
import hashlib
import json
from pathlib import Path
import subprocess
import sys
from types import SimpleNamespace

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.text.text import TextFrame
from pptx.util import Inches, Pt
import pytest

import inventory_decks as inventory
import render_grid as grid
from render_slides import RenderError

SECRET = "PRIVATE_CLIENT_SENTINEL"
METRIC = "987654321.123"


def _deck(path, count=3, rich=False):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(10), Inches(7.5)
    prs.slide_layouts[6].name = SECRET + "_LAYOUT"
    prs.slide_masters[0].element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}cSld").set("name", SECRET + "_MASTER")
    for i in range(count):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        body = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
        body.text = f"{SECRET} {METRIC}"
        body.text_frame.paragraphs[0].runs[0].font.name = "Arial"
        body.text_frame.paragraphs[0].runs[0].font.size = Pt(24)
        body.text_frame.paragraphs[0].runs[0].font.bold = True
        body.text_frame.paragraphs[0].runs[0].font.color.rgb = RGBColor.from_string("1A2B3C")
        note = slide.shapes.add_textbox(Inches(1), Inches(6.8), Inches(8), Inches(.3))
        note.text = "Source: " + SECRET + " " + METRIC
        note.text_frame.paragraphs[0].runs[0].font.name = SECRET + "_FONT"
        note.text_frame.paragraphs[0].runs[0].font.size = Pt(8.25)
        note.text_frame.paragraphs[0].runs[0].font.bold = False
        if rich:
            data = CategoryChartData()
            data.categories = [SECRET]
            data.add_series(SECRET, [float(METRIC)])
            slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(2), Inches(5), Inches(3), data)
            table = slide.shapes.add_table(2, 2, Inches(6), Inches(2), Inches(3), Inches(2)).table
            table.cell(0, 0).text = SECRET
            table.cell(1, 0).text = METRIC
        slide.notes_slide.notes_text_frame.text = SECRET + "_NOTES"
    prs.core_properties.title = SECRET + "_METADATA"
    path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(path)
    return path


def test_inventory_excludes_content_names_and_custom_fonts(tmp_path, monkeypatch):
    folder = tmp_path / "input"
    source = _deck(folder / "nested" / (SECRET + ".pptx"), rich=True)
    original = source.read_bytes()
    # A content-reading shortcut fails this test even if its output is later redacted.
    monkeypatch.setattr(TextFrame, "text", property(lambda self: pytest.fail("text was accessed")))
    report = inventory.inventory_decks(folder)
    encoded = json.dumps(report)
    assert SECRET not in encoded and METRIC not in encoded and source.name not in encoded
    assert str(folder) not in encoded
    assert report["decks_scanned"] == 1 and report["decks_failed"] == 0
    assert report["slides"] == 3
    assert report["fonts"]["Arial"] == 3
    assert report["font_styles"]["size_pt"]["24"] >= 3
    assert report["font_styles"]["size_pt"]["8.25"] == 3
    assert report["font_styles"]["weight"]["bold"] >= 3
    assert report["font_styles"]["weight"]["regular"] >= 3
    assert report["withheld_font_references"] >= 3
    assert report["palette"]["1A2B3C"] == 3
    assert report["chart_types"] == {"barChart": 3}
    assert report["patterns"][0]["slides"] == 3
    assert report["patterns"][0]["shapes"]["chart"] == 1
    assert report["patterns"][0]["shapes"]["table"] == 1
    assert {"count": 1, "kind": "text", "role": "none", "box": [.1, .133, .8, .133]} in report["patterns"][0]["geometry"]
    assert report["decks"][0]["source_sha256"] == hashlib.sha256(original).hexdigest()
    master = report["decks"][0]["masters"][0]
    assert master["index"] == 0 and master["slides"] == 3
    assert master["layout_usage"] == {"6": 3}
    profile = report["master_profiles"][0]
    assert master["profile"] == profile["id"]
    assert profile["layouts"][6]["index"] == 6
    assert profile["layouts"][0]["placeholders"][0]["role"] == "ctrTitle"
    assert len(profile["layouts"][0]["placeholders"][0]["box"]) == 4
    conventions = report["footer_source_conventions"]
    assert conventions["slides_with_bottom_text"] == 3
    assert conventions["positions"][0]["role"] == "bottom_text_candidate"
    assert "unverified" in conventions["interpretation"]
    assert source.read_bytes() == original


def test_repeated_templates_share_one_geometry_profile(tmp_path):
    _deck(tmp_path / "one.pptx", count=1)
    _deck(tmp_path / "two.pptx", count=2)
    report = inventory.inventory_decks(tmp_path)
    assert len(report["master_profiles"]) == 1
    assert report["decks"][0]["masters"][0]["profile"] == report["decks"][1]["masters"][0]["profile"]
    assert report["decks"][0]["masters"][0]["layout_usage"] == {"6": 1}
    assert report["decks"][1]["masters"][0]["layout_usage"] == {"6": 2}


def test_inventory_skips_lock_files_and_resource_forks(tmp_path):
    source = _deck(tmp_path / "real.pptx", count=1)
    (tmp_path / ("~$" + SECRET + ".pptx")).write_text(SECRET)
    (tmp_path / ("._" + SECRET + ".pptx")).write_text(SECRET)
    report = inventory.inventory_decks(tmp_path)
    assert report["decks_scanned"] == 1 and report["decks_failed"] == 0
    assert report["decks"][0]["source_sha256"] == hashlib.sha256(source.read_bytes()).hexdigest()
    assert SECRET not in json.dumps(report)


def test_same_counts_and_zones_with_different_positions_are_distinct_patterns(tmp_path):
    source = _deck(tmp_path / "deck.pptx", count=2)
    prs = Presentation(source)
    prs.slides[1].shapes[0].left = Inches(2)
    prs.save(source)
    report = inventory.inventory_decks(tmp_path)
    assert len(report["patterns"]) == 2
    first, second = report["patterns"]
    assert first["shapes"] == second["shapes"] and first["zones"] == second["zones"]
    assert first["geometry"] != second["geometry"]


@pytest.mark.parametrize("rotation,expected", [(0, [.3, .267, .4, .267]), (90, [.4, .133, .2, .533])])
def test_grouped_textbox_geometry_is_in_slide_coordinates(tmp_path, rotation, expected):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(10), Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    group = slide.shapes.add_group_shape()
    textbox = group.shapes.add_textbox(Inches(1), Inches(1), Inches(2), Inches(1))
    textbox.text = SECRET
    group.left, group.top, group.width, group.height = Inches(3), Inches(2), Inches(4), Inches(2)
    group.rotation = rotation
    prs.save(tmp_path / "group.pptx")
    report = inventory.inventory_decks(tmp_path)
    geometry = report["patterns"][0]["geometry"]
    text = next(item for item in geometry if item["kind"] == "text")
    assert text["box"] == expected
    assert SECRET not in json.dumps(report)


def test_geometry_is_deduplicated_and_bounded(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    for index in list(range(35)) + [0]:
        slide.shapes.add_textbox(Inches(index / 10), Inches(1), Inches(.1), Inches(.1)).text = SECRET
    prs.save(tmp_path / "many.pptx")
    report = inventory.inventory_decks(tmp_path)
    pattern = report["patterns"][0]
    assert len(pattern["geometry"]) == 32
    assert pattern["geometry_omitted"] == 3
    assert pattern["geometry"][0]["count"] == 2
    assert SECRET not in json.dumps(report)


def test_inventory_cli_is_compact_and_errors_do_not_disclose_paths(tmp_path):
    source = _deck(tmp_path / "input" / (SECRET + ".pptx"), count=1)
    broken = source.parent / (SECRET + "_BROKEN.pptx")
    broken.write_text(SECRET)
    output = tmp_path / "inventory.json"
    run = subprocess.run([sys.executable, inventory.__file__, str(source.parent), "--output", str(output)],
                         capture_output=True, text=True, timeout=30)
    assert run.returncode == 1
    assert SECRET not in run.stdout + run.stderr + output.read_text()
    assert len(run.stdout) < 100 and len(output.read_text().splitlines()) == 1
    assert json.loads(run.stdout) == {"decks_scanned": 1, "decks_failed": 1, "slides": 1}


def test_missing_libreoffice_is_nonzero_and_logged(tmp_path, monkeypatch, capsys):
    source = _deck(tmp_path / "deck.pptx", count=1)
    output = tmp_path / "grid.png"
    monkeypatch.setattr(grid, "find_soffice", lambda: None)
    monkeypatch.setattr(sys, "argv", [grid.__file__, str(source), "--output", str(output)])
    assert grid.main() == 1
    report = json.loads(capsys.readouterr().out)
    assert report["status"] == "failed" and "LibreOffice is unavailable" in report["reason"]
    assert not output.exists()
    assert "LibreOffice is unavailable" in output.with_suffix(".log").read_text()


def _mock_renderer(monkeypatch, pages=2):
    accessed, rendered, commands = [], [], []

    class Bitmap:
        def to_pil(self):
            return Image.new("RGB", (400, 300), "white")

        def close(self):
            pass

    class Page:
        def get_size(self):
            return 720, 540

        def render(self, scale):
            rendered.append(scale)
            return Bitmap()

        def close(self):
            pass

    class Document:
        def __init__(self, path):
            assert Path(path).read_bytes() == b"fresh pdf"

        def __len__(self):
            return pages

        def __getitem__(self, index):
            accessed.append(index)
            return Page()

        def close(self):
            pass

    def run(command, **kwargs):
        commands.append(command)
        assert kwargs["stdout"] is kwargs["stderr"]
        staged = Path(command[-1])
        assert staged.name == "input.pptx"
        (staged.parent / "input.pdf").write_bytes(b"fresh pdf")
        return SimpleNamespace(returncode=0)

    monkeypatch.setattr(grid, "find_soffice", lambda: "/synthetic/soffice")
    monkeypatch.setattr(grid.subprocess, "run", run)
    monkeypatch.setitem(sys.modules, "pypdfium2", SimpleNamespace(PdfDocument=Document))
    return accessed, rendered, commands


def test_selected_pages_export_only_requested_pages_and_one_grid(tmp_path, monkeypatch):
    source = _deck(tmp_path / "deck.pptx", count=5)
    original = hashlib.sha256(source.read_bytes()).hexdigest()
    accessed, rendered, commands = _mock_renderer(monkeypatch)
    output = tmp_path / "grid.png"
    report = grid.render_grid(source, output, slides="3,1,3", max_px=900)
    export = commands[0][commands[0].index("--convert-to") + 1]
    assert export.startswith("pdf:impress_pdf_Export:")
    options = json.loads(export.split(":", 2)[2])
    assert options["PageRange"] == {"type": "string", "value": "1,3"}
    assert options["ExportHiddenSlides"]["value"] == "true"
    assert report["slides"] == [1, 3]
    assert accessed == [0, 1] and len(rendered) == 2
    assert max(report["size_px"]) <= 900
    with Image.open(output) as image:
        assert image.size == tuple(report["size_px"])
    assert list(tmp_path.rglob("*.png")) == [output]
    assert not list(tmp_path.rglob("*.pdf"))
    assert hashlib.sha256(source.read_bytes()).hexdigest() == original


def test_failed_export_cannot_succeed_using_an_old_grid(tmp_path, monkeypatch):
    source = _deck(tmp_path / "deck.pptx", count=1)
    output = tmp_path / "grid.png"
    output.write_bytes(b"old grid")
    monkeypatch.setattr(grid, "find_soffice", lambda: "/synthetic/soffice")
    monkeypatch.setitem(sys.modules, "pypdfium2", SimpleNamespace())
    monkeypatch.setattr(grid.subprocess, "run", lambda *args, **kwargs: SimpleNamespace(returncode=0))
    with pytest.raises(RenderError, match="produced no PDF"):
        grid.render_grid(source, output)
    assert output.read_bytes() == b"old grid"
    assert "produced no PDF" in output.with_suffix(".log").read_text()


def test_ignored_page_selection_fails_before_rasterization(tmp_path, monkeypatch):
    source = _deck(tmp_path / "deck.pptx", count=3)
    accessed, rendered, _ = _mock_renderer(monkeypatch, pages=3)
    with pytest.raises(RenderError, match="selection was not honored"):
        grid.render_grid(source, tmp_path / "grid.png", slides="1,3")
    assert accessed == rendered == []
    assert not (tmp_path / "grid.png").exists()


@pytest.mark.parametrize("selection", ["0", "4", "1,no", "", [True], []])
def test_invalid_selection_is_rejected(selection):
    with pytest.raises(RenderError):
        grid._selection(selection, 3)


def test_grid_log_cannot_overwrite_source(tmp_path):
    source = _deck(tmp_path / "deck.pptx", count=1)
    original = source.read_bytes()
    with pytest.raises(RenderError, match="separate files"):
        grid.render_grid(source, tmp_path / "grid.png", log_path=source)
    assert source.read_bytes() == original
