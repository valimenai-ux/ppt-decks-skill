"""Corporate composition changes stay in data, not generated Python."""
import copy

import pytest
from pptx import Presentation

from deck_builder import build_deck
from deck_core import Data, DeckError, compile_deck


def test_named_recipe_changes_composition_and_geometry(bundle, spec_document, token_document):
    spec_document["slides"][0]["layout"] = "local_chart"
    grid = token_document["ratios"]["4:3"]
    recipe = copy.deepcopy(grid["layouts"]["single_chart"])
    recipe["components"] = list(reversed(recipe["components"]))
    recipe["slot_overrides"] = {"chart": [0.5, 2.05, 5.9, 3.8]}
    grid["layouts"]["local_chart"] = recipe
    spec, config, output = bundle(spec=spec_document, tokens=token_document)
    build_deck(spec, output, tokens_path=config)
    shapes = Presentation(output).slides[0].shapes
    assert shapes[0].name == "ppt-decks:takeaway"
    assert shapes[1].name == "ppt-decks:chart"
    assert shapes[1].top / 914400 == pytest.approx(2.05)


def test_recipe_cannot_silently_drop_evidence(spec_document, source_document, token_document):
    spec_document["slides"][0]["layout"] = "title"
    with pytest.raises(DeckError, match="does not consume fields"):
        compile_deck(spec_document, Data(source_document), token_document)


def test_cover_recipe_with_metrics_requires_sources(spec_document, source_document, token_document):
    spec_document["slides"][0]["type"] = "title"
    spec_document["slides"][0]["layout"] = "single_chart"
    del spec_document["slides"][0]["source_note"]
    with pytest.raises(DeckError, match="missing required 'source_note'"):
        compile_deck(spec_document, Data(source_document), token_document)


def test_layout_limits_count_resolved_values(spec_document, source_document, token_document):
    spec_document["slides"][0]["title"] = "Margin reaches {{nim_current:pct2}}"
    token_document["ratios"]["4:3"]["layouts"][spec_document["slides"][0]["type"]]["limits"]["title"] = 10
    with pytest.raises(DeckError, match="Slide 1: title exceeds 10 characters"):
        compile_deck(spec_document, Data(source_document), token_document)


def test_unknown_recipe_cannot_silently_fall_back(spec_document, source_document, token_document):
    spec_document["slides"][0]["layout"] = "does-not-exist"
    with pytest.raises(DeckError, match="unknown or empty layout"):
        compile_deck(spec_document, Data(source_document), token_document)


def test_template_selection_accepts_inventory_indexes(bundle, token_document):
    token_document["style"]["layouts"]["default"] = {"master": 0, "layout": 6}
    spec, config, output = bundle(tokens=token_document)
    build_deck(spec, output, tokens_path=config)
    assert Presentation(output).slides[0].slide_layout.name == "Blank"
