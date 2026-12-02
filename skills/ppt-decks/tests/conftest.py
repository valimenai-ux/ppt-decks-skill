"""Tests only use independently authored synthetic fixtures."""
import json
import sys
from pathlib import Path

import pytest

PACKAGE = Path(__file__).resolve().parents[1]
FIXTURES = Path(__file__).resolve().parent / "fixtures"
sys.path.insert(0, str(PACKAGE / "scripts"))


@pytest.fixture(autouse=True)
def isolate_corporate_environment(monkeypatch):
    """Never read a local corporate template during synthetic unit tests."""
    monkeypatch.delenv("CNB_TEMPLATE_4_3", raising=False)
    monkeypatch.delenv("CNB_TEMPLATE_16_9", raising=False)


@pytest.fixture
def source_document():
    return json.loads((FIXTURES / "source.json").read_text(encoding="utf-8"))


@pytest.fixture
def spec_document():
    return json.loads((FIXTURES / "spec.json").read_text(encoding="utf-8"))


@pytest.fixture
def token_document():
    return json.loads((FIXTURES / "design_tokens.json").read_text(encoding="utf-8"))


@pytest.fixture
def bundle(tmp_path, source_document, spec_document, token_document):
    def write(source=None, spec=None, tokens=None):
        source_path = tmp_path / "source.json"
        spec_path = tmp_path / "spec.json"
        tokens_path = tmp_path / "tokens.json"
        for path, value in ((source_path, source or source_document), (spec_path, spec or spec_document), (tokens_path, tokens or token_document)):
            path.write_text(json.dumps(value), encoding="utf-8")
        return spec_path, tokens_path, tmp_path / "deck.pptx"
    return write
