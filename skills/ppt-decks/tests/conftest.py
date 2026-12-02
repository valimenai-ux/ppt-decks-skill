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


SOURCE_NOTE = "Source: {{meta.source:text}}. {{meta.period:text}}."


@pytest.fixture
def rich(source_document):
    """A synthetic deck that exercises every slide and chart capability at once."""
    def observe(key, value, unit="ratio", basis="non-FTE", period="2026Q3"):
        source_document["observations"][key] = {"value": value, "unit": unit, "basis": basis, "period": period, "source": "Synthetic rich fixture"}
    for key, value in (("growth_a", "-0.021"), ("growth_b", "0.008"), ("growth_c", "0.015"), ("mix_core", "0.70"), ("mix_wholesale", "0.30")):
        observe(key, value)
    observe("nii_prior", "675", "usd_m", "FTE", "2026Q2")
    observe("nii_current", "702", "usd_m", "FTE")
    observe("coverage", "1.25", "multiple")
    spec = {"schema_version": 1, "name": "Synthetic rich verification", "source_data": "source.json", "slides": [
        {"type": "title", "title": "Margin recovery continues", "subtitle": "Synthetic verification"},
        {"type": "exec_summary", "title": "Margin rises to {{nim_current:pct2}} on repricing",
         "subtitle": "Summary | fully taxable equivalent (FTE)", "source_note": SOURCE_NOTE,
         "kpis": [{"value": "{{nim_current:pct2}}", "label": "NIM, FTE", "caption": "{{nim_change:sbps0}} in the quarter"},
                  {"value": "{{nii_current:usdmm0}}", "label": "Net interest income, FTE"}],
         "points": [{"lead": "Repricing leads.", "text": "Asset repricing adds {{asset_repricing:bps0}}."},
                    "Funding costs absorb {{funding_drag:sbps0}}."]},
        {"type": "single_chart", "title": "Income and margin rise together", "subtitle": "USD millions and NIM | FTE", "source_note": SOURCE_NOTE,
         "chart": {"kind": "combo", "categories": ["{{meta.prior:text}}", "{{meta.period:text}}"],
                   "series": [{"name": "Net interest income", "refs": ["nii_prior", "nii_current"]}],
                   "line_series": [{"name": "NIM", "refs": ["nim_prior", "nim_current"]}],
                   "number_format": "#,##0", "line_number_format": "0.00%"},
         "takeaway": "Both measures improve"},
        {"type": "single_chart", "title": "Balances shrink in one product line", "subtitle": "Quarterly growth by product", "source_note": SOURCE_NOTE,
         "chart": {"kind": "column", "categories": ["Demand", "Savings", "Time"], "series": [{"name": "Growth", "refs": ["growth_a", "growth_b", "growth_c"]}], "number_format": "0.0%"},
         "takeaway": "Demand balances change {{growth_a:spct1}}"},
        {"type": "two_chart", "title": "Core funding carries the mix this quarter", "subtitle": "Funding indicators", "source_note": SOURCE_NOTE,
         "charts": [{"label": "Funding mix", "kind": "stacked_column", "categories": ["{{meta.period:text}}"],
                     "series": [{"name": "Core", "refs": ["mix_core"]}, {"name": "Wholesale", "refs": ["mix_wholesale"]}], "number_format": "0%"},
                    {"label": "NIM, FTE", "kind": "line", "categories": ["{{meta.prior:text}}", "{{meta.period:text}}"],
                     "series": [{"name": "NIM", "refs": ["nim_prior", "nim_current"]}], "number_format": "0.00%"}],
         "takeaway": "Core deposits fund most of the balance sheet"},
        {"type": "bridge", "title": "Asset repricing lifts margin", "subtitle": "NIM bridge, FTE basis", "source_note": SOURCE_NOTE,
         "bridge": {"start": "nim_prior", "changes": ["asset_repricing", "funding_drag"], "end": "nim_current", "categories": ["Prior", "Asset yield", "Funding", "Current"]},
         "takeaway": "Repricing adds {{asset_repricing:bps0}}"},
        {"type": "peer_comparison", "title": "CNB margin exceeds the peer median", "subtitle": "NIM on a fully taxable equivalent basis", "source_note": SOURCE_NOTE,
         "peer": {"label": "NIM", "direction": "higher", "median_ref": "peer_nim_median", "format": "pct1",
                  "records": [{"bank": "CNB", "role": "cnb", "ref": "nim_current"}, {"bank": "Peer A", "role": "peer", "ref": "peer_a"},
                              {"bank": "Peer B", "role": "peer", "ref": "peer_b"}, {"bank": "Peer C", "role": "peer", "ref": "peer_c"}]}},
        {"type": "section_divider", "title": "Supporting detail", "subtitle": "Appendix"},
        {"type": "appendix", "title": "Deposit components reconcile", "subtitle": "USD millions", "source_note": SOURCE_NOTE,
         "table": {"headers": ["Funding source", "Balance"], "total_row": True,
                   "rows": [["Core deposits", "{{core_deposits:num0}}"], ["Wholesale deposits", "{{wholesale_deposits:num0}}"], ["Total deposits", "{{deposits_total:num0}}"]]},
         "takeaway": "Coverage is {{coverage:x2}}"}]}
    return source_document, spec
