"""Financial invariants and source-binding failures, using synthetic data only."""
from decimal import Decimal
from pathlib import Path

import pytest

from deck_core import Data, DeckError, compile_deck, decimal, load_bundle, peer_summary, read_json

FIXTURES = Path(__file__).parent / "fixtures"


def test_decimal_calculation_lineage_and_rounding(source_document):
    data = Data(source_document)
    assert data.value("nim_change") == Decimal("0.002")
    assert data.value("core_share") == Decimal("0.7")
    assert data.leaves("core_share") == {"core_deposits", "deposits_total"}
    assert data.text("Margin rises {{nim_change:bps0}} to {{nim_current:pct2}}") == "Margin rises 20 bps to 3.20%"
    assert data.text("{{meta.period:text}}") == "Q3 2026"
    assert data.checks[0]["delta"] == "0"


@pytest.mark.parametrize("bad", [True, float("inf"), "NaN", "not a number"])
def test_invalid_numeric_values_rejected(bad):
    with pytest.raises(DeckError):
        decimal(bad)


def test_duplicate_json_keys_and_nonfinite_literals_rejected(tmp_path):
    path = tmp_path / "bad.json"
    for text in ('{"x": 1, "x": 2}', '{"x": NaN}'):
        path.write_text(text)
        with pytest.raises(DeckError):
            read_json(path)


def test_bad_total_fixture_cannot_build():
    with pytest.raises(DeckError, match="Totals do not tie"):
        Data(read_json(FIXTURES / "negative_totals.json"))


@pytest.mark.parametrize("mutation", ["missing", "circular", "large_tolerance", "duplicate_component", "wrong_period", "wrong_unit"])
def test_reconciliation_is_independent_and_comparable(source_document, mutation):
    check = source_document["reconciliations"][0]
    if mutation == "missing":
        source_document["reconciliations"] = []
    elif mutation == "circular":
        check["right"] = ["deposits_total"]
    elif mutation == "large_tolerance":
        check["tolerance"] = "1000"
    elif mutation == "duplicate_component":
        check["right"] = ["core_deposits", "core_deposits"]
    elif mutation == "wrong_period":
        source_document["observations"]["core_deposits"]["period"] = "2025Q3"
    elif mutation == "wrong_unit":
        source_document["observations"]["core_deposits"]["unit"] = "ratio"
    with pytest.raises(DeckError):
        Data(source_document)


def test_zero_denominator_and_calculation_cycle_rejected(source_document):
    rule = source_document["derived"]["core_share"]
    rule["args"] = ["core_deposits", "zero"]
    with pytest.raises(DeckError, match="denominator"):
        Data(source_document)
    rule["args"] = ["core_deposits", "core_share"]
    with pytest.raises(DeckError, match="Circular"):
        Data(source_document)


@pytest.mark.parametrize("copy", ["NIM is 3.2%", "Balance is $100 million", "Margin is {{nim_current}}", "Margin is {{missing:pct2}}"])
def test_unbound_or_missing_numeric_copy_rejected(source_document, copy):
    with pytest.raises(DeckError):
        Data(source_document).text(copy)


def test_numeric_units_control_format(source_document):
    data = Data(source_document)
    with pytest.raises(DeckError, match="ratio unit"):
        data.text("Deposits {{deposits_total:pct0}}")
    with pytest.raises(DeckError, match="four decimal"):
        data.text("Margin {{nim_current:pct9}}")


def test_peer_median_excludes_cnb_and_gsibs(source_document, spec_document):
    result = peer_summary(spec_document["slides"][2]["peer"], Data(source_document))
    assert result["basis"] == "FTE"
    assert result["cnb"] == Decimal("0.032")
    assert result["median"] == Decimal("0.030")
    assert result["rank"] == 2
    assert result["n"] == 4
    assert result["gsib"] == Decimal("0.036")


def test_peer_competition_rank_ties_and_lower_is_better(source_document, spec_document):
    source_document["observations"]["nim_current"]["value"] = "0.030"
    peer = spec_document["slides"][2]["peer"]
    assert peer_summary(peer, Data(source_document))["rank"] == 2
    peer["direction"] = "lower"
    assert peer_summary(peer, Data(source_document))["rank"] == 1


def test_even_peer_count_median_and_optional_gsib(source_document, spec_document):
    peer = spec_document["slides"][2]["peer"]
    peer["records"] = peer["records"][:3]
    source_document["derived"]["peer_nim_median"]["args"] = ["peer_a", "peer_b"]
    result = peer_summary(peer, Data(source_document))
    assert result["median"] == Decimal("0.035")
    assert result["gsib"] is None
    assert result["n"] == 3


def test_explicit_non_fte_peer_option(source_document, spec_document):
    peer = spec_document["slides"][2]["peer"]
    for rec in peer["records"]:
        source_document["observations"][rec["ref"]]["basis"] = "non-FTE"
    source_document["observations"]["nim_prior"]["basis"] = "non-FTE"
    source_document["derived"]["nim_change"]["basis"] = "non-FTE"
    source_document["derived"]["peer_nim_median"]["basis"] = "non-FTE"
    peer["basis"] = "non-FTE"
    assert peer_summary(peer, Data(source_document))["basis"] == "non-FTE"
    del peer["basis"]
    with pytest.raises(DeckError, match="basis mismatch"):
        peer_summary(peer, Data(source_document))


@pytest.mark.parametrize("mutation", ["missing_cnb", "duplicate_bank", "duplicate_ref", "bad_period", "missing_value", "mixed_basis", "invalid_direction"])
def test_invalid_peer_population_fails(source_document, spec_document, mutation):
    peer = spec_document["slides"][2]["peer"]
    if mutation == "missing_cnb":
        peer["records"] = peer["records"][1:]
    elif mutation == "duplicate_bank":
        peer["records"][1]["bank"] = "CNB"
    elif mutation == "duplicate_ref":
        peer["records"][1]["ref"] = "nim_current"
    elif mutation == "bad_period":
        source_document["observations"]["peer_a"]["period"] = "2025Q3"
    elif mutation == "missing_value":
        del source_document["observations"]["peer_a"]
    elif mutation == "mixed_basis":
        source_document["observations"]["peer_a"]["basis"] = "non-FTE"
    else:
        peer["direction"] = "unknown"
    with pytest.raises(DeckError):
        peer_summary(peer, Data(source_document))


def test_pending_style_blocks_real_flag_even_with_synthetic_test_values(bundle, source_document):
    source_document["synthetic"] = False
    spec, tokens, _ = bundle(source=source_document)
    with pytest.raises(DeckError, match="PENDING CNB STYLE GUIDE"):
        load_bundle(spec, tokens)


def test_raw_numeric_negative_spec_cannot_compile(source_document, token_document):
    spec = read_json(FIXTURES / "negative_unbound_number.json")
    with pytest.raises(DeckError, match="Unbound"):
        compile_deck(spec, Data(source_document), token_document)


def test_chart_mixed_basis_and_wrong_format_rejected(source_document, spec_document, token_document):
    chart = spec_document["slides"][0]["chart"]
    chart["number_format"] = "0.0"
    with pytest.raises(DeckError, match="format"):
        compile_deck(spec_document, Data(source_document), token_document)
    chart["number_format"] = "0.00%"
    source_document["observations"]["nim_prior"]["basis"] = "non-FTE"
    with pytest.raises(DeckError, match="basis|bases"):
        compile_deck(spec_document, Data(source_document), token_document)


def test_table_capacity_rejects_crowding(spec_document, source_document, token_document):
    spec_document["slides"][1]["table"]["rows"] *= 3
    with pytest.raises(DeckError, match="Table exceeds capacity"):
        compile_deck(spec_document, Data(source_document), token_document)


def test_unknown_slide_type_and_unused_keys_rejected(spec_document, source_document, token_document):
    spec_document["slides"][0]["unknown"] = "ignored content would be dangerous"
    with pytest.raises(DeckError, match="unknown keys"):
        compile_deck(spec_document, Data(source_document), token_document)
    del spec_document["slides"][0]["unknown"]
    spec_document["slides"][0]["type"] = "picture_chart"
    with pytest.raises(DeckError, match="unsupported type"):
        compile_deck(spec_document, Data(source_document), token_document)


@pytest.mark.parametrize("rule", [
    {"op": "sum", "args": ["nim_current", "core_deposits"], "unit": "ratio", "basis": "FTE", "period": "2026Q3"},
    {"op": "difference", "args": ["core_share", "nim_current"], "unit": "ratio", "basis": "FTE", "period": "2026Q3"},
    {"op": "median", "args": ["core_share", "nim_current"], "unit": "ratio", "basis": "FTE", "period": "2026Q3"},
    {"op": "ratio", "args": ["core_share", "nim_current"], "unit": "ratio", "basis": "FTE", "period": "2026Q3"},
    {"op": "difference", "args": ["core_deposits", "wholesale_deposits"], "unit": "usd_m", "basis": "FTE", "period": "2026Q3"},
])
def test_derived_metrics_cannot_hide_unit_or_basis_mismatches(source_document, rule):
    source_document["derived"]["invalid_metric"] = rule
    with pytest.raises(DeckError):
        Data(source_document)


def test_native_derivations_preserve_exact_median_rank_and_scaling(source_document):
    source_document["observations"]["annualizer"] = {"value": "4", "unit": "multiple", "period": "2026Q3", "basis": "FTE", "source": "Synthetic annualization assumption"}
    source_document["derived"].update({
        "peer_median": {"op": "median", "args": ["peer_a", "peer_b"], "unit": "ratio", "basis": "FTE", "period": "2026Q3"},
        "peer_rank": {"op": "rank", "args": ["nim_current", "peer_a", "peer_b", "peer_c"], "direction": "higher", "unit": "count", "basis": "FTE", "period": "2026Q3"},
        "scaled_change": {"op": "multiply", "args": ["nim_change", "annualizer"], "unit": "ratio", "basis": "FTE", "period": "2026Q3"}
    })
    data = Data(source_document)
    assert data.value("peer_median") == Decimal("0.035")
    assert data.value("peer_rank") == 2
    assert data.value("scaled_change") == Decimal("0.008")
    assert data.leaves("scaled_change") == {"nim_current", "nim_prior", "annualizer"}


def test_peer_display_rounds_half_up_consistently(source_document, spec_document, token_document):
    source_document["observations"]["nim_current"]["value"] = "0.03125"
    source_document["observations"]["peer_a"]["value"] = "0.0312"
    source_document["observations"]["peer_b"]["value"] = "0.0313"
    source_document["derived"]["peer_nim_median"]["args"] = ["peer_a", "peer_b"]
    peer_slide = spec_document["slides"][2]
    peer_slide["peer"]["records"] = peer_slide["peer"]["records"][:3]
    peer_slide["title"] = "CNB margin matches the {{peer_nim_median:pct2}} peer median"
    data = Data(source_document)
    scene = compile_deck(spec_document, data, token_document)
    table = next(obj for obj in scene[2]["objects"] if obj["name"] == "peer_table")
    title = next(obj for obj in scene[2]["objects"] if obj["name"] == "title")
    assert data.format("nim_current", "pct2") == "3.13%"
    assert table["rows"][1][1] == "3.13%"
    assert table["rows"][2][1] == "3.13%"
    assert "3.13%" in title["text"]


@pytest.mark.parametrize("mutation", ["missing", "observation", "include_cnb", "omit_peer_with_unchanged_result"])
def test_compiled_peer_median_requires_exact_peer_population(source_document, spec_document, token_document, mutation):
    peer = spec_document["slides"][2]["peer"]
    if mutation == "missing":
        del peer["median_ref"]
    elif mutation == "observation":
        peer["median_ref"] = "peer_c"
    elif mutation == "include_cnb":
        source_document["derived"]["peer_nim_median"]["args"].append("nim_current")
    else:
        # Both surviving peers equal the correct median; matching the final
        # number is insufficient when the declared population is wrong.
        source_document["derived"]["peer_nim_median"]["args"] = ["peer_b", "peer_c"]
    with pytest.raises(DeckError):
        compile_deck(spec_document, Data(source_document), token_document)


@pytest.mark.parametrize("metadata", ["3.25%", "$100 million", "NIM rises 20 bps", "2026 results improved 5%"])
def test_metadata_cannot_hide_numeric_claims(source_document, metadata):
    source_document["meta"]["claim"] = metadata
    with pytest.raises(DeckError, match="quantitative claims"):
        Data(source_document).text("{{meta.claim:text}}")


@pytest.mark.parametrize("metadata", ["Q3 2026", "2026Q3", "2026", "FY2026", "2026-09-30"])
def test_numeric_date_metadata_remains_supported(source_document, metadata):
    source_document["meta"]["report_date"] = metadata
    assert Data(source_document).text("{{meta.report_date:text}}") == metadata


@pytest.mark.parametrize("op", ["sum", "median", "rank", "ratio"])
@pytest.mark.parametrize("wrong", ["input_period", "output_period"])
def test_same_period_derivations_cannot_relabel_periods(source_document, op, wrong):
    del source_document["derived"]["peer_nim_median"]
    rule = {"op": op, "args": ["nim_current", "peer_a"], "unit": "count" if op == "rank" else "ratio", "basis": "FTE", "period": "2026Q3", "direction": "higher"}
    if wrong == "input_period":
        source_document["observations"]["peer_a"]["period"] = "2026Q2"
    else:
        rule["period"] = "2026Q4"
    source_document["derived"]["wrong_period"] = rule
    with pytest.raises(DeckError, match="period"):
        Data(source_document)


def test_difference_period_must_identify_a_comparison_period(source_document):
    assert Data(source_document).value("nim_change") == Decimal("0.002")
    source_document["derived"]["nim_change"]["period"] = "2026Q2"
    assert Data(source_document).value("nim_change") == Decimal("0.002")
    source_document["derived"]["nim_change"]["period"] = "2026Q1"
    with pytest.raises(DeckError, match="period"):
        Data(source_document)


def test_non_tax_metrics_can_use_their_actual_peer_basis(source_document, spec_document):
    peer = spec_document["slides"][2]["peer"]
    peer["label"] = "CET1 ratio"
    peer["basis"] = "regulatory"
    for record in source_document["observations"].values():
        if record["basis"] == "FTE":
            record["basis"] = "regulatory"
    for record in source_document["derived"].values():
        if record["basis"] == "FTE":
            record["basis"] = "regulatory"
    assert peer_summary(peer, Data(source_document))["basis"] == "regulatory"


def test_multiply_ignores_scalar_period_but_preserves_metric_period(source_document):
    source_document["observations"]["factor"] = {"value": "4", "unit": "multiple", "period": "2020", "basis": "FTE", "source": "Synthetic factor"}
    rule = {"op": "multiply", "args": ["nim_current", "factor"], "unit": "ratio", "basis": "FTE", "period": "2026Q3"}
    source_document["derived"]["scaled"] = rule
    assert Data(source_document).value("scaled") == Decimal("0.128")
    rule["period"] = "2026Q2"
    with pytest.raises(DeckError, match="period"):
        Data(source_document)


def test_ratio_reconciliation_tolerance_cannot_hide_basis_point_errors(source_document):
    source_document["observations"]["ratio_control"] = {"value": "0.002", "unit": "ratio", "period": "2026Q3", "basis": "FTE", "source": "Synthetic control"}
    check = {"name": "Synthetic ratio tie", "left": "ratio_control", "right": ["asset_repricing", "funding_drag"], "tolerance": "0.000001"}
    source_document["reconciliations"].append(check)
    assert Data(source_document).checks[-1]["delta"] == "0.000"
    check["tolerance"] = "0.01"
    with pytest.raises(DeckError, match="tolerance"):
        Data(source_document)


def test_currency_control_allows_small_rounding_tolerance(source_document):
    source_document["observations"]["deposits_total"]["value"] = "100000.005"
    source_document["reconciliations"][0]["tolerance"] = "0.01"
    assert Data(source_document).checks[0]["delta"] == "0.005"
