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


# --- Review additions: formats, chart policy, layout rules ------------------------------------

def test_signed_dollar_and_multiple_formats(rich):
    source, _ = rich
    data = Data(source)
    assert data.text("{{nim_change:sbps0}} and {{funding_drag:sbps0}}") == "+20 bps and -10 bps"
    assert data.text("{{growth_a:spct1}}") == "-2.1%"
    assert data.text("{{nii_current:usdmm0}}") == "$702MM"
    assert data.text("{{deposits_total:usdbn1}}") == "$100.0B"
    assert data.text("{{core_deposits:usdbn0}}") == "$70B"
    assert data.text("{{coverage:x2}}") == "1.25x"


def test_format_guards_units_and_negative_zero(rich):
    source, _ = rich
    source["observations"]["tiny"] = {"value": "-0.00004", "unit": "ratio", "period": "2026Q3", "basis": "FTE", "source": "Synthetic"}
    data = Data(source)
    assert data.text("{{tiny:bps0}}") == "0 bps"
    assert data.text("{{tiny:sbps0}}") == "0 bps"
    with pytest.raises(DeckError, match="USD unit"):
        data.text("{{nim_current:usdmm0}}")
    with pytest.raises(DeckError, match="multiple"):
        data.text("{{nim_current:x1}}")
    with pytest.raises(DeckError, match="Unsupported format"):
        data.text("{{nim_current:dollars}}")


def scene_object(scene, slide, name):
    return next(obj for obj in scene[slide]["objects"] if obj["name"] == name)


def test_rich_fixture_compiles_in_both_ratios(rich, token_document):
    source, spec = rich
    for ratio in ("4:3", "16:9"):
        scene = compile_deck(spec, Data(source), token_document, ratio)
        assert [slide["type"] for slide in scene] == [slide["type"] for slide in spec["slides"]]


@pytest.mark.parametrize("fixture,message", [("negative_fte_undisclosed.json", "FTE"), ("negative_number_format.json", "number format")])
def test_negative_spec_fixtures_cannot_compile(source_document, token_document, fixture, message):
    with pytest.raises(DeckError, match=message):
        compile_deck(read_json(FIXTURES / fixture), Data(source_document), token_document)


def test_basis_label_rules(source_document, spec_document, token_document):
    # Non-FTE data must not be presented under an FTE label either.
    spec_document["slides"][1]["subtitle"] = "Deposit balances, USD millions, FTE"
    with pytest.raises(DeckError, match="labelled FTE"):
        compile_deck(spec_document, Data(source_document), token_document)
    spec_document["slides"][1]["subtitle"] = "Deposit balances, USD millions, non-FTE"
    assert compile_deck(spec_document, Data(source_document), token_document)


@pytest.mark.parametrize("number_format", ['0.0"%"', "0.0,", "0.0%;[Red]0.0%", "General", "0.00000%"])
def test_chart_number_format_whitelist(source_document, spec_document, token_document, number_format):
    spec_document["slides"][0]["chart"]["number_format"] = number_format
    with pytest.raises(DeckError, match="number format"):
        compile_deck(spec_document, Data(source_document), token_document)


def test_dollar_chart_format_needs_usd_unit(rich, token_document):
    source, spec = rich
    spec["slides"][3]["chart"]["number_format"] = "$0.0%"
    with pytest.raises(DeckError, match="USD source unit"):
        compile_deck(spec, Data(source), token_document)


def test_label_policy_follows_density(rich, token_document):
    source, spec = rich
    scene = compile_deck(spec, Data(source), token_document)
    assert scene_object(scene, 3, "chart")["labels"] == "direct"
    assert scene_object(scene, 4, "chart_right")["labels"] == "direct"
    # Two line series are read from a light axis, not from a pile of labels.
    line = spec["slides"][4]["charts"][1]
    line["series"].append({"name": "Peer", "refs": ["peer_b", "peer_a"]})
    scene = compile_deck(spec, Data(source), token_document)
    dense = scene_object(scene, 4, "chart_right")
    assert dense["labels"] == "axis" and dense["legend"] is True
    line["labels"] = "direct"
    assert scene_object(compile_deck(spec, Data(source), token_document), 4, "chart_right")["labels"] == "direct"
    line["labels"] = "everywhere"
    with pytest.raises(DeckError, match="labels"):
        compile_deck(spec, Data(source), token_document)


def test_bars_start_at_zero_and_signed_bars_get_label_room(rich, token_document):
    source, spec = rich
    scene = compile_deck(spec, Data(source), token_document)
    signed = scene_object(scene, 3, "chart")
    assert signed["signed"] is True and signed["axis"]["min"] == pytest.approx(-0.021 - 0.12 * (0.015 + 0.021))
    stacked = scene_object(scene, 4, "chart_left")
    assert stacked["signed"] is False and stacked["axis"] == {"min": 0.0, "max": None}
    assert scene_object(scene, 4, "chart_right")["axis"] == {"min": None, "max": None}


def test_combo_contract(rich, token_document):
    source, spec = rich
    chart = spec["slides"][2]["chart"]
    combo = scene_object(compile_deck(spec, Data(source), token_document), 2, "chart")
    assert [s.get("plot") for s in combo["series"]] == [None, "line"]
    assert combo["labels"] == "direct" and combo["number_format"] == "#,##0" and combo["line_number_format"] == "0.00%"
    # Columns keep the lower half; the line sits in a band above them.
    assert combo["axis"] == {"min": 0.0, "max": pytest.approx(702 * 1.9)}
    assert combo["secondary_axis"]["min"] < 0.030 < 0.032 < combo["secondary_axis"]["max"]
    for mutate, message in ((lambda: chart.update(labels="axis"), "dual axes"),
                            (lambda: chart.update(labels=None, line_series=[]), "exactly one line_series"),
                            (lambda: chart.update(kind="column", line_series=[{"name": "NIM", "refs": ["nim_prior", "nim_current"]}]), "only valid")):
        mutate()
        with pytest.raises(DeckError, match=message):
            compile_deck(spec, Data(source), token_document)


def test_combo_columns_must_be_nonnegative(rich, token_document):
    source, spec = rich
    source["observations"]["nii_prior"]["value"] = "-5"
    with pytest.raises(DeckError, match="nonnegative"):
        compile_deck(spec, Data(source), token_document)


def test_bar_charts_hold_a_realistic_peer_group_but_vertical_charts_do_not(source_document, spec_document, token_document):
    peer = spec_document["slides"][2]["peer"]
    peer["records"] = peer["records"][:4]
    names = ["Alder", "Birch", "Cedar", "Dogwood", "Elm", "Fir", "Hazel"]
    for name in names:
        key = "peer_" + name.lower()
        source_document["observations"][key] = {"value": "0.031", "unit": "ratio", "period": "2026Q3", "basis": "FTE", "source": "Synthetic"}
        peer["records"].append({"bank": "Peer " + name, "role": "peer", "ref": key})
    source_document["derived"]["peer_nim_median"]["args"] = [r["ref"] for r in peer["records"] if r["role"] == "peer"]
    scene = compile_deck(spec_document, Data(source_document), token_document)
    assert len(scene_object(scene, 2, "peer_chart")["categories"]) == 12  # ten peers, CNB and the median
    source_document["observations"]["peer_extra"] = {"value": "0.031", "unit": "ratio", "period": "2026Q3", "basis": "FTE", "source": "Synthetic"}
    peer["records"].append({"bank": "Peer Ivy", "role": "peer", "ref": "peer_extra"})
    source_document["derived"]["peer_nim_median"]["args"].append("peer_extra")
    with pytest.raises(DeckError, match="capacity"):
        compile_deck(spec_document, Data(source_document), token_document)


def test_long_category_labels_fail_before_they_rotate(rich, token_document):
    source, spec = rich
    chart = spec["slides"][3]["chart"]
    chart["categories"] = ["Commercial real estate owner occupied and investor", "Savings", "Time"]
    with pytest.raises(DeckError, match="does not fit a vertical chart"):
        compile_deck(spec, Data(source), token_document)
    chart["categories"] = ["Commercial real estate\nowner occupied", "Savings", "Time"]
    assert compile_deck(spec, Data(source), token_document)
    chart["kind"] = "bar"
    chart["categories"] = ["Commercial real estate owner occupied and investor property lending", "Savings", "Time"]
    with pytest.raises(DeckError, match="too long for a bar chart"):
        compile_deck(spec, Data(source), token_document)


def test_bridge_starts_near_its_levels_and_says_so(rich, token_document):
    source, spec = rich
    scene = compile_deck(spec, Data(source), token_document)
    bridge = scene_object(scene, 5, "bridge")
    assert bridge["axis"]["min"] == pytest.approx(0.025) and bridge["labels"] == "category"
    assert "Vertical axis starts at 2.50%" in scene_object(scene, 5, "bridge_note")["text"]
    spec["slides"][5]["bridge"]["baseline"] = "zero"
    scene = compile_deck(spec, Data(source), token_document)
    assert scene_object(scene, 5, "bridge")["axis"]["min"] == 0.0
    assert "Vertical axis" not in scene_object(scene, 5, "bridge_note")["text"]
    spec["slides"][5]["bridge"]["baseline"] = "broken"
    with pytest.raises(DeckError, match="baseline"):
        compile_deck(spec, Data(source), token_document)


def test_large_bridge_steps_keep_a_zero_baseline(rich, token_document):
    source, spec = rich
    source["observations"]["nim_prior"]["value"] = "0.010"
    source["observations"]["asset_repricing"]["value"] = "0.023"
    scene = compile_deck(spec, Data(source), token_document)
    assert scene_object(scene, 5, "bridge")["axis"]["min"] == 0.0


def test_summary_structure_and_ratio_specific_composition(rich, token_document):
    source, spec = rich
    standard = compile_deck(spec, Data(source), token_document, "4:3")
    wide = compile_deck(spec, Data(source), token_document, "16:9")
    names = [obj["name"] for obj in standard[1]["objects"]]
    assert {"rule_kpi_1", "kpi_1_value", "kpi_1_label", "kpi_1_caption", "kpi_2_value", "summary_lead_1", "summary_1", "rule_summary_2", "summary_2"} <= set(names)
    assert "kpi_2_caption" not in names and "summary_lead_2" not in names
    assert scene_object(standard, 1, "summary_lead_1")["bold"] is True
    assert scene_object(standard, 1, "kpi_1_value")["text"] == "3.20%"
    # 4:3 sets key figures in a row above the findings; 16:9 stacks them in a column beside the findings.
    a1, a2 = scene_object(standard, 1, "kpi_1_value")["box"], scene_object(standard, 1, "kpi_2_value")["box"]
    b1, b2 = scene_object(wide, 1, "kpi_1_value")["box"], scene_object(wide, 1, "kpi_2_value")["box"]
    assert a1[1] == a2[1] and a1[0] < a2[0]
    assert b1[0] == b2[0] and b1[1] < b2[1]
    assert scene_object(wide, 1, "summary_1")["box"][0] + scene_object(wide, 1, "summary_1")["box"][2] < b1[0]
    assert scene_object(standard, 1, "summary_1")["box"][1] > a1[1]


@pytest.mark.parametrize("kpis,message", [
    ([{"value": "{{nim_current:pct2}}", "label": "NIM, FTE"}], "two or three"),
    ([{"value": "{{nim_current:pct2}}", "label": "NIM, FTE"}] * 4, "two or three"),
    ([{"value": "Strong", "label": "NIM, FTE"}, {"value": "{{nim_current:pct2}}", "label": "NIM, FTE"}], "source-bound"),
    ([{"value": "{{nim_current:pct2}}"}, {"value": "{{nim_current:pct2}}", "label": "NIM, FTE"}], "'value' and 'label'"),
])
def test_key_figures_are_few_and_source_bound(rich, token_document, kpis, message):
    source, spec = rich
    spec["slides"][1]["kpis"] = kpis
    with pytest.raises(DeckError, match=message):
        compile_deck(spec, Data(source), token_document)


def test_table_layout_follows_content_and_ratio(rich, token_document):
    source, spec = rich
    standard = compile_deck(spec, Data(source), token_document, "4:3")
    wide = compile_deck(spec, Data(source), token_document, "16:9")
    table = scene_object(standard, 8, "table")
    assert table["total_row"] is True and table["align"] == ["l", "r"]
    assert table["widths"] == pytest.approx([2 / 3, 1 / 3])
    # The note sits under the table it explains, not at a fixed position far below.
    note = scene_object(standard, 8, "table_note")
    assert note["box"][1] == pytest.approx(table["box"][1] + table["box"][3] + 0.3) and note["role"] == "body"
    # In 16:9 a two-column table sits beside its takeaway instead of spanning the slide.
    wide_table, side = scene_object(wide, 8, "table"), scene_object(wide, 8, "table_note")
    assert wide_table["box"][2] < 8 and side["box"][0] > wide_table["box"][0] + wide_table["box"][2] and side["box"][1] == wide_table["box"][1]
    spec["slides"][8]["table"]["headers"] = ["Funding source", "Balance", "Comment"]
    for row, comment in zip(spec["slides"][8]["table"]["rows"], ("Stable", "Falling", "Reconciled")):
        row.append(comment)
    three = compile_deck(spec, Data(source), token_document, "16:9")
    assert scene_object(three, 8, "table")["box"][2] > 12 and scene_object(three, 8, "table")["align"] == ["l", "r", "l"]


def test_peer_chart_shows_the_median_and_respects_precision(rich, token_document):
    source, spec = rich
    scene = compile_deck(spec, Data(source), token_document)
    chart = scene_object(scene, 6, "peer_chart")
    assert chart["categories"] == ["Peer A", "CNB", "Peer B", "Peer C", "Peer median"]
    assert chart["series"][0]["refs"][-1] == "peer_nim_median" and chart["number_format"] == "0.0%"
    assert chart["point_colors"] == {"CNB": "accent", "Peer median": "ink"}
    assert scene_object(scene, 6, "peer_table")["rows"][1:3] == [["CNB", "3.2%"], ["Peer median", "3.0%"]]
    spec["slides"][6]["peer"]["format"] = "pct4"
    with pytest.raises(DeckError, match="peer.format"):
        compile_deck(spec, Data(source), token_document)
    spec["slides"][6]["peer"]["format"] = "pct2"
    spec["slides"][6]["peer"]["records"][1]["bank"] = "Peer median"
    with pytest.raises(DeckError, match="reserved"):
        compile_deck(spec, Data(source), token_document)


def test_source_note_optional_only_on_cover_and_divider(rich, token_document):
    source, spec = rich
    scene = compile_deck(spec, Data(source), token_document)
    assert "source" not in [obj["name"] for obj in scene[0]["objects"]]
    assert "source" not in [obj["name"] for obj in scene[7]["objects"]]
    del spec["slides"][3]["source_note"]
    with pytest.raises(DeckError, match="missing required 'source_note'"):
        compile_deck(spec, Data(source), token_document)


def test_unknown_chart_and_table_keys_rejected(rich, token_document):
    source, spec = rich
    spec["slides"][3]["chart"]["secondary_axis"] = True
    with pytest.raises(DeckError, match="unknown chart keys"):
        compile_deck(spec, Data(source), token_document)
    del spec["slides"][3]["chart"]["secondary_axis"]
    spec["slides"][8]["table"]["style"] = "grid"
    with pytest.raises(DeckError, match="unknown table keys"):
        compile_deck(spec, Data(source), token_document)
