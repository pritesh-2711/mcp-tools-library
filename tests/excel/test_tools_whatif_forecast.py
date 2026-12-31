"""Integration tests for the what-if analysis + forecast tool groups against real
LibreOffice."""

from __future__ import annotations

import pytest

from server.tools.excel import dispatch


def test_goal_seek_tool(open_fixture):
    workbook_id, engine, _ = open_fixture("loan.xlsx")
    result = dispatch("goal_seek", {
        "workbook_id": workbook_id, "sheet": "Loan", "target_cell": "B4",
        "target_value": 2600.0, "variable_cell": "B1",
    })
    assert result.ok
    assert result.details["variable_value"] > 10000
    assert engine.get_range_values("Loan", "B1")[0][0] == pytest.approx(result.details["variable_value"])


def test_save_and_apply_scenario_tool(open_fixture):
    workbook_id, engine, _ = open_fixture("loan.xlsx")
    dispatch("save_scenario", {
        "workbook_id": workbook_id, "scenario_name": "Higher Rate", "sheet": "Loan",
        "cell_values": {"B2": 0.08, "B3": 3},
    })
    dispatch("apply_scenario", {"workbook_id": workbook_id, "scenario_name": "Higher Rate"})
    assert engine.get_range_values("Loan", "B2")[0][0] == 0.08
    assert engine.get_range_values("Loan", "B3")[0][0] == 3.0


def test_apply_scenario_rejects_unknown_name(open_fixture):
    workbook_id, _, _ = open_fixture("loan.xlsx")
    with pytest.raises(KeyError):
        dispatch("apply_scenario", {"workbook_id": workbook_id, "scenario_name": "Nonexistent"})


def test_create_data_table_one_variable(open_fixture):
    workbook_id, engine, _ = open_fixture("loan.xlsx")
    # Column input cell = B2 (Rate); substitute rates go down column D starting D2,
    # formula reference in D1 points at the Payment cell (B4).
    engine.set_formula("Loan", "D1", "=B4")
    engine.set_range_values("Loan", "D2:D5", [[0.03], [0.04], [0.05], [0.06]])
    result = dispatch("create_data_table", {
        "workbook_id": workbook_id, "sheet": "Loan",
        "formula_cell": "D1", "result_range": "D1:E5",
        "column_input_cell": "B2",
    })
    assert result.ok

    payments = [engine.get_range_values("Loan", f"E{r}")[0][0] for r in range(2, 6)]
    # Payment must increase monotonically with rate, and the row matching the
    # fixture's base rate (0.05, row 4) must equal D1's own computed value.
    assert payments == sorted(payments)
    assert payments[2] == pytest.approx(engine.get_range_values("Loan", "D1")[0][0])


def test_forecast_linear_formula_tool(open_fixture):
    workbook_id, engine, _ = open_fixture("forecast.xlsx")
    engine.set_range_values("Trend", "A8:A9", [[7], [8]])  # future period numbers to forecast for
    result = dispatch("forecast_linear_formula", {
        "workbook_id": workbook_id, "sheet": "Trend",
        "known_x_range": "A2:A7", "known_y_range": "B2:B7",
        "new_x_range": "A8:A9", "output_range": "B8:B9",
    })
    assert result.ok
    values = [row[0] for row in engine.get_range_values("Trend", "B8:B9")]
    assert values[0] > 155.0  # continuing the upward trend past the last known value
    assert values[1] > values[0]


def test_forecast_moving_average_tool(open_fixture):
    workbook_id, engine, _ = open_fixture("forecast.xlsx")
    result = dispatch("forecast_moving_average", {
        "workbook_id": workbook_id, "sheet": "Trend",
        "history_range": "B2:B7", "output_range": "B8:B9", "window": 3,
    })
    assert result.ok
    # trailing 3-period average of [128, 140, 155]
    assert result.details["forecast_value"] == pytest.approx((128 + 140 + 155) / 3)
    values = [row[0] for row in engine.get_range_values("Trend", "B8:B9")]
    assert values == [pytest.approx((128 + 140 + 155) / 3)] * 2
