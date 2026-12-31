"""What-if analysis tools: Goal Seek, Data Tables, and named Scenarios."""

from __future__ import annotations

from typing import Any

from .engine.base import ToolResult
from .contracts import excel_tool
from .runtime import get_engine

# (workbook_id, scenario_name) -> {"sheet": str, "cell_values": {cell_ref: value}}
_SCENARIOS: dict[tuple[str, str], dict[str, Any]] = {}


@excel_tool(group="whatif")
def goal_seek(
    workbook_id: str, sheet: str, target_cell: str, target_value: float, variable_cell: str
) -> ToolResult:
    """
    Find the input value that makes a formula reach a target result.

    Description: Adjusts variable_cell until target_cell's formula evaluates to
        target_value, exactly as What-If Analysis > Goal Seek would, and writes
        the found value into variable_cell.
    Navigation Flow: Data > Forecast > What-If Analysis > Goal Seek
    Keyboard Shortcut: Alt+A, W, G
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        target_cell: Cell containing the formula to solve, e.g. "B4".
        target_value: Desired result for target_cell.
        variable_cell: Cell whose value should be adjusted, e.g. "B2".
    Returns:
        ToolResult reporting the value found for variable_cell.
    """
    result = get_engine(workbook_id).goal_seek(sheet, target_cell, target_value, variable_cell)
    return ToolResult(
        ok=True,
        summary=f"Goal Seek set {sheet}!{variable_cell} = {result} so {target_cell} = {target_value}",
        details={"variable_value": result},
    )


@excel_tool(group="whatif")
def create_data_table(
    workbook_id: str,
    sheet: str,
    formula_cell: str,
    result_range: str,
    row_input_cell: str | None = None,
    column_input_cell: str | None = None,
) -> ToolResult:
    """
    Build a one- or two-variable Data Table.

    Description: Recomputes formula_cell's result across a grid of substitute
        input values laid out in result_range, exactly as Data > What-If Analysis
        > Data Table would. Supply row_input_cell for a table with substitute
        values across the top row, column_input_cell for substitute values down
        the left column, or both for a two-variable table.
    Navigation Flow: Data > Forecast > What-If Analysis > Data Table
    Keyboard Shortcut: Alt+A, W, T
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        formula_cell: Cell containing the formula being tabulated, referenced from
            the top-left cell of result_range.
        result_range: A1-style range containing the substitute values and where
            results will be written, e.g. "D1:H6".
        row_input_cell: Cell to substitute with values from the table's top row.
        column_input_cell: Cell to substitute with values from the table's left column.
    Returns:
        ToolResult describing what changed.
    """
    get_engine(workbook_id).create_data_table(
        sheet, formula_cell, result_range,
        row_input_cell=row_input_cell, column_input_cell=column_input_cell,
    )
    return ToolResult(ok=True, summary=f"Built data table in {sheet}!{result_range}")


@excel_tool(group="whatif")
def save_scenario(workbook_id: str, scenario_name: str, sheet: str, cell_values: dict[str, Any]) -> ToolResult:
    """
    Save a named what-if scenario (a snapshot of input cell values).

    Description: Records a set of cell values under a scenario name so they can be
        reapplied later for comparison, exactly as Scenario Manager > Add would.
    Navigation Flow: Data > Forecast > What-If Analysis > Scenario Manager > Add
    Keyboard Shortcut: Alt+A, W, S
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        scenario_name: Name to save this scenario under, e.g. "Best Case".
        sheet: Sheet the cells belong to.
        cell_values: Mapping of cell reference to value, e.g. {"B2": 0.08, "B3": 3}.
    Returns:
        ToolResult confirming the scenario was saved.
    """
    _SCENARIOS[(workbook_id, scenario_name)] = {"sheet": sheet, "cell_values": dict(cell_values)}
    return ToolResult(ok=True, summary=f"Saved scenario {scenario_name!r} ({len(cell_values)} cell(s)) on {sheet}")


@excel_tool(group="whatif")
def apply_scenario(workbook_id: str, scenario_name: str) -> ToolResult:
    """
    Apply a previously saved what-if scenario.

    Description: Writes a saved scenario's cell values back onto the sheet,
        exactly as selecting it in Scenario Manager and clicking Show would.
    Navigation Flow: Data > Forecast > What-If Analysis > Scenario Manager > Show
    Keyboard Shortcut: Alt+A, W, S
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        scenario_name: Name of a scenario previously saved with save_scenario.
    Returns:
        ToolResult describing what changed.
    """
    key = (workbook_id, scenario_name)
    if key not in _SCENARIOS:
        raise KeyError(f"No saved scenario named {scenario_name!r} for this workbook.")
    scenario = _SCENARIOS[key]
    engine = get_engine(workbook_id)
    for cell_ref, value in scenario["cell_values"].items():
        engine.set_range_values(scenario["sheet"], cell_ref, [[value]])
    return ToolResult(ok=True, summary=f"Applied scenario {scenario_name!r} on {scenario['sheet']}")
