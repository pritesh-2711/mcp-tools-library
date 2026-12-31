"""Forecast tools.

Two implementation styles, both landing live in the sheet (constraint #1) -
demonstrating the two approaches plan.md explicitly allows for any Excel
capability: a native-formula path (forecast_linear_formula, using real
FORECAST.LINEAR formulas the engine recalculates) and a computed-via-PyPI-package
path (forecast_moving_average, using numpy, with the *result* written live).
"""

from __future__ import annotations

import re

import numpy as np

from .engine.base import ToolResult
from .contracts import excel_tool
from .runtime import get_engine

_CELL_RE = re.compile(r"^([A-Za-z]+)(\d+)$")


def _split_cell_ref(cell_ref: str) -> tuple[str, int]:
    match = _CELL_RE.match(cell_ref.strip())
    if not match:
        raise ValueError(f"Not a single-cell reference: {cell_ref!r}")
    return match.group(1).upper(), int(match.group(2))


def _offset_cell_ref(cell_ref: str, row_offset: int) -> str:
    col, row = _split_cell_ref(cell_ref)
    return f"{col}{row + row_offset}"


@excel_tool(group="forecast")
def forecast_linear_formula(
    workbook_id: str,
    sheet: str,
    known_x_range: str,
    known_y_range: str,
    new_x_range: str,
    output_range: str,
) -> ToolResult:
    """
    Forecast future values with live FORECAST.LINEAR formulas.

    Description: Writes one real FORECAST.LINEAR formula per row, projecting
        known_y_range's trend onto each value in new_x_range, exactly as typing
        =FORECAST.LINEAR(...) for each future period would. Results recalculate
        automatically if the historical data changes.
    Navigation Flow: Data > Forecast > Forecast Sheet (or type =FORECAST.LINEAR
        directly into a cell)
    Keyboard Shortcut: Alt+A, F1 (Forecast Sheet)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        known_x_range: A1-style range of known period/x values, e.g. "A2:A7".
        known_y_range: A1-style range of known observed values, e.g. "B2:B7".
        new_x_range: A1-style single-column range of future period/x values to
            forecast for, e.g. "A8:A13".
        output_range: A1-style single-column range (same length as new_x_range)
            to write the forecast formulas into, e.g. "B8:B13".
    Returns:
        ToolResult reporting how many forecast formulas were written.
    """
    engine = get_engine(workbook_id)
    new_x_start = new_x_range.split(":")[0]
    output_start = output_range.split(":")[0]
    new_x_values = engine.get_range_values(sheet, new_x_range)
    known_x_abs = _to_absolute(known_x_range)
    known_y_abs = _to_absolute(known_y_range)

    count = len(new_x_values)
    for row_offset in range(count):
        new_x_cell = _offset_cell_ref(new_x_start, row_offset)
        out_cell = _offset_cell_ref(output_start, row_offset)
        formula = f"=FORECAST.LINEAR({new_x_cell},{known_y_abs},{known_x_abs})"
        engine.set_formula(sheet, out_cell, formula)

    return ToolResult(ok=True, summary=f"Wrote {count} FORECAST.LINEAR formula(s) into {sheet}!{output_range}")


@excel_tool(group="forecast")
def forecast_moving_average(
    workbook_id: str, sheet: str, history_range: str, output_range: str, window: int = 3
) -> ToolResult:
    """
    Forecast future values as a trailing moving average, computed via numpy.

    Description: Computes the average of the last `window` known values and
        writes that constant into every cell of output_range as the forecast -
        a common simple forecast for stable/seasonless series. Computed with
        numpy and written back as plain values (contrast with
        forecast_linear_formula's live-formula approach).
    Navigation Flow: Data > Forecast > Forecast Sheet (moving-average option)
    Keyboard Shortcut: Alt+A, F1 (Forecast Sheet)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        history_range: A1-style single-column range of known historical values,
            e.g. "B2:B7".
        output_range: A1-style single-column range to write the forecast
            constant into, e.g. "B8:B13".
        window: Number of trailing periods to average, default 3.
    Returns:
        ToolResult reporting the computed forecast value.
    """
    engine = get_engine(workbook_id)
    history = [row[0] for row in engine.get_range_values(sheet, history_range)]
    if len(history) < window:
        raise ValueError(f"Need at least {window} historical value(s), got {len(history)}.")
    forecast_value = float(np.mean(history[-window:]))

    output_start = output_range.split(":")[0]
    output_values = engine.get_range_values(sheet, output_range)
    for row_offset in range(len(output_values)):
        cell_ref = _offset_cell_ref(output_start, row_offset)
        engine.set_range_values(sheet, cell_ref, [[forecast_value]])

    return ToolResult(
        ok=True,
        summary=f"Forecast (trailing {window}-period average) = {forecast_value:.4g}, written to {sheet}!{output_range}",
        details={"forecast_value": forecast_value},
    )


def _to_absolute(range_ref: str) -> str:
    """Turn "A2:A7" into "$A$2:$A$7" so a formula copied to multiple rows stays fixed."""
    parts = range_ref.split(":")
    return ":".join(_cell_to_absolute(p) for p in parts)


def _cell_to_absolute(cell_ref: str) -> str:
    col, row = _split_cell_ref(cell_ref)
    return f"${col}${row}"
