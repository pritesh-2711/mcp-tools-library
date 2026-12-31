"""Pivot table tools."""

from __future__ import annotations

from .engine.base import ToolResult
from .contracts import excel_tool
from .runtime import get_engine


@excel_tool(group="pivots")
def create_pivot_table(
    workbook_id: str,
    source_sheet: str,
    source_range: str,
    dest_sheet: str,
    dest_cell: str,
    row_fields: list[str],
    data_fields: list[dict[str, str]],
    column_fields: list[str] | None = None,
    filter_fields: list[str] | None = None,
    pivot_name: str = "PivotTable1",
) -> ToolResult:
    """
    Create a pivot table summarizing a source range.

    Description: Builds a live pivot table from the source range and places it at
        the destination cell, exactly as Insert > PivotTable would, with the given
        row/column/filter/value field layout.
    Navigation Flow: Insert > Tables > PivotTable
    Keyboard Shortcut: Alt+N, V (Insert PivotTable)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        source_sheet: Sheet containing the source data.
        source_range: A1-style range of the source data, including headers, e.g. "A1:D50".
        dest_sheet: Sheet to place the pivot table on (can be the same as source_sheet).
        dest_cell: Top-left cell for the pivot table, e.g. "F1".
        row_fields: Column header names from the source range to use as row labels.
        data_fields: Value fields to aggregate, e.g.
            [{"field": "Revenue", "function": "sum"}]. function is one of
            "sum", "count", "average", "max", "min", "product".
        column_fields: Column header names to use as column labels, optional.
        filter_fields: Column header names to use as report filters, optional.
        pivot_name: Name for the pivot table object.
    Returns:
        ToolResult naming the created pivot table.
    """
    name = get_engine(workbook_id).create_pivot_table(
        source_sheet,
        source_range,
        dest_sheet,
        dest_cell,
        row_fields=row_fields,
        column_fields=column_fields,
        data_fields=data_fields,
        filter_fields=filter_fields,
        pivot_name=pivot_name,
    )
    return ToolResult(ok=True, summary=f"Created pivot table {name!r} at {dest_sheet}!{dest_cell}")


@excel_tool(group="pivots")
def refresh_pivot_table(workbook_id: str, sheet: str, pivot_name: str) -> ToolResult:
    """
    Refresh a pivot table after its source data has changed.

    Description: Recomputes the pivot table's rows/columns/values from the current
        state of its source range, exactly as right-click > Refresh would.
    Navigation Flow: Right-click the pivot table > Refresh (or PivotTable Analyze > Refresh)
    Keyboard Shortcut: Alt+F5
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet the pivot table is on.
        pivot_name: Name of the pivot table to refresh.
    Returns:
        ToolResult describing what changed.
    """
    get_engine(workbook_id).refresh_pivot_table(sheet, pivot_name)
    return ToolResult(ok=True, summary=f"Refreshed pivot table {pivot_name!r} on {sheet}")
