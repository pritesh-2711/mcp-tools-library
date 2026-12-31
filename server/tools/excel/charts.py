"""Chart tools."""

from __future__ import annotations

from typing import Literal

from .engine.base import ToolResult
from .contracts import excel_tool
from .runtime import get_engine

ChartType = Literal["column", "bar", "line", "pie", "area", "scatter"]


@excel_tool(group="charts")
def create_chart(
    workbook_id: str,
    sheet: str,
    chart_name: str,
    range_ref: str,
    chart_type: ChartType,
    anchor_cell: str,
    width_mm: float = 120,
    height_mm: float = 80,
    title: str | None = None,
) -> ToolResult:
    """
    Insert a chart built from a data range.

    Description: Creates a live chart object anchored at the given cell, sourced
        from the data range, exactly as Insert > Charts would.
    Navigation Flow: Insert > Charts > (choose chart type)
    Keyboard Shortcut: Alt+F1 (insert a default chart on the current sheet)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name containing both the data range and the chart anchor.
        chart_name: Name for the chart object.
        range_ref: A1-style source data range including headers, e.g. "A1:B7".
        chart_type: One of "column", "bar", "line", "pie", "area", "scatter".
        anchor_cell: Top-left cell to anchor the chart at, e.g. "D2".
        width_mm: Chart width in millimeters.
        height_mm: Chart height in millimeters.
        title: Optional chart title text.
    Returns:
        ToolResult naming the created chart.
    """
    get_engine(workbook_id).create_chart(
        sheet, chart_name, range_ref, chart_type,
        anchor_cell=anchor_cell, width_mm=width_mm, height_mm=height_mm, title=title,
    )
    return ToolResult(ok=True, summary=f"Created {chart_type} chart {chart_name!r} on {sheet} at {anchor_cell}")


@excel_tool(group="charts")
def change_chart_type(workbook_id: str, sheet: str, chart_name: str, chart_type: ChartType) -> ToolResult:
    """
    Change an existing chart's type.

    Description: Switches the chart's visualization type while keeping its data
        source and position, exactly as right-click > Change Chart Type would.
    Navigation Flow: Select chart > Chart Design > Change Chart Type
    Keyboard Shortcut: Alt+J, C, T (Change Chart Type, chart selected)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet the chart is on.
        chart_name: Name of the chart to modify.
        chart_type: One of "column", "bar", "line", "pie", "area", "scatter".
    Returns:
        ToolResult describing what changed.
    """
    get_engine(workbook_id).set_chart_type(sheet, chart_name, chart_type)
    return ToolResult(ok=True, summary=f"Changed chart {chart_name!r} on {sheet} to {chart_type}")
