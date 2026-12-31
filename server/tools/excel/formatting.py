"""Formatting tools — everything under Excel's Home > Font / Number / Alignment,
plus Format Cells and conditional formatting.
"""

from __future__ import annotations

from typing import Literal

from .engine.base import ToolResult
from .colors import parse_color
from .contracts import excel_tool
from .runtime import get_engine


@excel_tool(group="formatting")
def apply_number_format(workbook_id: str, sheet: str, range_ref: str, format_code: str) -> ToolResult:
    """
    Apply a number format to a cell range.

    Description: Sets the display format (currency, percentage, date, custom, ...)
        for the given range, exactly as Format Cells > Number would.
    Navigation Flow: Home > Number > Number Format dropdown (or Format Cells > Number tab)
    Keyboard Shortcut: Ctrl+1 (opens Format Cells), or Ctrl+Shift+$ for currency shortcut
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        range_ref: A1-style range, e.g. "B2:B50".
        format_code: Number format code, e.g. "#,##0.00" or "0.00%" or "DD/MM/YYYY".
    Returns:
        ToolResult describing what changed.
    """
    get_engine(workbook_id).set_number_format(sheet, range_ref, format_code)
    return ToolResult(ok=True, summary=f"Applied number format {format_code!r} to {sheet}!{range_ref}")


@excel_tool(group="formatting")
def set_font_style(
    workbook_id: str,
    sheet: str,
    range_ref: str,
    bold: bool | None = None,
    italic: bool | None = None,
    size: float | None = None,
    color_rgb: str | None = None,
) -> ToolResult:
    """
    Set font styling (bold, italic, size, color) for a cell range.

    Description: Changes text weight, slant, size, and/or color, exactly as the
        Home tab's Font group controls would.
    Navigation Flow: Home > Font group (Bold / Italic / Font Size / Font Color)
    Keyboard Shortcut: Ctrl+B (bold), Ctrl+I (italic)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        range_ref: A1-style range, e.g. "A1:D1".
        bold: True/False to set bold, or omit to leave unchanged.
        italic: True/False to set italic, or omit to leave unchanged.
        size: Font size in points, or omit to leave unchanged.
        color_rgb: Font color as a hex string, e.g. "FF0000" or "#FF0000", or omit
            to leave unchanged.
    Returns:
        ToolResult describing what changed.
    """
    parsed_color = parse_color(color_rgb) if color_rgb is not None else None
    get_engine(workbook_id).set_font(sheet, range_ref, bold=bold, italic=italic, size=size, color_rgb=parsed_color)
    return ToolResult(ok=True, summary=f"Updated font style on {sheet}!{range_ref}")


@excel_tool(group="formatting")
def set_fill_color(workbook_id: str, sheet: str, range_ref: str, color_rgb: str) -> ToolResult:
    """
    Set the background fill color of a cell range.

    Description: Fills the given range with a solid background color, exactly as
        the Fill Color bucket icon would.
    Navigation Flow: Home > Font group > Fill Color
    Keyboard Shortcut: Alt+H, H (opens the Fill Color menu)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        range_ref: A1-style range, e.g. "A1:A10".
        color_rgb: Fill color as a hex string, e.g. "FFC7CE" or "#FFC7CE".
    Returns:
        ToolResult describing what changed.
    """
    parsed_color = parse_color(color_rgb)
    get_engine(workbook_id).set_fill_color(sheet, range_ref, parsed_color)
    return ToolResult(ok=True, summary=f"Set fill color 0x{parsed_color:06X} on {sheet}!{range_ref}")


@excel_tool(group="formatting")
def set_borders(
    workbook_id: str, sheet: str, range_ref: str, style: Literal["none", "thin", "medium", "thick"] = "thin"
) -> ToolResult:
    """
    Apply a uniform border to all sides of a cell range.

    Description: Draws borders around and inside the given range, exactly as
        Format Cells > Border would with a uniform line style.
    Navigation Flow: Home > Font group > Borders dropdown (or Format Cells > Border tab)
    Keyboard Shortcut: Ctrl+Shift+7 (outline border)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        range_ref: A1-style range, e.g. "A1:D10".
        style: Border weight — "none", "thin", "medium", or "thick".
    Returns:
        ToolResult describing what changed.
    """
    get_engine(workbook_id).set_borders(sheet, range_ref, style)
    return ToolResult(ok=True, summary=f"Applied {style} borders to {sheet}!{range_ref}")


@excel_tool(group="formatting")
def set_alignment(
    workbook_id: str,
    sheet: str,
    range_ref: str,
    horizontal: Literal["left", "center", "right", "standard"] | None = None,
    vertical: Literal["top", "center", "bottom", "standard"] | None = None,
) -> ToolResult:
    """
    Set horizontal and/or vertical text alignment for a cell range.

    Description: Aligns cell contents, exactly as the Home tab's Alignment group
        buttons would.
    Navigation Flow: Home > Alignment group
    Keyboard Shortcut: Alt+H, A, C (center), Alt+H, A, L (left), Alt+H, A, R (right)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        range_ref: A1-style range, e.g. "A1:D1".
        horizontal: "left", "center", "right", or "standard" (default), or omit.
        vertical: "top", "center", "bottom", or "standard" (default), or omit.
    Returns:
        ToolResult describing what changed.
    """
    get_engine(workbook_id).set_alignment(sheet, range_ref, horizontal=horizontal, vertical=vertical)
    return ToolResult(ok=True, summary=f"Set alignment on {sheet}!{range_ref}")


@excel_tool(group="formatting")
def merge_cells(workbook_id: str, sheet: str, range_ref: str, merge: bool = True) -> ToolResult:
    """
    Merge or unmerge a cell range.

    Description: Combines the given range into one merged cell (or splits it back
        apart), exactly as Merge & Center would.
    Navigation Flow: Home > Alignment group > Merge & Center dropdown
    Keyboard Shortcut: Alt+H, M, M (Merge Cells)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        range_ref: A1-style range, e.g. "A1:C1".
        merge: True to merge (default), False to unmerge.
    Returns:
        ToolResult describing what changed.
    """
    get_engine(workbook_id).merge_cells(sheet, range_ref, merge)
    action = "Merged" if merge else "Unmerged"
    return ToolResult(ok=True, summary=f"{action} {sheet}!{range_ref}")


@excel_tool(group="formatting")
def set_column_width(workbook_id: str, sheet: str, column: str, width_chars: float) -> ToolResult:
    """
    Set a column's width.

    Description: Resizes a column, exactly as dragging its header border or using
        Column Width would. Width is approximate, in "characters" at default font
        size (matching Excel's own column-width unit).
    Navigation Flow: Home > Cells group > Format > Column Width
    Keyboard Shortcut: Alt+H, O, W
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        column: Column letter, e.g. "B".
        width_chars: Desired width in characters, e.g. 12.
    Returns:
        ToolResult describing what changed.
    """
    get_engine(workbook_id).set_column_width(sheet, column, width_chars)
    return ToolResult(ok=True, summary=f"Set column {column} width to {width_chars} on {sheet}")


@excel_tool(group="formatting")
def set_row_height(workbook_id: str, sheet: str, row: int, height_points: float) -> ToolResult:
    """
    Set a row's height.

    Description: Resizes a row, exactly as dragging its header border or using Row
        Height would.
    Navigation Flow: Home > Cells group > Format > Row Height
    Keyboard Shortcut: Alt+H, O, H
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        row: 1-based row number, e.g. 3.
        height_points: Desired height in points, e.g. 18.
    Returns:
        ToolResult describing what changed.
    """
    get_engine(workbook_id).set_row_height(sheet, row, height_points)
    return ToolResult(ok=True, summary=f"Set row {row} height to {height_points}pt on {sheet}")


@excel_tool(group="formatting")
def freeze_panes(workbook_id: str, sheet: str, rows: int, columns: int) -> ToolResult:
    """
    Freeze a number of header rows and/or columns.

    Description: Locks the top N rows and/or left N columns in place while
        scrolling, exactly as View > Freeze Panes would.
    Navigation Flow: View > Window > Freeze Panes
    Keyboard Shortcut: Alt+W, F
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        rows: Number of top rows to freeze (0 for none).
        columns: Number of left columns to freeze (0 for none).
    Returns:
        ToolResult describing what changed.
    """
    get_engine(workbook_id).freeze_panes(sheet, rows, columns)
    return ToolResult(ok=True, summary=f"Froze {rows} row(s) and {columns} column(s) on {sheet}")


@excel_tool(group="formatting")
def highlight_cells_by_formula(
    workbook_id: str,
    sheet: str,
    range_ref: str,
    formula: str,
    fill_rgb: str | None = None,
    font_color_rgb: str | None = None,
    bold: bool | None = None,
) -> ToolResult:
    """
    Apply conditional formatting driven by a boolean formula.

    Description: Highlights cells in the range whenever the given formula
        evaluates to TRUE for that cell, exactly as "Use a formula to determine
        which cells to format" in Conditional Formatting would (e.g. highlighting
        duplicates with a COUNTIF formula).
    Navigation Flow: Home > Styles > Conditional Formatting > New Rule > "Use a
        formula to determine which cells to format"
    Keyboard Shortcut: Alt+H, L (opens Conditional Formatting menu)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        range_ref: A1-style range the rule applies to, e.g. "A2:A100".
        formula: Boolean formula evaluated relative to the range's top-left cell,
            e.g. "=COUNTIF($A$2:$A$100,A2)>1" to flag duplicates.
        fill_rgb: Fill color to apply when the formula is TRUE, as a hex string
            e.g. "FFC7CE" or "#FFC7CE", optional.
        font_color_rgb: Font color to apply when TRUE, as a hex string, optional.
        bold: Whether matched cells should be bold, optional.
    Returns:
        ToolResult describing what changed.
    """
    style: dict[str, object] = {}
    if fill_rgb is not None:
        style["fill_rgb"] = parse_color(fill_rgb)
    if font_color_rgb is not None:
        style["font_color_rgb"] = parse_color(font_color_rgb)
    if bold is not None:
        style["bold"] = bold
    get_engine(workbook_id).add_conditional_format(sheet, range_ref, {"formula": formula, "style": style})
    return ToolResult(ok=True, summary=f"Added conditional formatting rule {formula!r} on {sheet}!{range_ref}")
