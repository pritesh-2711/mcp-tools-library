"""Formula and shortcut tools — real formulas written into the live sheet (never
precomputed constants), plus named ranges, sort, autofilter, and find & replace.
"""

from __future__ import annotations

from typing import Any

from .engine.base import ToolResult
from .contracts import excel_tool
from .runtime import get_engine


@excel_tool(group="formulas")
def set_cell_formula(workbook_id: str, sheet: str, cell_ref: str, formula: str) -> ToolResult:
    """
    Enter a formula into a single cell.

    Description: Writes a real, live formula into the cell — recalculated by the
        engine like any formula a human typed in, not a precomputed value.
    Navigation Flow: Click the cell, type "=" followed by the formula, press Enter
    Keyboard Shortcut: Enter (confirms formula entry)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        cell_ref: A1-style cell reference, e.g. "C2".
        formula: Formula text starting with "=", e.g. "=SUM(A1:A10)".
    Returns:
        ToolResult describing what changed.
    """
    get_engine(workbook_id).set_formula(sheet, cell_ref, formula)
    return ToolResult(ok=True, summary=f"Set formula {formula!r} at {sheet}!{cell_ref}")


@excel_tool(group="formulas")
def read_cell_formula(workbook_id: str, sheet: str, cell_ref: str) -> ToolResult:
    """
    Read back the formula (or literal value) currently in a cell.

    Description: Returns exactly what the Formula Bar would show for this cell.
    Navigation Flow: Click the cell and read the Formula Bar
    Keyboard Shortcut: Ctrl+` (toggle Show Formulas view)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        cell_ref: A1-style cell reference, e.g. "C2".
    Returns:
        ToolResult whose summary contains the formula/value text.
    """
    formula = get_engine(workbook_id).get_formula(sheet, cell_ref)
    return ToolResult(ok=True, summary=formula, details={"formula": formula})


@excel_tool(group="formulas")
def define_named_range(workbook_id: str, name: str, sheet: str, range_ref: str) -> ToolResult:
    """
    Create (or replace) a named range.

    Description: Gives a range a name that formulas elsewhere in the workbook can
        reference instead of the raw address.
    Navigation Flow: Formulas > Defined Names > Define Name
    Keyboard Shortcut: Ctrl+F3 (Name Manager)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        name: Name to assign, e.g. "SalesTotal". Must be a valid identifier
            (letters, digits, underscores; cannot start with a digit).
        sheet: Sheet the range lives on.
        range_ref: A1-style range, e.g. "B2:B50".
    Returns:
        ToolResult describing what changed.
    """
    get_engine(workbook_id).set_named_range(name, sheet, range_ref)
    return ToolResult(ok=True, summary=f"Defined name {name!r} = {sheet}!{range_ref}")


@excel_tool(group="formulas")
def sort_range(workbook_id: str, sheet: str, range_ref: str, sort_keys: list[dict[str, Any]]) -> ToolResult:
    """
    Sort a range by one or more columns.

    Description: Reorders rows in the range, exactly as Data > Sort would, using
        the range's first row as headers.
    Navigation Flow: Data > Sort & Filter > Sort
    Keyboard Shortcut: Alt+A, S, S (opens the Sort dialog)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        range_ref: A1-style range including the header row, e.g. "A1:D50".
        sort_keys: List of sort keys in priority order, e.g.
            [{"column_index": 0, "ascending": true}, {"column_index": 2, "ascending": false}].
            column_index is 0-based, relative to the left edge of range_ref.
    Returns:
        ToolResult describing what changed.
    """
    get_engine(workbook_id).sort_range(sheet, range_ref, sort_keys)
    return ToolResult(ok=True, summary=f"Sorted {sheet}!{range_ref} by {len(sort_keys)} key(s)")


@excel_tool(group="formulas")
def enable_autofilter(workbook_id: str, sheet: str, range_ref: str) -> ToolResult:
    """
    Turn on AutoFilter dropdowns for a range.

    Description: Adds filter dropdown arrows to the header row of the range,
        exactly as Data > Filter would.
    Navigation Flow: Data > Sort & Filter > Filter
    Keyboard Shortcut: Ctrl+Shift+L
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        range_ref: A1-style range including the header row, e.g. "A1:D50".
    Returns:
        ToolResult describing what changed.
    """
    get_engine(workbook_id).set_autofilter(sheet, range_ref)
    return ToolResult(ok=True, summary=f"Enabled AutoFilter on {sheet}!{range_ref}")


@excel_tool(group="formulas")
def find_and_replace(
    workbook_id: str,
    sheet: str,
    find: str,
    replace: str,
    match_case: bool = False,
    whole_cell: bool = False,
) -> ToolResult:
    """
    Find and replace text within a sheet.

    Description: Replaces every occurrence of `find` with `replace` on the given
        sheet, exactly as the Find & Replace dialog's "Replace All" would.
    Navigation Flow: Home > Editing > Find & Select > Replace
    Keyboard Shortcut: Ctrl+H
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        find: Text to search for.
        replace: Text to replace matches with.
        match_case: Whether the search is case-sensitive.
        whole_cell: Whether the match must occupy the entire cell contents.
    Returns:
        ToolResult reporting how many replacements were made.
    """
    count = get_engine(workbook_id).find_replace(sheet, find, replace, match_case=match_case, whole_cell=whole_cell)
    return ToolResult(ok=True, summary=f"Replaced {count} occurrence(s) of {find!r} with {replace!r} on {sheet}")


@excel_tool(group="formulas")
def write_values(workbook_id: str, sheet: str, range_ref: str, values: list[list[Any]]) -> ToolResult:
    """
    Type a grid of values (or formulas) into a range.

    Description: Enters the given values into the range cell-by-cell exactly as a
        human typing them in would — strings starting with "=" become live
        formulas, everything else becomes literal text/number/boolean content.
    Navigation Flow: Click the top-left cell and type values, pressing Tab/Enter
        to move between cells
    Keyboard Shortcut: Tab (next cell), Enter (next row)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to operate on.
        range_ref: A1-style range matching the shape of `values`, e.g. "A1:B3".
        values: Row-major 2D list of values to write, e.g. [["Name","Total"],["Widget", 100]].
    Returns:
        ToolResult describing what changed.
    """
    get_engine(workbook_id).set_range_values(sheet, range_ref, values)
    return ToolResult(ok=True, summary=f"Wrote {len(values)} row(s) into {sheet}!{range_ref}")
