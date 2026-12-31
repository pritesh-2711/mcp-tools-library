"""Read-only profiling + preview primitives.

These are not meant for the ExcelWorkerAgent's tool list - they're plain
functions the backend calls directly (ordinary Python/MCP tool invocations, not
an LLM deciding to call them): ExcelIngestionPipeline uses the profiling ones to
build the Document -> Sheet -> Column schema on upload, and the excel API
router uses excel_export_preview to serve the frontend's live cell-grid
preview. Kept in their own module, separate from formatting.py/formulas.py/etc.,
specifically so the agent-facing tool list can exclude them.
"""

from __future__ import annotations

import base64
import tempfile
from dataclasses import asdict
from pathlib import Path

from .contracts import excel_tool
from .engine.base import ToolResult
from .runtime import get_engine, get_session_manager


@excel_tool(group="profiling")
def excel_open_workbook(workbook_id: str, file_path: str) -> ToolResult:
    """
    Open (or reuse) a live session for a workbook file.

    Description: Opens the given workbook file in a live LibreOffice session
        keyed by workbook_id, or reuses the session if one is already open -
        idempotent, exactly like a human opening a file that's already open just
        switching to its window.
    Navigation Flow: File > Open
    Keyboard Shortcut: Ctrl+O
    Args:
        workbook_id: Session key to open this workbook under.
        file_path: Absolute path to the .xlsx/.xlsm file on disk.
    Returns:
        ToolResult listing the workbook's sheet names.
    """
    manager = get_session_manager()
    manager.open(workbook_id, file_path)
    sheets = manager.get_engine(workbook_id).list_sheets()
    return ToolResult(ok=True, summary=f"Opened workbook with sheets: {sheets}", details={"sheets": sheets})


@excel_tool(group="profiling")
def excel_list_sheets(workbook_id: str) -> ToolResult:
    """
    List every sheet name in the open workbook.

    Description: Returns the workbook's sheet tab names in order, exactly as the
        sheet tabs at the bottom of the window would show.
    Navigation Flow: Read the sheet tabs at the bottom of the window
    Keyboard Shortcut: Ctrl+Page Down / Ctrl+Page Up (cycle sheet tabs)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
    Returns:
        ToolResult listing sheet names.
    """
    sheets = get_engine(workbook_id).list_sheets()
    return ToolResult(ok=True, summary=", ".join(sheets), details={"sheets": sheets})


@excel_tool(group="profiling")
def excel_get_used_range(workbook_id: str, sheet: str) -> ToolResult:
    """
    Get the A1-style range covering every non-empty cell on a sheet.

    Description: Reports the sheet's used extent, exactly as Ctrl+End would jump
        to the last used cell (combined with the sheet's start cell).
    Navigation Flow: Ctrl+Home then Ctrl+End to see the used area's bounds
    Keyboard Shortcut: Ctrl+End
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to inspect.
    Returns:
        ToolResult whose summary is the A1-style range, e.g. "A1:D50".
    """
    used_range = get_engine(workbook_id).get_used_range(sheet)
    return ToolResult(ok=True, summary=used_range, details={"range": used_range})


@excel_tool(group="profiling")
def excel_get_range_values(workbook_id: str, sheet: str, range_ref: str) -> ToolResult:
    """
    Read the literal values in a cell range.

    Description: Returns the computed values (not formulas) for every cell in the
        range, exactly as reading the displayed grid contents would - used to
        build pandas-based column profiles, not for display/formatting decisions.
    Navigation Flow: Select the range and read the cell contents
    Keyboard Shortcut: Ctrl+C (copy the range to inspect its values)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to read from.
        range_ref: A1-style range, e.g. "A1:D50".
    Returns:
        ToolResult whose details["values"] is a row-major 2D list.
    """
    values = get_engine(workbook_id).get_range_values(sheet, range_ref)
    return ToolResult(
        ok=True, summary=f"Read {len(values)} row(s) from {sheet}!{range_ref}", details={"values": values}
    )


@excel_tool(group="profiling")
def excel_list_shapes(workbook_id: str, sheet: str) -> ToolResult:
    """
    List non-tabular drawing objects (images, charts, text boxes) on a sheet.

    Description: Enumerates embedded images/charts/text boxes/OLE objects and
        their anchor cells, used to detect and describe irregular/non-tabular
        sheets for the schema pipeline.
    Navigation Flow: Home > Editing > Find & Select > Selection Pane (lists objects)
    Keyboard Shortcut: Alt+F10 (opens the Selection Pane)
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to inspect.
    Returns:
        ToolResult whose details["shapes"] is a list of shape info dicts.
    """
    shapes = [asdict(s) for s in get_engine(workbook_id).list_shapes(sheet)]
    return ToolResult(ok=True, summary=f"Found {len(shapes)} shape(s) on {sheet}", details={"shapes": shapes})


@excel_tool(group="profiling")
def excel_export_preview(workbook_id: str, sheet: str) -> ToolResult:
    """
    Render a live preview image of a sheet's used range.

    Description: Exports the sheet's current used range (see
        excel_get_used_range) as a PNG image exactly as it renders in the
        Calc grid - this is what powers the frontend's live cell-grid preview
        panel; it is a rendering primitive, not an agent-facing action.
    Navigation Flow: View the sheet directly in the Excel/Calc window
    Keyboard Shortcut: N/A - rendering primitive, not a UI action
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        sheet: Sheet name to render.
    Returns:
        ToolResult with details["image_base64"] (PNG, base64-encoded) and
        details["format"] = "png".
    """
    engine = get_engine(workbook_id)
    used_range = engine.get_used_range(sheet)
    with tempfile.TemporaryDirectory() as tmp_dir:
        out_path = Path(tmp_dir) / "preview.png"
        engine.export_range_preview_png(sheet, used_range, str(out_path))
        image_bytes = out_path.read_bytes()
    image_b64 = base64.b64encode(image_bytes).decode("ascii")
    return ToolResult(
        ok=True,
        summary=f"Rendered preview of {sheet}!{used_range} ({len(image_bytes)} bytes)",
        details={"image_base64": image_b64, "format": "png"},
    )
