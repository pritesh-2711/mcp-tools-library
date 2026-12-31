"""Engine-agnostic interface for live Excel/Calc manipulation.

Any concrete engine (LibreOffice UNO today; COM/xlwings or Microsoft Graph later)
implements this interface so the tool layer in `server.tools.excel.*` never depends
on a specific automation backend. Every method acts on the *currently open* workbook
for a given engine instance — workbook identity/lifecycle is owned by
`server.tools.excel.engine.session_manager.WorkbookSessionManager`, not by the engine
itself.
"""

from __future__ import annotations

from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from typing import Any, Literal


@dataclass
class ToolResult:
    """Structured result every engine operation returns, used for the tool audit trail."""

    ok: bool
    summary: str
    details: dict[str, Any] = field(default_factory=dict)


@dataclass
class ShapeInfo:
    """One non-tabular drawing object found on a sheet (image, chart, textbox, ...)."""

    name: str
    kind: Literal["image", "chart", "text_box", "ole_object", "other"]
    anchor_cell: str | None
    width_mm: float
    height_mm: float
    extracted_text: str | None = None


class ExcelEngineError(RuntimeError):
    """Raised when a live-engine operation fails."""


class ExcelEngine(ABC):
    """Contract for operating live on a single open workbook."""

    # ---- lifecycle -----------------------------------------------------------
    @abstractmethod
    def open(self, file_path: str) -> None: ...

    @abstractmethod
    def save(self) -> None: ...

    @abstractmethod
    def save_copy_as(self, file_path: str) -> None: ...

    @abstractmethod
    def close(self) -> None: ...

    # ---- sheets ----------------------------------------------------------------
    @abstractmethod
    def list_sheets(self) -> list[str]: ...

    @abstractmethod
    def add_sheet(self, name: str, position: int | None = None) -> None: ...

    @abstractmethod
    def remove_sheet(self, name: str) -> None: ...

    @abstractmethod
    def rename_sheet(self, name: str, new_name: str) -> None: ...

    @abstractmethod
    def get_used_range(self, sheet: str) -> str:
        """A1-style range covering every non-empty cell on the sheet (e.g. "A1:D50"),
        or "A1:A1" for an empty sheet. Used by the profiling pipeline to know what
        to read without the caller having to guess the sheet's extent."""
        ...

    # ---- cell / range values & formulas -----------------------------------------
    @abstractmethod
    def get_range_values(self, sheet: str, range_ref: str) -> list[list[Any]]: ...

    @abstractmethod
    def set_range_values(self, sheet: str, range_ref: str, values: list[list[Any]]) -> None: ...

    @abstractmethod
    def set_formula(self, sheet: str, cell_ref: str, formula: str) -> None: ...

    @abstractmethod
    def get_formula(self, sheet: str, cell_ref: str) -> str: ...

    # ---- formatting primitives ---------------------------------------------------
    @abstractmethod
    def set_number_format(self, sheet: str, range_ref: str, format_code: str) -> None: ...

    @abstractmethod
    def set_font(
        self,
        sheet: str,
        range_ref: str,
        *,
        bold: bool | None = None,
        italic: bool | None = None,
        size: float | None = None,
        color_rgb: int | None = None,
    ) -> None: ...

    @abstractmethod
    def set_fill_color(self, sheet: str, range_ref: str, color_rgb: int) -> None: ...

    @abstractmethod
    def set_borders(self, sheet: str, range_ref: str, style: str) -> None: ...

    @abstractmethod
    def set_alignment(
        self,
        sheet: str,
        range_ref: str,
        *,
        horizontal: str | None = None,
        vertical: str | None = None,
    ) -> None: ...

    @abstractmethod
    def merge_cells(self, sheet: str, range_ref: str, merge: bool = True) -> None: ...

    @abstractmethod
    def set_column_width(self, sheet: str, column: str, width_chars: float) -> None: ...

    @abstractmethod
    def set_row_height(self, sheet: str, row: int, height_points: float) -> None: ...

    @abstractmethod
    def freeze_panes(self, sheet: str, rows: int, columns: int) -> None: ...

    @abstractmethod
    def add_conditional_format(self, sheet: str, range_ref: str, rule: dict[str, Any]) -> None: ...

    # ---- sort / filter / find ----------------------------------------------------
    @abstractmethod
    def sort_range(self, sheet: str, range_ref: str, sort_keys: list[dict[str, Any]]) -> None: ...

    @abstractmethod
    def set_autofilter(self, sheet: str, range_ref: str) -> None: ...

    @abstractmethod
    def find_replace(
        self,
        sheet: str,
        find: str,
        replace: str,
        *,
        match_case: bool = False,
        whole_cell: bool = False,
    ) -> int: ...

    @abstractmethod
    def set_named_range(self, name: str, sheet: str, range_ref: str) -> None: ...

    # ---- pivots -------------------------------------------------------------------
    @abstractmethod
    def create_pivot_table(
        self,
        source_sheet: str,
        source_range: str,
        dest_sheet: str,
        dest_cell: str,
        *,
        row_fields: list[str],
        column_fields: list[str] | None = None,
        data_fields: list[dict[str, str]],
        filter_fields: list[str] | None = None,
        pivot_name: str = "PivotTable1",
    ) -> str: ...

    @abstractmethod
    def refresh_pivot_table(self, sheet: str, name: str) -> None: ...

    # ---- charts ---------------------------------------------------------------------
    @abstractmethod
    def create_chart(
        self,
        sheet: str,
        name: str,
        range_ref: str,
        chart_type: str,
        *,
        anchor_cell: str,
        width_mm: float = 120,
        height_mm: float = 80,
        title: str | None = None,
    ) -> None: ...

    @abstractmethod
    def set_chart_type(self, sheet: str, name: str, chart_type: str) -> None: ...

    # ---- macros ----------------------------------------------------------------------
    @abstractmethod
    def install_macro_module(self, library: str, module: str, basic_source: str) -> None: ...

    @abstractmethod
    def run_macro(
        self, library: str, module: str, macro_name: str, args: list[Any] | None = None
    ) -> Any: ...

    # ---- what-if -----------------------------------------------------------------------
    @abstractmethod
    def goal_seek(
        self, sheet: str, target_cell: str, target_value: float, variable_cell: str
    ) -> float: ...

    @abstractmethod
    def create_data_table(
        self,
        sheet: str,
        formula_cell: str,
        result_range: str,
        *,
        row_input_cell: str | None = None,
        column_input_cell: str | None = None,
    ) -> None: ...

    # ---- shapes / non-tabular content ------------------------------------------------
    @abstractmethod
    def list_shapes(self, sheet: str) -> list[ShapeInfo]: ...

    # ---- preview / export --------------------------------------------------------------
    @abstractmethod
    def export_range_preview_png(self, sheet: str, range_ref: str, out_path: str) -> None: ...

    @abstractmethod
    def export_sheet_html(self, sheet: str, out_path: str) -> None: ...
