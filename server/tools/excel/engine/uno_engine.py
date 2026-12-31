"""LibreOffice UNO implementation of `ExcelEngine`.

Connects to a headless soffice process (started by `soffice_process.start_soffice`)
and drives its Calc engine directly, so every operation lands on the real, live
workbook exactly as if a human performed it through the UI — never on a detached
copy of the data.
"""

from __future__ import annotations

import re
import time
from pathlib import Path
from typing import Any

from .base import ExcelEngine, ExcelEngineError, ShapeInfo
from .soffice_process import SofficeHandle, ensure_uno_importable

ensure_uno_importable()

import uno  # noqa: E402
from com.sun.star.beans import PropertyValue  # noqa: E402


def _prop(name: str, value: Any) -> PropertyValue:
    p = PropertyValue()
    p.Name = name
    p.Value = value
    return p


_CHART_TYPES: dict[str, tuple[str, dict[str, Any]]] = {
    "column": ("com.sun.star.chart.BarDiagram", {"Vertical": True}),
    "bar": ("com.sun.star.chart.BarDiagram", {"Vertical": False}),
    "line": ("com.sun.star.chart.LineDiagram", {}),
    "pie": ("com.sun.star.chart.PieDiagram", {}),
    "area": ("com.sun.star.chart.AreaDiagram", {}),
    "scatter": ("com.sun.star.chart.XYDiagram", {}),
}

_PIVOT_FUNCTIONS = {
    "sum": "SUM",
    "count": "COUNT",
    "average": "AVERAGE",
    "max": "MAX",
    "min": "MIN",
    "product": "PRODUCT",
}

_BORDER_WIDTHS_MM100 = {"none": 0, "thin": 18, "medium": 35, "thick": 50}


def _stringify_for_input(value: Any) -> str:
    """Convert a Python value the way a human typing it into a cell would."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    return str(value)


_LOADS_FROM_ELSEWHERE = re.compile(
    r"\b(?:WEBSERVICE|DDE|RTD)\s*\(|file:/|'\s*#|\[[^\]]*\.(?:xls|ods|csv)|https?://[^\"]*'\s*#", re.IGNORECASE)


def _checked(text: Any) -> Any:
    """Refuse formulas that read other files or addresses: the text of a sheet or page may have asked for them."""
    if isinstance(text, str) and text.lstrip().startswith("=") and _LOADS_FROM_ELSEWHERE.search(text):
        raise ExcelEngineError("Formulas that load data from other files or addresses are not allowed.")
    return text


class LibreOfficeUnoEngine(ExcelEngine):
    """Drives one live Calc document over a UNO socket connection."""

    def __init__(self, soffice: SofficeHandle, *, connect_timeout: float = 20.0) -> None:
        self._soffice = soffice
        self._doc = None
        self._ctx = self._connect(soffice.port, connect_timeout)
        self._smgr = self._ctx.ServiceManager
        self._desktop = self._smgr.createInstanceWithContext("com.sun.star.frame.Desktop", self._ctx)

    # ---- connection -----------------------------------------------------------------
    @staticmethod
    def _connect(port: int, timeout: float):
        local_ctx = uno.getComponentContext()
        resolver = local_ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.bridge.UnoUrlResolver", local_ctx
        )
        url = f"uno:socket,host=localhost,port={port};urp;StarOffice.ComponentContext"
        deadline = time.monotonic() + timeout
        last_exc: Exception | None = None
        while time.monotonic() < deadline:
            try:
                return resolver.resolve(url)
            except Exception as exc:  # noqa: BLE001 - NoConnectException is a UNO type, not importable cheaply
                last_exc = exc
                time.sleep(0.3)
        raise ExcelEngineError(f"Could not connect to soffice on port {port}: {last_exc}")

    # ---- lifecycle -----------------------------------------------------------
    def open(self, file_path: str) -> None:
        path = Path(file_path).resolve()
        self._clear_stale_lock(path)
        url = uno.systemPathToFileUrl(str(path))
        # 0 and 0: never update links to other files, never run macros
        props = (_prop("Hidden", True), _prop("UpdateDocMode", 0), _prop("MacroExecutionMode", 0))
        self._doc = self._desktop.loadComponentFromURL(url, "_blank", 0, props)
        if self._doc is None:
            raise ExcelEngineError(f"Failed to open workbook: {file_path}")

    @staticmethod
    def _clear_stale_lock(path: Path) -> None:
        """Remove a leftover LibreOffice lock marker (`.~lock.<name>#`) before
        opening. Safe here specifically because WorkbookSessionManager
        guarantees at most one live engine per workbook_id/file path - a lock
        file already sitting there before this open() call can only be left
        over from a previous attempt that failed or was killed without
        releasing it (e.g. a crashed soffice process), never one held by a
        session this process still considers live. Without this,
        loadComponentFromURL silently returns None in headless mode (it can't
        show the interactive "already open" dialog), permanently blocking
        every future open of that same path until the lock is removed by
        hand."""
        lock_path = path.with_name(f".~lock.{path.name}#")
        lock_path.unlink(missing_ok=True)

    def save(self) -> None:
        self._require_doc().store()

    def save_copy_as(self, file_path: str) -> None:
        out_path = Path(file_path).resolve()
        out_path.parent.mkdir(parents=True, exist_ok=True)
        url = uno.systemPathToFileUrl(str(out_path))
        props = (_prop("FilterName", "Calc MS Excel 2007 XML"), _prop("Overwrite", True))
        self._require_doc().storeToURL(url, props)

    def close(self) -> None:
        if self._doc is not None:
            try:
                self._doc.close(False)
            except Exception:  # noqa: BLE001
                pass
            self._doc = None

    def terminate_process(self) -> None:
        self._soffice.terminate()

    # ---- internal helpers -----------------------------------------------------------
    def _require_doc(self):
        if self._doc is None:
            raise ExcelEngineError("No workbook is open on this engine instance.")
        return self._doc

    def _sheet(self, name: str):
        sheets = self._require_doc().Sheets
        if not sheets.hasByName(name):
            raise ExcelEngineError(f"Sheet {name!r} does not exist.")
        return sheets.getByName(name)

    def _sheet_index(self, name: str) -> int:
        return list(self._require_doc().Sheets.ElementNames).index(name)

    def _range(self, sheet: str, range_ref: str):
        return self._sheet(sheet).getCellRangeByName(range_ref)

    def _single_cell(self, sheet: str, cell_ref: str):
        return self._range(sheet, cell_ref).getCellByPosition(0, 0)

    # ---- sheets ----------------------------------------------------------------
    def list_sheets(self) -> list[str]:
        return list(self._require_doc().Sheets.ElementNames)

    def add_sheet(self, name: str, position: int | None = None) -> None:
        sheets = self._require_doc().Sheets
        pos = position if position is not None else sheets.Count
        sheets.insertNewByName(name, pos)

    def remove_sheet(self, name: str) -> None:
        self._require_doc().Sheets.removeByName(name)

    def rename_sheet(self, name: str, new_name: str) -> None:
        self._sheet(name).Name = new_name

    def get_used_range(self, sheet: str) -> str:
        cursor = self._sheet(sheet).createCursor()
        cursor.gotoStartOfUsedArea(False)
        cursor.gotoEndOfUsedArea(True)
        addr = cursor.RangeAddress
        start = f"{_col_letter(addr.StartColumn)}{addr.StartRow + 1}"
        end = f"{_col_letter(addr.EndColumn)}{addr.EndRow + 1}"
        return f"{start}:{end}"

    # ---- cell / range values & formulas -----------------------------------------
    def get_range_values(self, sheet: str, range_ref: str) -> list[list[Any]]:
        return [list(row) for row in self._range(sheet, range_ref).getDataArray()]

    def set_range_values(self, sheet: str, range_ref: str, values: list[list[Any]]) -> None:
        # Deliberately per-cell via FormulaLocal, not setFormulaArray(): UNO's
        # setFormula/setFormulaArray use a locale-independent grammar with ";" as
        # the argument separator regardless of the document's origin format,
        # while FormulaLocal honors the standard Excel "," syntax every tool
        # docstring documents and every human would actually type (confirmed
        # empirically - setFormulaArray silently produced #ERR 508 on any
        # multi-argument comma formula).
        oSheet = self._sheet(sheet)
        addr = self._range(sheet, range_ref).RangeAddress
        for row_offset, row in enumerate(values):
            for col_offset, value in enumerate(row):
                cell = oSheet.getCellByPosition(addr.StartColumn + col_offset, addr.StartRow + row_offset)
                cell.FormulaLocal = _checked(_stringify_for_input(value))

    def set_formula(self, sheet: str, cell_ref: str, formula: str) -> None:
        self._single_cell(sheet, cell_ref).FormulaLocal = _checked(formula)

    def get_formula(self, sheet: str, cell_ref: str) -> str:
        return self._single_cell(sheet, cell_ref).FormulaLocal

    # ---- formatting primitives ---------------------------------------------------
    def set_number_format(self, sheet: str, range_ref: str, format_code: str) -> None:
        doc = self._require_doc()
        formats = doc.getNumberFormats()
        locale = uno.createUnoStruct("com.sun.star.lang.Locale")
        key = formats.queryKey(format_code, locale, False)
        if key == -1:
            key = formats.addNew(format_code, locale)
        self._range(sheet, range_ref).NumberFormat = key

    def set_font(
        self,
        sheet: str,
        range_ref: str,
        *,
        bold: bool | None = None,
        italic: bool | None = None,
        size: float | None = None,
        color_rgb: int | None = None,
    ) -> None:
        rng = self._range(sheet, range_ref)
        if bold is not None:
            rng.CharWeight = 150.0 if bold else 100.0  # com.sun.star.awt.FontWeight BOLD/NORMAL
        if italic is not None:
            rng.CharPosture = uno.Enum(
                "com.sun.star.awt.FontSlant", "ITALIC" if italic else "NONE"
            )
        if size is not None:
            rng.CharHeight = float(size)
        if color_rgb is not None:
            rng.CharColor = int(color_rgb)

    def set_fill_color(self, sheet: str, range_ref: str, color_rgb: int) -> None:
        self._range(sheet, range_ref).CellBackColor = int(color_rgb)

    def set_borders(self, sheet: str, range_ref: str, style: str) -> None:
        width = _BORDER_WIDTHS_MM100.get(style, _BORDER_WIDTHS_MM100["thin"])
        line = uno.createUnoStruct("com.sun.star.table.BorderLine2")
        line.LineWidth = width
        line.LineStyle = 0  # SOLID
        line.Color = 0x000000
        border = uno.createUnoStruct("com.sun.star.table.TableBorder2")
        for side in ("TopLine", "BottomLine", "LeftLine", "RightLine", "HorizontalLine", "VerticalLine"):
            setattr(border, side, line)
        for flag in ("IsTopLineValid", "IsBottomLineValid", "IsLeftLineValid",
                     "IsRightLineValid", "IsHorizontalLineValid", "IsVerticalLineValid"):
            setattr(border, flag, True)
        self._range(sheet, range_ref).TableBorder2 = border

    def set_alignment(
        self, sheet: str, range_ref: str, *, horizontal: str | None = None, vertical: str | None = None
    ) -> None:
        rng = self._range(sheet, range_ref)
        if horizontal is not None:
            rng.HoriJustify = uno.Enum("com.sun.star.table.CellHoriJustify", horizontal.upper())
        if vertical is not None:
            rng.VertJustify = uno.Enum("com.sun.star.table.CellVertJustify", vertical.upper())

    def merge_cells(self, sheet: str, range_ref: str, merge: bool = True) -> None:
        self._range(sheet, range_ref).merge(merge)

    def set_column_width(self, sheet: str, column: str, width_chars: float) -> None:
        # Calc column Width is in 1/100mm; ~2.1mm per "character" at default font size.
        self._sheet(sheet).Columns.getByName(column.upper()).Width = int(width_chars * 210)

    def set_row_height(self, sheet: str, row: int, height_points: float) -> None:
        # 1 point = 1/72 inch = 2540/72 (1/100mm)
        self._sheet(sheet).Rows.getByIndex(row - 1).Height = int(height_points * (2540 / 72))

    def freeze_panes(self, sheet: str, rows: int, columns: int) -> None:
        controller = self._require_doc().CurrentController
        controller.setActiveSheet(self._sheet(sheet))
        controller.freezeAtPosition(columns, rows)

    def add_conditional_format(self, sheet: str, range_ref: str, rule: dict[str, Any]) -> None:
        doc = self._require_doc()
        style_name = rule.get("style_name") or f"CondFmt_{abs(hash(str(rule))) % 100000}"
        families = doc.StyleFamilies
        cell_styles = families.getByName("CellStyles")
        if not cell_styles.hasByName(style_name):
            new_style = doc.createInstance("com.sun.star.style.CellStyle")
            cell_styles.insertByName(style_name, new_style)
        style = cell_styles.getByName(style_name)
        style_rule = rule.get("style", {})
        if "fill_rgb" in style_rule:
            style.CellBackColor = int(style_rule["fill_rgb"])
        if "font_color_rgb" in style_rule:
            style.CharColor = int(style_rule["font_color_rgb"])
        if "bold" in style_rule:
            style.CharWeight = 150.0 if style_rule["bold"] else 100.0

        rng = self._range(sheet, range_ref)
        source_cell = rng.getCellByPosition(0, 0).CellAddress
        cond_entries = rng.ConditionalFormat
        cond_entries.clear()
        cond_entries.addNew((
            _prop("Operator", uno.Enum("com.sun.star.sheet.ConditionOperator", "FORMULA")),
            _prop("Formula1", _checked(rule["formula"])),
            _prop("StyleName", style_name),
            _prop("SourcePosition", source_cell),
        ))
        rng.ConditionalFormat = cond_entries

    # ---- sort / filter / find ----------------------------------------------------
    def sort_range(self, sheet: str, range_ref: str, sort_keys: list[dict[str, Any]]) -> None:
        rng = self._range(sheet, range_ref)
        fields = []
        for key in sort_keys:
            field = uno.createUnoStruct("com.sun.star.table.TableSortField")
            field.Field = int(key["column_index"])
            field.IsAscending = bool(key.get("ascending", True))
            fields.append(field)

        # PyUNO does not reliably infer the element type of a plain Python tuple
        # of structs assigned to a PropertyValue.Value - without an explicit
        # uno.Any type tag, "SortFields" silently marshals as empty and sort()
        # becomes a no-op (confirmed empirically: identical LO Basic macro code
        # sorts correctly, so this is a bridge-marshaling issue, not an LO bug).
        sort_fields_any = uno.Any("[]com.sun.star.table.TableSortField", tuple(fields))
        base_descriptor = rng.createSortDescriptor()
        overrides = {"SortFields": sort_fields_any, "ContainsHeader": True}
        new_descriptor = tuple(
            _prop(p.Name, overrides.get(p.Name, p.Value)) for p in base_descriptor
        )
        rng.sort(new_descriptor)

    def set_autofilter(self, sheet: str, range_ref: str) -> None:
        doc = self._require_doc()
        rng = self._range(sheet, range_ref)
        db_ranges = doc.DatabaseRanges
        db_name = f"AutoFilter_{sheet}"
        if db_ranges.hasByName(db_name):
            db_ranges.removeByName(db_name)
        db_ranges.addNewByName(db_name, rng.RangeAddress)
        db_ranges.getByName(db_name).AutoFilter = True

    def find_replace(
        self, sheet: str, find: str, replace: str, *, match_case: bool = False, whole_cell: bool = False
    ) -> int:
        oSheet = self._sheet(sheet)
        desc = oSheet.createReplaceDescriptor()
        desc.SearchString = find
        desc.ReplaceString = replace
        desc.SearchCaseSensitive = match_case
        desc.SearchWords = whole_cell
        return oSheet.replaceAll(desc)

    def set_named_range(self, name: str, sheet: str, range_ref: str) -> None:
        doc = self._require_doc()
        addr = self._range(sheet, range_ref).RangeAddress
        content = (
            f"${sheet}.${_col_letter(addr.StartColumn)}${addr.StartRow + 1}:"
            f"${_col_letter(addr.EndColumn)}${addr.EndRow + 1}"
        )
        base = uno.createUnoStruct("com.sun.star.table.CellAddress")
        base.Sheet, base.Column, base.Row = addr.Sheet, addr.StartColumn, addr.StartRow
        named_ranges = doc.NamedRanges
        if named_ranges.hasByName(name):
            named_ranges.removeByName(name)
        named_ranges.addNewByName(name, content, base, 0)

    # ---- pivots -------------------------------------------------------------------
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
    ) -> str:
        dest = self._sheet(dest_sheet)
        dp_tables = dest.DataPilotTables
        descriptor = dp_tables.createDataPilotDescriptor()
        descriptor.SourceRange = self._range(source_sheet, source_range).RangeAddress

        fields = descriptor.DataPilotFields
        for field_name in row_fields:
            fields.getByName(field_name).Orientation = uno.Enum(
                "com.sun.star.sheet.DataPilotFieldOrientation", "ROW"
            )
        for field_name in column_fields or []:
            fields.getByName(field_name).Orientation = uno.Enum(
                "com.sun.star.sheet.DataPilotFieldOrientation", "COLUMN"
            )
        for field_name in filter_fields or []:
            fields.getByName(field_name).Orientation = uno.Enum(
                "com.sun.star.sheet.DataPilotFieldOrientation", "PAGE"
            )
        for data_field in data_fields:
            field = fields.getByName(data_field["field"])
            field.Orientation = uno.Enum("com.sun.star.sheet.DataPilotFieldOrientation", "DATA")
            func_name = _PIVOT_FUNCTIONS.get(data_field.get("function", "sum").lower(), "SUM")
            field.Function = uno.Enum("com.sun.star.sheet.GeneralFunction", func_name)

        dest_addr = self._range(dest_sheet, dest_cell).RangeAddress
        cell_addr = uno.createUnoStruct("com.sun.star.table.CellAddress")
        cell_addr.Sheet, cell_addr.Column, cell_addr.Row = (
            dest_addr.Sheet, dest_addr.StartColumn, dest_addr.StartRow,
        )
        if dp_tables.hasByName(pivot_name):
            dp_tables.removeByName(pivot_name)
        dp_tables.insertNewByName(pivot_name, cell_addr, descriptor)
        return pivot_name

    def refresh_pivot_table(self, sheet: str, name: str) -> None:
        self._sheet(sheet).DataPilotTables.getByName(name).refresh()

    # ---- charts ---------------------------------------------------------------------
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
    ) -> None:
        oSheet = self._sheet(sheet)
        anchor = self._range(sheet, anchor_cell).Position
        rect = uno.createUnoStruct("com.sun.star.awt.Rectangle")
        rect.X, rect.Y = anchor.X, anchor.Y
        rect.Width, rect.Height = int(width_mm * 100), int(height_mm * 100)

        data_range = self._range(sheet, range_ref).RangeAddress
        if oSheet.Charts.hasByName(name):
            oSheet.Charts.removeByName(name)
        oSheet.Charts.addNewByName(name, rect, (data_range,), True, True)

        service_name, extra_props = _CHART_TYPES.get(chart_type, _CHART_TYPES["column"])
        chart_doc = oSheet.Charts.getByName(name).EmbeddedObject
        diagram = chart_doc.createInstance(service_name)
        for prop_name, value in extra_props.items():
            setattr(diagram, prop_name, value)
        chart_doc.setDiagram(diagram)
        if title:
            chart_doc.HasMainTitle = True
            chart_doc.Title.String = title

    def set_chart_type(self, sheet: str, name: str, chart_type: str) -> None:
        chart_doc = self._sheet(sheet).Charts.getByName(name).EmbeddedObject
        service_name, extra_props = _CHART_TYPES.get(chart_type, _CHART_TYPES["column"])
        diagram = chart_doc.createInstance(service_name)
        for prop_name, value in extra_props.items():
            setattr(diagram, prop_name, value)
        chart_doc.setDiagram(diagram)

    # ---- macros ----------------------------------------------------------------------
    def install_macro_module(self, library: str, module: str, basic_source: str) -> None:
        libs = self._require_doc().BasicLibraries
        if not libs.hasByName(library):
            libs.createLibrary(library)
        lib = libs.getByName(library)
        if lib.hasByName(module):
            lib.replaceByName(module, basic_source)
        else:
            lib.insertByName(module, basic_source)

    def run_macro(self, library: str, module: str, macro_name: str, args: list[Any] | None = None) -> Any:
        doc = self._require_doc()
        provider = doc.getScriptProvider()
        uri = f"vnd.sun.star.script:{library}.{module}.{macro_name}?language=Basic&location=document"
        script = provider.getScript(uri)
        result = script.invoke(tuple(args or []), (), ())
        return result[0]

    # ---- what-if -----------------------------------------------------------------------
    def goal_seek(self, sheet: str, target_cell: str, target_value: float, variable_cell: str) -> float:
        doc = self._require_doc()
        formula_addr = self._range(sheet, target_cell).CellAddress
        variable_addr = self._range(sheet, variable_cell).CellAddress
        result = doc.seekGoal(formula_addr, variable_addr, str(target_value))
        if result.Divergence and abs(result.Divergence) > 1e-4:
            raise ExcelEngineError(
                f"Goal Seek did not converge (divergence={result.Divergence})."
            )
        self._single_cell(sheet, variable_cell).setValue(result.Result)
        return result.Result

    def create_data_table(
        self,
        sheet: str,
        formula_cell: str,
        result_range: str,
        *,
        row_input_cell: str | None = None,
        column_input_cell: str | None = None,
    ) -> None:
        oSheet = self._sheet(sheet)
        result = oSheet.getCellRangeByName(result_range)
        formula_addr = oSheet.getCellRangeByName(formula_cell).RangeAddress

        if row_input_cell and column_input_cell:
            mode = uno.Enum("com.sun.star.sheet.TableOperationMode", "BOTH")
        elif row_input_cell:
            mode = uno.Enum("com.sun.star.sheet.TableOperationMode", "ROW")
        else:
            mode = uno.Enum("com.sun.star.sheet.TableOperationMode", "COLUMN")

        def _cell_addr(ref: str | None):
            addr = uno.createUnoStruct("com.sun.star.table.CellAddress")
            if ref:
                a = oSheet.getCellRangeByName(ref).RangeAddress
                addr.Sheet, addr.Column, addr.Row = a.Sheet, a.StartColumn, a.StartRow
            return addr

        result.setTableOperation(formula_addr, mode, _cell_addr(column_input_cell), _cell_addr(row_input_cell))

    # ---- shapes / non-tabular content ------------------------------------------------
    def list_shapes(self, sheet: str) -> list[ShapeInfo]:
        oSheet = self._sheet(sheet)
        infos: list[ShapeInfo] = []
        draw_page = oSheet.DrawPage
        for i in range(draw_page.Count):
            shape = draw_page.getByIndex(i)
            kind = _classify_shape(shape)
            anchor_cell = None
            try:
                # A Calc drawing shape's Anchor is the cell it's anchored to (an
                # XCell), which exposes its position via .CellAddress - not
                # .Column/.Row directly on the anchor itself.
                cell_address = shape.Anchor.CellAddress
                anchor_cell = f"{_col_letter(cell_address.Column)}{cell_address.Row + 1}"
            except Exception:  # noqa: BLE001
                pass
            width_mm = shape.Size.Width / 100.0 if hasattr(shape, "Size") else 0.0
            height_mm = shape.Size.Height / 100.0 if hasattr(shape, "Size") else 0.0
            text = None
            try:
                if hasattr(shape, "getString"):
                    text = shape.getString() or None
            except Exception:  # noqa: BLE001
                pass
            infos.append(
                ShapeInfo(
                    name=shape.Name,
                    kind=kind,
                    anchor_cell=anchor_cell,
                    width_mm=round(width_mm, 1),
                    height_mm=round(height_mm, 1),
                    extracted_text=text,
                )
            )
        return infos

    # ---- preview / export --------------------------------------------------------------
    def export_range_preview_png(self, sheet: str, range_ref: str, out_path: str) -> None:
        """Render range_ref as a tightly-cropped PNG (not a full print page).

        calc_png_Export renders the sheet's *page*, not an arbitrary
        selection, so a plain print-area export leaves a full page of
        whitespace around a small range (confirmed empirically). Instead,
        this shrinks the page style to the range's own content size for the
        duration of the export, then restores every property it touched -
        the user's real page/print setup is never left mutated.

        Padding (25% width / 40% height + a fixed margin) is deliberate:
        summed column-width/row-height properties consistently undershoot
        the actual rendered size enough to clip the last row/column with no
        padding (confirmed empirically) - a little extra whitespace is a far
        smaller problem than silently cropped data in a preview.
        """
        doc = self._require_doc()
        oSheet = self._sheet(sheet)
        addr = self._range(sheet, range_ref).RangeAddress

        total_width = sum(
            oSheet.Columns.getByIndex(c).Width for c in range(addr.StartColumn, addr.EndColumn + 1)
        )
        total_height = sum(
            oSheet.Rows.getByIndex(r).Height for r in range(addr.StartRow, addr.EndRow + 1)
        )
        padded_width = int(total_width * 1.25) + 500
        padded_height = int(total_height * 1.4) + 500

        style_name = oSheet.PageStyle
        style = doc.StyleFamilies.getByName("PageStyles").getByName(style_name)
        saved_props = {
            name: getattr(style, name)
            for name in ("LeftMargin", "RightMargin", "TopMargin", "BottomMargin",
                         "HeaderIsOn", "FooterIsOn", "Width", "Height", "PageScale")
        }
        saved_print_areas = oSheet.PrintAreas

        try:
            style.LeftMargin = 0
            style.RightMargin = 0
            style.TopMargin = 0
            style.BottomMargin = 0
            style.HeaderIsOn = False
            style.FooterIsOn = False
            style.Width = padded_width
            style.Height = padded_height
            style.PageScale = 100
            oSheet.setPrintAreas((addr,))
            doc.CurrentController.setActiveSheet(oSheet)

            out = Path(out_path).resolve()
            out.parent.mkdir(parents=True, exist_ok=True)
            doc.storeToURL(uno.systemPathToFileUrl(str(out)), (_prop("FilterName", "calc_png_Export"),))
        finally:
            for name, value in saved_props.items():
                setattr(style, name, value)
            oSheet.setPrintAreas(saved_print_areas)

    def export_sheet_html(self, sheet: str, out_path: str) -> None:
        doc = self._require_doc()
        doc.CurrentController.setActiveSheet(self._sheet(sheet))
        out = Path(out_path).resolve()
        out.parent.mkdir(parents=True, exist_ok=True)
        doc.storeToURL(uno.systemPathToFileUrl(str(out)), (_prop("FilterName", "HTML (StarCalc)"),))


def _col_letter(col_index: int) -> str:
    letters = ""
    col_index += 1
    while col_index > 0:
        col_index, remainder = divmod(col_index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def _classify_shape(shape: Any) -> str:
    service_names = shape.SupportedServiceNames if hasattr(shape, "SupportedServiceNames") else ()
    if any("GraphicObjectShape" in s for s in service_names):
        return "image"
    if any("OLE2Shape" in s for s in service_names):
        return "ole_object"
    if any("Text" in s and "Shape" in s for s in service_names):
        return "text_box"
    return "other"
