"""Reviewed, parametrized LibreOffice Basic macro templates.

This is the concrete enforcement point for plan.md constraint #2: the agent may
only invoke one of these pre-reviewed templates by name with typed parameters,
passed as real Basic Sub parameters (never string-interpolated into source code).
It can never submit its own Basic/VBA source for execution — `run_macro_template`
in `tools/macros.py` has no "source code" parameter at all.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Callable

from ..colors import parse_color


@dataclass
class MacroTemplate:
    name: str
    description: str
    module: str
    macro_name: str
    basic_source: str
    params: dict[str, type]
    # Optional per-param conversion applied before type-checking, e.g. turning a
    # user/model-friendly hex color string into the real int the Basic Sub
    # parameter (declared `As Long`) needs.
    converters: dict[str, Callable[[Any], Any]] = field(default_factory=dict)

    def validate(self, kwargs: dict[str, Any]) -> list[Any]:
        """Validate kwargs against declared params, returning them as a positional
        argument list in declaration order (matching the Basic Sub signature)."""
        missing = [name for name in self.params if name not in kwargs]
        if missing:
            raise ValueError(f"Missing required parameter(s) for {self.name!r}: {missing}")
        extra = [name for name in kwargs if name not in self.params]
        if extra:
            raise ValueError(f"Unknown parameter(s) for {self.name!r}: {extra}")
        args = []
        for param_name, expected_type in self.params.items():
            value = kwargs[param_name]
            converter = self.converters.get(param_name)
            if converter is not None:
                value = converter(value)
            if not isinstance(value, expected_type):
                raise TypeError(
                    f"Parameter {param_name!r} for {self.name!r} must be "
                    f"{expected_type.__name__}, got {type(value).__name__}"
                )
            args.append(value)
        return args


_AUTOFIT_SOURCE = """
Sub AutofitAndHouseStyle(sheetName As String, headerFillRGB As Long)
    Dim oDoc As Object, oSheet As Object, oCursor As Object
    oDoc = ThisComponent
    oSheet = oDoc.Sheets.getByName(sheetName)
    oCursor = oSheet.createCursor()
    oCursor.gotoEndOfUsedArea(False)

    Dim oColumns As Object, i As Integer
    oColumns = oSheet.Columns
    For i = 0 To oCursor.RangeAddress.EndColumn
        oColumns.getByIndex(i).OptimalWidth = True
    Next i

    Dim oHeaderRow As Object
    oHeaderRow = oSheet.getCellRangeByPosition(0, 0, oCursor.RangeAddress.EndColumn, 0)
    oHeaderRow.CellBackColor = headerFillRGB
    oHeaderRow.CharWeight = 150
End Sub
"""

_EXPORT_CSV_SOURCE = """
Sub ExportEachSheetToCsv(outputDir As String)
    Dim oDoc As Object, oSheets As Object, oSheet As Object, oController As Object
    Dim i As Integer, sUrl As String
    Dim oArgs(1) As New com.sun.star.beans.PropertyValue
    oArgs(0).Name = "FilterName"
    oArgs(0).Value = "Text - txt - csv (StarCalc)"
    oArgs(1).Name = "Overwrite"
    oArgs(1).Value = True

    oDoc = ThisComponent
    oSheets = oDoc.Sheets
    oController = oDoc.CurrentController
    For i = 0 To oSheets.Count - 1
        oSheet = oSheets.getByIndex(i)
        oController.setActiveSheet(oSheet)
        sUrl = ConvertToURL(outputDir & "/" & oSheet.Name & ".csv")
        oDoc.storeToURL(sUrl, oArgs())
    Next i
End Sub
"""

TEMPLATES: dict[str, MacroTemplate] = {
    "autofit_and_house_style": MacroTemplate(
        name="autofit_and_house_style",
        description=(
            "Auto-fits every used column on a sheet and applies a bold, filled "
            "header row - the kind of repetitive formatting cleanup a human would "
            "record once as a macro and replay. Params: sheet_name (str), "
            "header_fill_rgb (hex color string, e.g. 'D9E1F2' or '#D9E1F2')."
        ),
        module="AutofitModule",
        macro_name="AutofitAndHouseStyle",
        basic_source=_AUTOFIT_SOURCE,
        params={"sheet_name": str, "header_fill_rgb": int},
        converters={"header_fill_rgb": parse_color},
    ),
    "export_each_sheet_to_csv": MacroTemplate(
        name="export_each_sheet_to_csv",
        description="Exports every sheet in the workbook to its own CSV file in a target directory.",
        module="ExportModule",
        macro_name="ExportEachSheetToCsv",
        basic_source=_EXPORT_CSV_SOURCE,
        params={"output_dir": str},
    ),
}


def get_template(name: str) -> MacroTemplate:
    if name not in TEMPLATES:
        raise KeyError(
            f"No reviewed macro template named {name!r}. Available: {sorted(TEMPLATES)}. "
            "This system never executes agent-authored macro code - only these "
            "pre-reviewed templates."
        )
    return TEMPLATES[name]
