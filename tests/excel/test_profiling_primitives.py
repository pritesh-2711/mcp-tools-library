"""Integration tests for the read-only profiling primitives (server/tools/excel/
profiling.py) - the tools the backend's ExcelIngestionPipeline calls directly
(not through an agent) to build its Document -> Sheet -> Column schema.
"""

from __future__ import annotations

import base64

from server.tools.excel import dispatch


def test_excel_open_workbook_is_idempotent(open_fixture):
    workbook_id, _, live_path = open_fixture("sales.xlsx")
    result = dispatch("excel_open_workbook", {"workbook_id": workbook_id, "file_path": str(live_path)})
    assert result.ok
    assert result.details["sheets"] == ["Sales"]


def test_excel_list_sheets(open_fixture):
    workbook_id, _, _ = open_fixture("sales.xlsx")
    result = dispatch("excel_list_sheets", {"workbook_id": workbook_id})
    assert result.details["sheets"] == ["Sales"]


def test_excel_get_used_range(open_fixture):
    workbook_id, _, _ = open_fixture("sales.xlsx")
    result = dispatch("excel_get_used_range", {"workbook_id": workbook_id, "sheet": "Sales"})
    assert result.summary == "A1:D7"


def test_excel_get_range_values_matches_used_range(open_fixture):
    workbook_id, _, _ = open_fixture("sales.xlsx")
    used_range = dispatch("excel_get_used_range", {"workbook_id": workbook_id, "sheet": "Sales"}).summary
    result = dispatch(
        "excel_get_range_values", {"workbook_id": workbook_id, "sheet": "Sales", "range_ref": used_range}
    )
    values = result.details["values"]
    assert values[0] == ["Region", "Product", "Units", "Revenue"]
    assert len(values) == 7  # header + 6 data rows


def test_excel_list_shapes_on_irregular_sheet(open_fixture):
    workbook_id, _, _ = open_fixture("dashboard.xlsx")
    result = dispatch("excel_list_shapes", {"workbook_id": workbook_id, "sheet": "Dashboard"})
    shapes = result.details["shapes"]
    assert len(shapes) == 1
    assert shapes[0]["kind"] == "image"
    assert shapes[0]["anchor_cell"] == "A1"


def test_excel_list_shapes_on_tabular_sheet_is_empty(open_fixture):
    workbook_id, _, _ = open_fixture("sales.xlsx")
    result = dispatch("excel_list_shapes", {"workbook_id": workbook_id, "sheet": "Sales"})
    assert result.details["shapes"] == []


def test_excel_export_preview_returns_valid_png(open_fixture):
    workbook_id, _, _ = open_fixture("sales.xlsx")
    result = dispatch("excel_export_preview", {"workbook_id": workbook_id, "sheet": "Sales"})
    assert result.ok
    assert result.details["format"] == "png"
    png_bytes = base64.b64decode(result.details["image_base64"])
    assert png_bytes[:8] == b"\x89PNG\r\n\x1a\n"
    assert len(png_bytes) > 1000  # a blank/near-empty render would be suspiciously small


def test_excel_export_preview_does_not_mutate_page_style(open_fixture):
    workbook_id, engine, _ = open_fixture("sales.xlsx")
    doc = engine._require_doc()
    oSheet = engine._sheet("Sales")
    style = doc.StyleFamilies.getByName("PageStyles").getByName(oSheet.PageStyle)
    tracked = ("Width", "Height", "LeftMargin", "RightMargin", "TopMargin", "BottomMargin",
               "HeaderIsOn", "FooterIsOn", "PageScale")
    before = {name: getattr(style, name) for name in tracked}

    dispatch("excel_export_preview", {"workbook_id": workbook_id, "sheet": "Sales"})

    after = {name: getattr(style, name) for name in tracked}
    assert before == after
