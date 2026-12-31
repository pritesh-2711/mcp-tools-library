"""Integration tests for the formatting + formulas tool groups, called the same
way the OpenAI tool-use loop would call them: through `tools.dispatch(name, args)`
with plain dict arguments, never by touching the engine directly. This is
plan.md's Phase 3 exit criterion validated piece by piece before the full
end-to-end scripted conversation (test_end_to_end_demo.py).
"""

from __future__ import annotations

import openpyxl

from server.tools.excel import dispatch


def test_apply_number_format_and_font_and_fill(open_fixture):
    workbook_id, engine, live_path = open_fixture("sales.xlsx")
    dispatch("apply_number_format", {
        "workbook_id": workbook_id, "sheet": "Sales", "range_ref": "D2:D7", "format_code": "$#,##0.00",
    })
    dispatch("set_font_style", {
        "workbook_id": workbook_id, "sheet": "Sales", "range_ref": "A1:D1", "bold": True,
    })
    dispatch("set_fill_color", {
        "workbook_id": workbook_id, "sheet": "Sales", "range_ref": "A1:D1", "color_rgb": "#D9E1F2",
    })
    engine.save()

    wb = openpyxl.load_workbook(live_path)
    ws = wb["Sales"]
    # LibreOffice round-trips "$" as the escaped literal "\$" in the saved xlsx -
    # an equivalent representation, not a functional difference.
    assert ws["D2"].number_format in ("$#,##0.00", r"\$#,##0.00")
    assert ws["A1"].font.bold is True
    assert ws["A1"].fill.fgColor.rgb in ("00D9E1F2", "FFD9E1F2")


def test_highlight_cells_by_formula_writes_conditional_format(open_fixture):
    workbook_id, engine, live_path = open_fixture("sales.xlsx")
    dispatch("highlight_cells_by_formula", {
        "workbook_id": workbook_id,
        "sheet": "Sales",
        "range_ref": "B2:B7",
        "formula": "=COUNTIF($B$2:$B$7,B2)>1",
        "fill_rgb": "FFC7CE",
    })
    engine.save()
    wb = openpyxl.load_workbook(live_path)
    assert len(wb["Sales"].conditional_formatting._cf_rules) > 0


def test_set_cell_formula_and_read_back(open_fixture):
    workbook_id, engine, _ = open_fixture("sales.xlsx")
    dispatch("set_cell_formula", {
        "workbook_id": workbook_id, "sheet": "Sales", "cell_ref": "F1", "formula": "=SUM(D2:D7)",
    })
    result = dispatch("read_cell_formula", {"workbook_id": workbook_id, "sheet": "Sales", "cell_ref": "F1"})
    assert result.details["formula"] == "=SUM(D2:D7)"
    assert engine.get_range_values("Sales", "F1")[0][0] == 765.0


def test_define_named_range_and_use_in_formula(open_fixture):
    workbook_id, engine, _ = open_fixture("sales.xlsx")
    dispatch("define_named_range", {
        "workbook_id": workbook_id, "name": "Units", "sheet": "Sales", "range_ref": "C2:C7",
    })
    dispatch("set_cell_formula", {"workbook_id": workbook_id, "sheet": "Sales", "cell_ref": "F1", "formula": "=SUM(Units)"})
    assert engine.get_range_values("Sales", "F1")[0][0] == 58.0


def test_sort_range_tool(open_fixture):
    workbook_id, engine, _ = open_fixture("sales.xlsx")
    dispatch("sort_range", {
        "workbook_id": workbook_id, "sheet": "Sales", "range_ref": "A1:D7",
        "sort_keys": [{"column_index": 2, "ascending": True}],
    })
    units = [row[0] for row in engine.get_range_values("Sales", "C2:C7")]
    assert units == sorted(units)


def test_enable_autofilter_tool(open_fixture):
    workbook_id, _, _ = open_fixture("sales.xlsx")
    result = dispatch("enable_autofilter", {"workbook_id": workbook_id, "sheet": "Sales", "range_ref": "A1:D7"})
    assert result.ok


def test_find_and_replace_tool(open_fixture):
    workbook_id, engine, _ = open_fixture("sales.xlsx")
    result = dispatch("find_and_replace", {
        "workbook_id": workbook_id, "sheet": "Sales", "find": "North", "replace": "Northeast",
    })
    assert result.ok
    values = engine.get_range_values("Sales", "A2:A7")
    assert any(row[0] == "Northeast" for row in values)


def test_write_values_tool_supports_formulas_and_literals(open_fixture):
    workbook_id, engine, _ = open_fixture("sales.xlsx")
    dispatch("write_values", {
        "workbook_id": workbook_id, "sheet": "Sales", "range_ref": "F1:F2",
        "values": [["Total"], ["=SUM(D2:D7)"]],
    })
    assert engine.get_range_values("Sales", "F1:F2") == [["Total"], [765.0]]
