"""Integration tests for the pivots + charts tool groups against real LibreOffice."""

from __future__ import annotations

from server.tools.excel import dispatch


def test_create_pivot_table_and_read_result(open_fixture):
    workbook_id, engine, _ = open_fixture("sales.xlsx")
    result = dispatch("create_pivot_table", {
        "workbook_id": workbook_id,
        "source_sheet": "Sales",
        "source_range": "A1:D7",
        "dest_sheet": "Sales",
        "dest_cell": "F1",
        "row_fields": ["Region"],
        "data_fields": [{"field": "Revenue", "function": "sum"}],
        "pivot_name": "RegionRevenue",
    })
    assert result.ok
    assert "RegionRevenue" in [t.Name for t in engine._sheet("Sales").DataPilotTables]

    # Pivot layout: F1 "Filter" placeholder row, F3:G3 headers, F4:G7 data + grand total.
    values = engine.get_range_values("Sales", "F3:G7")
    rows = {row[0]: row[1] for row in values[1:]}
    assert rows["East"] == 330.0  # 30 + 300
    assert rows["North"] == 175.0  # 100 + 75
    assert rows["South"] == 260.0  # 80 + 180
    assert rows["Total Result"] == 765.0


def test_refresh_pivot_table_after_source_changes(open_fixture):
    workbook_id, engine, _ = open_fixture("sales.xlsx")
    dispatch("create_pivot_table", {
        "workbook_id": workbook_id,
        "source_sheet": "Sales",
        "source_range": "A1:D7",
        "dest_sheet": "Sales",
        "dest_cell": "F1",
        "row_fields": ["Region"],
        "data_fields": [{"field": "Revenue", "function": "sum"}],
        "pivot_name": "RegionRevenue",
    })
    # D2 is North/Widget revenue (100.0) -> bump it by 900 and expect North's pivot
    # total and the grand total to move by exactly that much after refresh.
    engine.set_range_values("Sales", "D2", [[1000.0]])
    result = dispatch("refresh_pivot_table", {"workbook_id": workbook_id, "sheet": "Sales", "pivot_name": "RegionRevenue"})
    assert result.ok
    values = engine.get_range_values("Sales", "F3:G7")
    rows = {row[0]: row[1] for row in values[1:]}
    assert rows["North"] == 1075.0  # 1000 + 75
    assert rows["Total Result"] == 1665.0  # 765 + 900


def test_create_chart_and_change_type(open_fixture):
    workbook_id, engine, _ = open_fixture("sales.xlsx")
    result = dispatch("create_chart", {
        "workbook_id": workbook_id,
        "sheet": "Sales",
        "chart_name": "RevenueChart",
        "range_ref": "B1:D7",
        "chart_type": "column",
        "anchor_cell": "F1",
        "title": "Revenue by Product",
    })
    assert result.ok
    assert "RevenueChart" in engine._sheet("Sales").Charts.ElementNames

    result2 = dispatch("change_chart_type", {
        "workbook_id": workbook_id, "sheet": "Sales", "chart_name": "RevenueChart", "chart_type": "line",
    })
    assert result2.ok


def test_create_chart_persists_after_save(open_fixture):
    workbook_id, engine, live_path = open_fixture("sales.xlsx")
    dispatch("create_chart", {
        "workbook_id": workbook_id,
        "sheet": "Sales",
        "chart_name": "RevenueChart",
        "range_ref": "B1:D7",
        "chart_type": "pie",
        "anchor_cell": "F1",
    })
    engine.save()

    import openpyxl

    wb = openpyxl.load_workbook(live_path)
    assert len(wb["Sales"]._charts) >= 1
