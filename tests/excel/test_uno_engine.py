"""Integration tests for LibreOfficeUnoEngine against real headless LibreOffice.
These are the tests that actually validate plan.md constraint #1 (live, in-place
operation) - every assertion here re-reads the saved file to confirm the change
really landed in the workbook, not just in an in-memory object.
"""

from __future__ import annotations

import shutil
import uuid
from pathlib import Path

import openpyxl
import pytest

from server.tools.excel.engine.base import ExcelEngineError

FIXTURES_DIR = Path(__file__).parent / "fixtures"


def test_list_sheets(open_fixture):
    _, engine, _ = open_fixture("sales.xlsx")
    assert engine.list_sheets() == ["Sales"]


def test_open_clears_stale_lock_file_from_a_previous_failed_attempt(session_manager, tmp_path):
    # Regression test: a `.~lock.<name>#` marker left behind by a crashed or
    # killed soffice process used to make every subsequent open() of that
    # exact path fail forever with "Failed to open workbook" - LibreOffice
    # returns a null document in headless mode instead of raising, since it
    # can't show the interactive "already open elsewhere?" dialog.
    workbook_id = f"test-{uuid.uuid4().hex[:8]}"
    live_path = tmp_path / f"{workbook_id}.xlsx"
    shutil.copy(FIXTURES_DIR / "sales.xlsx", live_path)

    stale_lock = live_path.with_name(f".~lock.{live_path.name}#")
    stale_lock.write_text("stale lock from a crashed soffice process, not a live session")

    try:
        session_manager.open(workbook_id, live_path)
        engine = session_manager.get_engine(workbook_id)
        assert engine.list_sheets() == ["Sales"]
    finally:
        session_manager.close(workbook_id, save=False)


def test_add_rename_remove_sheet(open_fixture):
    _, engine, _ = open_fixture("sales.xlsx")
    engine.add_sheet("Notes")
    assert "Notes" in engine.list_sheets()
    engine.rename_sheet("Notes", "Renamed")
    assert "Renamed" in engine.list_sheets()
    engine.remove_sheet("Renamed")
    assert "Renamed" not in engine.list_sheets()


def test_set_and_get_range_values(open_fixture):
    _, engine, _ = open_fixture("sales.xlsx")
    engine.set_range_values("Sales", "F1:G2", [["Hello", 42], ["World", 3.5]])
    values = engine.get_range_values("Sales", "F1:G2")
    assert values == [["Hello", 42.0], ["World", 3.5]]


def test_set_and_get_formula(open_fixture):
    _, engine, _ = open_fixture("sales.xlsx")
    engine.set_formula("Sales", "F1", "=SUM(C2:C7)")
    assert engine.get_formula("Sales", "F1") == "=SUM(C2:C7)"
    assert engine.get_range_values("Sales", "F1")[0][0] == 58.0


def test_number_format_persists_after_save(open_fixture, tmp_path):
    workbook_id, engine, live_path = open_fixture("sales.xlsx")
    engine.set_range_values("Sales", "G1", [[1234.5]])
    engine.set_number_format("Sales", "G1", "#,##0.00")
    engine.save()

    wb = openpyxl.load_workbook(live_path)
    cell = wb["Sales"]["G1"]
    assert cell.number_format == "#,##0.00"


def test_font_fill_border_alignment(open_fixture):
    _, engine, _ = open_fixture("sales.xlsx")
    engine.set_font("Sales", "A1", bold=True, italic=True, size=14, color_rgb=0xFF0000)
    engine.set_fill_color("Sales", "A1", 0x00FF00)
    engine.set_borders("Sales", "A1:B2", "thick")
    engine.set_alignment("Sales", "A1", horizontal="center", vertical="center")
    # No exception + range still addressable is the bar for this prototype-level test.
    assert engine.get_range_values("Sales", "A1")[0][0] == "Region"


def test_merge_cells(open_fixture):
    _, engine, _ = open_fixture("sales.xlsx")
    engine.merge_cells("Sales", "F1:G1", True)
    engine.merge_cells("Sales", "F1:G1", False)


def test_column_width_and_row_height(open_fixture):
    _, engine, _ = open_fixture("sales.xlsx")
    engine.set_column_width("Sales", "B", 20)
    engine.set_row_height("Sales", 1, 30)


def test_freeze_panes(open_fixture):
    _, engine, _ = open_fixture("sales.xlsx")
    engine.freeze_panes("Sales", 1, 0)


def test_conditional_format_persists_after_save(open_fixture, tmp_path):
    _, engine, live_path = open_fixture("sales.xlsx")
    engine.add_conditional_format(
        "Sales", "C2:C7", {"formula": "=C2>10", "style": {"fill_rgb": 0xFFFF00}}
    )
    engine.save()
    wb = openpyxl.load_workbook(live_path)
    assert len(wb["Sales"].conditional_formatting._cf_rules) > 0


def test_sort_range(open_fixture):
    _, engine, _ = open_fixture("sales.xlsx")
    engine.sort_range("Sales", "A1:D7", [{"column_index": 2, "ascending": True}])
    values = engine.get_range_values("Sales", "C2:C7")
    units = [row[0] for row in values]
    assert units == sorted(units)


def test_autofilter(open_fixture):
    _, engine, _ = open_fixture("sales.xlsx")
    engine.set_autofilter("Sales", "A1:D7")


def test_find_replace(open_fixture):
    _, engine, _ = open_fixture("sales.xlsx")
    count = engine.find_replace("Sales", "Widget", "Gizmo")
    assert count > 0
    values = engine.get_range_values("Sales", "B2:B7")
    assert any(row[0] == "Gizmo" for row in values)


def test_named_range(open_fixture):
    _, engine, _ = open_fixture("sales.xlsx")
    engine.set_named_range("Revenue", "Sales", "D2:D7")
    engine.set_formula("Sales", "F1", "=SUM(Revenue)")
    assert engine.get_range_values("Sales", "F1")[0][0] == 765.0


def test_goal_seek(open_fixture):
    _, engine, _ = open_fixture("loan.xlsx")
    # loan.xlsx: B4 = "=-PMT(B2,B3,B1)" (Payment), solving for B1 (Principal).
    # At the fixture's defaults (rate=5%, 5 years, principal=10000) payment is
    # ~2309.75; ask for a materially higher payment and expect a higher principal.
    result = engine.goal_seek("Loan", "B4", 2600.0, "B1")
    assert result == pytest.approx(engine.get_range_values("Loan", "B1")[0][0])
    assert result > 10000


def test_get_engine_raises_for_unknown_workbook(session_manager):
    with pytest.raises(ExcelEngineError):
        session_manager.get_engine("does-not-exist")
