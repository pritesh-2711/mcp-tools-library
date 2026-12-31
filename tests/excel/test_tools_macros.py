"""Integration tests for the macros tool group against real LibreOffice - proving
the reviewed templates actually run (not just that the refusal path works, which
test_macros_refusal.py already covers without needing a live engine)."""

from __future__ import annotations

from server.tools.excel import dispatch


def test_run_autofit_and_house_style_template(open_fixture):
    workbook_id, engine, _ = open_fixture("sales.xlsx")
    result = dispatch("run_macro_template", {
        "workbook_id": workbook_id,
        "template_name": "autofit_and_house_style",
        "params": {"sheet_name": "Sales", "header_fill_rgb": "D9E1F2"},
    })
    assert result.ok
    # CharWeight 150 == BOLD, matching the value the macro hardcodes for the header row.
    header_weight = engine._range("Sales", "A1").CharWeight
    assert header_weight == 150.0
    header_fill = engine._range("Sales", "A1").CellBackColor
    assert header_fill == 0xD9E1F2


def test_run_export_each_sheet_to_csv_template(open_fixture, tmp_path):
    workbook_id, _, _ = open_fixture("sales.xlsx")
    out_dir = tmp_path / "csv_out"
    out_dir.mkdir()
    result = dispatch("run_macro_template", {
        "workbook_id": workbook_id,
        "template_name": "export_each_sheet_to_csv",
        "params": {"output_dir": str(out_dir)},
    })
    assert result.ok
    assert (out_dir / "Sales.csv").exists()
    content = (out_dir / "Sales.csv").read_text()
    assert "Region" in content and "Widget" in content


def test_run_macro_template_rejects_unknown_template_via_dispatch(open_fixture):
    workbook_id, _, _ = open_fixture("sales.xlsx")
    try:
        dispatch("run_macro_template", {
            "workbook_id": workbook_id, "template_name": "not_a_real_template", "params": {},
        })
        assert False, "Expected a KeyError for an unknown macro template"
    except KeyError as exc:
        assert "No reviewed macro template" in str(exc)
