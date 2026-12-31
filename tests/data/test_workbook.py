"""A workbook from datasets, changed with the Excel tools, and downloaded. Uses the real LibreOffice."""

import base64
import io

import openpyxl
import pytest

from server.tools import excel
from server.tools.data import tools
from server.tools.data.store import DataStore
from server.tools.excel import runtime
from server.tools.excel.engine.session_manager import WorkbookSessionManager


@pytest.fixture
def data(tmp_path, monkeypatch):
    store = DataStore(tmp_path / "ws")
    monkeypatch.setattr(tools, "get_store", lambda: store)
    manager = WorkbookSessionManager(profile_root=tmp_path / "profiles")
    monkeypatch.setattr(runtime, "_manager", manager)
    yield
    manager.close_all()


def test_formula_chart_and_download(data) -> None:
    tools.save_dataset("s1", "fees", "Day,Fee\n2024-01-01,2500\n2024-02-01,1000", "test")
    made = tools.create_workbook("s1", "Loan / fees", ["fees"])
    assert made["workbook"] == "Loan _ fees.xlsx" or made["workbook"] == "fees.xlsx"
    assert made["sheets"] == [{"sheet": "fees", "range": "A1:B3"}]
    book = made["workbook_id"]
    excel.dispatch("set_cell_formula", {"workbook_id": book, "sheet": "fees", "cell_ref": "B4", "formula": "=SUM(B2:B3)"})
    excel.dispatch("create_chart", {"workbook_id": book, "sheet": "fees", "chart_name": "c", "range_ref": "A1:B3",
                                    "chart_type": "line", "anchor_cell": "D2"})
    image = excel.dispatch("excel_export_preview", {"workbook_id": book, "sheet": "fees"}).details["image_base64"]
    assert base64.b64decode(image)[:4] == b"\x89PNG"
    content = base64.b64decode(tools.download_workbook("s1", made["workbook"])["content"])
    sheet = openpyxl.load_workbook(io.BytesIO(content), data_only=True)["fees"]
    assert sheet["B4"].value == 3500 and sheet["A2"].value.year == 2024 and len(
        openpyxl.load_workbook(io.BytesIO(content))["fees"]._charts) >= 1
    assert "exists already" in tools.create_workbook("s1", made["workbook"], ["fees"])["error"]
    assert tools.open_workbook("s1", made["workbook"])["sheets"][0]["sheet"] == "fees"
    assert "no such workbook" in tools.download_workbook("s2", made["workbook"])["error"]
