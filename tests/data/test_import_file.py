"""Uploaded CSV and Excel files: every value as it is in the file, and no way to other files or addresses."""

import base64
import io
import zipfile
from datetime import datetime

import openpyxl
import pytest

from server.tools import excel
from server.tools.data import tools
from server.tools.data.reading import read_table
from server.tools.data.store import DataStore
from server.tools.excel import runtime
from server.tools.excel.engine.base import ExcelEngineError
from server.tools.excel.engine.session_manager import WorkbookSessionManager


@pytest.fixture(autouse=True)
def store(tmp_path, monkeypatch):
    store = DataStore(tmp_path / "ws")
    monkeypatch.setattr(tools, "get_store", lambda: store)
    return store


def upload(name: str, content: bytes, ws: str = "s1") -> dict:
    return tools.import_file(ws, name, base64.b64encode(content).decode())


def xlsx(**sheets) -> bytes:
    book, out = openpyxl.Workbook(), io.BytesIO()
    book.remove(book.active)
    for name, rows in sheets.items():
        sheet = book.create_sheet(name)
        for row in rows:
            sheet.append(row)
    book.save(out)
    return out.getvalue()


def column(name: str, i: int = 0) -> list:
    return [r[i] for r in tools.read_dataset("s1", name)["rows"]]


def test_every_sheet_becomes_a_dataset_and_the_file_a_workbook() -> None:
    content = xlsx(Fees=[["Budget 2025"], ["Bank", "Fee"], ["SBI", 10], ["HDFC", None]], Rates=[["Day", "Rate"],
                   [datetime(2025, 1, 2), 7.5]], Empty=[])
    made = upload("My Budget.xlsx", content)
    assert made["ok"] and made["datasets"] == ["my_budget_fees", "my_budget_rates"]
    assert made["workbook"] == "My Budget.xlsx"
    assert made["tables"][0]["notes"] == ["Above the table: Budget 2025"]
    assert made["tables"][0]["columns"][0]["values"] == ["SBI", "HDFC"]
    assert tools.read_dataset("s1", "my_budget_rates")["rows"] == [["2025-01-02", 7.5]]
    assert tools.list_datasets("s2")["datasets"] == []


def test_a_new_version_replaces_its_tables_but_no_workbook_and_no_other_dataset() -> None:
    tools.save_dataset("s1", "a", "x,y\n1,2", "the web")
    assert upload("a.csv", b"x,y\n5,6")["datasets"] == ["a_2"]
    assert upload("a.csv", b"x,y\n7,8")["datasets"] == ["a_2"]
    assert (column("a"), column("a_2")) == ([1], [7])

    first, second = xlsx(One=[["x"], [1]], Two=[["x"], [2]]), xlsx(One=[["x"], [9]])
    assert upload("b.xlsx", first)["workbook"] == "b.xlsx" == upload("b.xlsx", first)["workbook"]
    again = upload("b.xlsx", second)
    assert (again["datasets"], again["workbook"]) == (["b"], "b (2).xlsx")
    assert "b_two" not in [d["dataset"] for d in tools.list_datasets("s1")["datasets"]]


@pytest.mark.parametrize("text, wanted", [
    ("v;w\n3,5;a\n1.234,50;b", [3.5, 1234.5]),              # decimal comma
    ("v;w\n1,234;a\n1,23,456.5;b", [1234, 123456.5]),       # thousands, also the Indian way
    ("v,w\n00123,a\n00045,b", ["00123", "00045"]),          # codes
    ("v,w\n12345678901234567,a\n1,b", ["12345678901234567", "1"]),
    ("v,w\n1,a\nmany,b", ["1", "many"]),
    ("v,w\n12%,a\n-3%,b", [12, -3]),
])
def test_numbers_are_not_misread(text, wanted) -> None:
    assert upload("n.csv", text.encode())["ok"]
    assert column("n") == wanted


def test_mixed_excel_columns_keep_every_value() -> None:
    upload("m.xlsx", xlsx(S=[["v"], [1], ["open"], [True], [2.5]]))
    assert column("m") == ["1", "open", "TRUE", "2.5"]


def test_unclear_days_and_lost_times_are_mentioned() -> None:
    assert "day/month" in read_table(b"d,v\n03/04/2025,1\n05/06/2025,2").notes[0]
    assert read_table(b"d,v\n03/14/2025,1\n05/06/2025,2").rows[0][0] == "2025-03-14"
    assert "times of day" in read_table(b"d,v\n2025-01-01 09:30,1").notes[0]


def test_unsaved_formula_results_are_mentioned() -> None:
    made = upload("f.xlsx", xlsx(S=[["a", "Total"], [1, "=A2*2"], [2, "=A3*2"]]))
    assert "No values in: Total" in made["tables"][0]["notes"][0]


@pytest.mark.parametrize("content, word", [
    (b"\xd0\xcf\x11\xe0 old", ".xls"), (b"PK broken", "cannot be read"), (b"%PDF-1", "PDF"), (b"only words", "No table"),
])
def test_unusable_files_are_explained(content, word) -> None:
    made = upload("x.xlsx", content)
    assert not made["ok"] and word in made["error"]


def with_part(content: bytes, name: str, text: str) -> bytes:
    out = io.BytesIO(content)
    with zipfile.ZipFile(out, "a") as package:
        package.writestr(name, text)
    return out.getvalue()


@pytest.mark.parametrize("name, text", [
    ("xl/externalLinks/_rels/externalLink1.xml.rels",
     '<Relationships><Relationship Id="r" Type="x/externalLinkPath" Target="file:///etc/passwd" TargetMode="External"/>'),
    ("xl/vbaProject.bin", "x"),
    ("xl/worksheets/sheet9.xml", '<c r="A1"><f>_xlfn.WEBSERVICE("http://10.0.0.1/")</f></c>'),
])
def test_files_that_load_others_are_only_read_as_tables(name, text) -> None:
    made = upload("l.xlsx", with_part(xlsx(S=[["v"], [1]]), name, text))
    assert made["ok"] and made["workbook"] is None and "cannot be opened" in made["workbook_note"]
    assert column("l") == [1]


def test_an_uploaded_workbook_keeps_its_formulas(tmp_path, monkeypatch) -> None:
    manager = WorkbookSessionManager(profile_root=tmp_path / "profiles")
    monkeypatch.setattr(runtime, "_manager", manager)
    try:
        made = upload("calc.xlsx", xlsx(S=[["v", "double"], [21, "=A2*2"]]))
        book = tools.open_workbook("s1", made["workbook"])["workbook_id"]
        change = lambda cell, formula: excel.dispatch(
            "set_cell_formula", {"workbook_id": book, "sheet": "S", "cell_ref": cell, "formula": formula})
        change("A2", "=50")
        engine = manager.get_engine(book)
        assert engine.get_range_values("S", "B2:B2") == [[100.0]]
        for bad in ('=WEBSERVICE("http://127.0.0.1/")', "='file:///etc/passwd'#$Sheet1.A1", "=[other.xlsx]S!A1"):
            with pytest.raises(ExcelEngineError):
                engine.set_formula("S", "C1", bad)
    finally:
        manager.close_all()
