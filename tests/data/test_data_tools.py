"""Data tools: reading files, exact calculations, charts and the borders between conversations."""

import io
import json
import os
import time
from datetime import date, timedelta

import openpyxl
import pytest

from server.tools.data import reading, tools
from server.tools.data.reading import DataError, read_table
from server.tools.data.store import DataStore

WS = "session-1"


@pytest.fixture(autouse=True)
def store(tmp_path, monkeypatch):
    store = DataStore(tmp_path)
    monkeypatch.setattr(tools, "get_store", lambda: store)
    return store


def serve(monkeypatch, content: bytes) -> None:
    monkeypatch.setattr(tools, "download", lambda url: content)


def fund(monkeypatch, name="fund", days=800, level=10.0) -> dict:
    """A price list as mfapi.in gives it: newest first, days as 31-12-2025, numbers as text."""
    start = date(2023, 1, 1)
    rows = [{"date": f"{start + timedelta(d):%d-%m-%Y}", "nav": f"{level + d / 100:.5f}"} for d in range(days)]
    serve(monkeypatch, json.dumps({"meta": {"scheme_name": "Fund - Direct Plan"}, "data": rows[::-1]}).encode())
    return tools.fetch_dataset(WS, "https://x.org/1", name)


def test_a_price_history_becomes_a_monthly_high_low_chart(monkeypatch) -> None:
    facts = fund(monkeypatch)
    assert (facts["ok"], facts["rows"], facts["about"]) == (True, 800, {"scheme_name": "Fund - Direct Plan"})
    assert [c["type"] for c in facts["columns"]] == ["day", "number"] and facts["columns"][0]["min"] == "2023-01-01"

    monthly = tools.summarise_dataset(WS, "fund", "fund_monthly", "nav", "month", ["high", "low", "change_pct"])
    assert monthly["first_rows"][0] == ["2023-01-01", 10.3, 10.0, None]
    assert monthly["first_rows"][1][3] == pytest.approx((10.58 / 10.30 - 1) * 100)

    chart = tools.draw_chart(WS, "NAV", [{"dataset": "fund_monthly", "column": "high", "low_column": "low"}],
                             since="2023-02-01")
    assert chart["chart"]["x"] == "day" and chart["chart"]["series"][0]["points"][0] == ["2023-02-01", 10.58, 10.31]
    assert chart["chart"]["sources"] == ["https://x.org/1"]


def test_statistics_with_the_deepest_fall() -> None:
    tools.save_dataset(WS, "p", "Day,Price\n2020-01-01,100\n2020-06-01,150\n2021-01-01,75\n2022-01-01,121", "test")
    facts = tools.series_statistics(WS, "p", "price")
    assert facts["deepest_fall"] == {"pct": -50.0, "from": "2020-06-01", "to": "2021-01-01"}
    assert facts["change_pct"] == 21.0 and facts["growth_per_year_pct"] == pytest.approx(10.0, abs=0.05)
    assert "growth_per_year_pct" not in tools.series_statistics(WS, "p", "Price", since="2021-06-01")


def test_a_price_list_with_titles_between_the_rows(monkeypatch) -> None:
    serve(monkeypatch, "Code;Name;NAV;Date\n \nOpen Ended\n \n1;A Fund;11.5;30-Dec-2026\nSome House\n2;B;N.A.;30-Dec-2026\n"
                       "12;C;7;30-Dec-2026\n".encode())
    facts = tools.fetch_dataset(WS, "https://x.org", "navs", contains=["A Fund", "C;"])
    assert facts["rows"] == 1 and facts["first_rows"] == [[1, "A Fund", 11.5, "2026-12-30"]]
    assert "left out" in facts["notes"][0]


@pytest.mark.parametrize("content,columns,first", [
    ('{"rates": {"2024-01-02": {"INR": 83.3}, "2024-01-03": {"INR": 83.4}, "2024-01-04": {"INR": 83.2}}}',
     ["key", "INR"], ["2024-01-02", 83.3]),
    ('{"daily": {"time": ["2024-01-02", "2024-01-03"], "temp": [1, 2]}}', ["time", "temp"], ["2024-01-02", 1]),
    ('[{"page": 1}, [{"country": {"id": "IN"}, "date": "2024", "value": 4.9}, {"country": {"id": "IN"}, "date": "2023"}]]',
     ["country.id", "date", "value"], ["IN", 2024, 4.9]),
    ('[["a", "b"], [1, 2], [3, 4]]', ["a", "b"], [1, 2]),
    ("<table><tr><th>City</th><th>Rs</th></tr><tr><td>Pune</td><td>₹ 1,200</td></tr></table>", ["City", "Rs"], ["Pune", 1200]),
    ("a\ta\n1\t2,500\n", ["a", "a 2"], [1, 2500]),
])
def test_forms_of_data(content, columns, first) -> None:
    table = read_table(content.encode())
    assert table.columns == columns and table.rows[0] == first


def test_excel_file_with_a_title_above_the_table() -> None:
    book, out = openpyxl.Workbook(), io.BytesIO()
    for row in (["Report"], [], ["Day", "Sales"], [date(2024, 1, 5), 10], [date(2024, 1, 6), 12]):
        book.active.append(row)
    book.save(out)
    table = read_table(out.getvalue())
    assert table.columns == ["Day", "Sales"] and table.rows[1] == ["2024-01-06", 12]


@pytest.mark.parametrize("content,word", [
    ("%PDF-1.4", "PDF"), ("<html><div id=app></div></html>", "web page"), ("just words", "No table"), ('{"a": 1}', "no table"),
])
def test_what_is_no_table_is_said(monkeypatch, content, word) -> None:
    serve(monkeypatch, content.encode())
    answer = tools.fetch_dataset(WS, "https://x.org", "x")
    assert not answer["ok"] and word in answer["error"]


@pytest.mark.parametrize("url", [
    "http://127.0.0.1:8000/x", "http://localhost/x", "http://169.254.169.254/latest", "http://10.0.0.5/", "http://[::1]/",
    "file:///etc/passwd", "ftp://x.org/a"])
def test_the_local_network_cannot_be_reached(url) -> None:
    with pytest.raises(DataError):
        reading.download(url)


def test_a_redirect_into_the_local_network_is_refused(monkeypatch) -> None:
    import httpx
    real = httpx.Client
    transport = httpx.MockTransport(lambda r: httpx.Response(302, headers={"location": "http://127.0.0.1/secret"}))
    monkeypatch.setattr(reading.httpx, "Client", lambda **k: real(transport=transport))
    with pytest.raises(DataError, match="local network"):
        reading.download("https://1.1.1.1/")


def test_mixed_things_are_not_drawn_as_one_line() -> None:
    tools.save_dataset(WS, "two", "Day,Fund,NAV\n2024-01-01,A,1\n2024-01-01,B,900\n", "test")
    assert "mixes" in tools.draw_chart(WS, "x", [{"dataset": "two", "column": "NAV"}])["error"]


def test_bars_growth_and_wrong_names() -> None:
    tools.save_dataset(WS, "fees", "Bank,Fee\nA,2500\nB,1000", "test")
    bars = tools.draw_chart(WS, "Fees", [{"dataset": "fees", "column": "Fee"}], kind="bar")["chart"]
    assert bars["x"] == "text" and bars["series"][0]["points"] == [["A", 2500], ["B", 1000]]
    tools.save_dataset(WS, "p", "Day,V\n2024-01-01,50\n2024-01-02,60", "test")
    grown = tools.draw_chart(WS, "g", [{"dataset": "p", "column": "V"}], start_at_100=True)["chart"]
    assert grown["series"][0]["points"][1][1] == 120
    assert "Its columns: Bank, Fee" in tools.draw_chart(WS, "x", [{"dataset": "fees", "column": "Rate"}])["error"]
    assert "Available: fees, p" in tools.read_dataset(WS, "nope")["error"]


def test_a_long_line_keeps_its_peaks(monkeypatch) -> None:
    fund(monkeypatch, days=3000)
    rows = [("2020-01-01", 5.0)]
    many = [(f"{date(2010, 1, 1) + timedelta(i)}", 1.0 if i != 2345 else 99.0) for i in range(5000)] + rows
    thin = tools._thinned(sorted(many))
    assert len(thin) <= 402 and max(r[1] for r in thin) == 99.0
    assert len(tools.draw_chart(WS, "x", [{"dataset": "fund", "column": "nav"}])["chart"]["series"][0]["points"]) <= 402


def test_conversations_do_not_see_each_other(store, monkeypatch) -> None:
    fund(monkeypatch)
    assert tools.list_datasets("session-2")["datasets"] == []
    assert "no dataset" in tools.read_dataset("session-2", "../session-1/fund")["error"]
    for bad in ("../session-1", "", "a/b", ".."):
        assert not tools.list_datasets(bad)["ok"]
    assert "no such workbook" in tools.open_workbook("session-2", "../../session-1/fund")["error"]


def test_only_old_workspaces_are_forgotten(store, tmp_path, monkeypatch) -> None:
    fund(monkeypatch)
    (tmp_path / "mine").mkdir()          # not made by the store
    long_ago = time.time() - 20 * 86400
    os.utime(tmp_path / WS / ".workspace", (long_ago, long_ago))
    os.utime(tmp_path / "mine", (long_ago, long_ago))
    store.folder("new")
    assert sorted(p.name for p in tmp_path.iterdir()) == ["mine", "new"]
