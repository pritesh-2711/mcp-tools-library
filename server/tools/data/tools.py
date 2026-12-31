"""The data tools of the MCP server."""

from __future__ import annotations

import base64
import binascii
import functools
import hashlib
import re
import threading
from collections.abc import Callable
from datetime import date, datetime
from pathlib import Path
from typing import Any, Literal

from mcp.server.fastmcp import FastMCP
from typing_extensions import NotRequired, TypedDict

from ...config import settings
from . import compute
from .reading import DataError, Table, download, read_table, read_tables, why_not_open
from .store import Dataset, DataStore

_MAX_ROWS_SHOWN = 200
_MAX_CELL = 80
_MAX_VALUES = 12           # different texts of a column that are listed
_MAX_POINTS = 400          # of one line in a chart
_MAX_SERIES = 8
_BOOKS_LOCK = threading.Lock()   # two uploads of the same name at the same time


class Series(TypedDict):
    """One line, or one group of bars."""

    dataset: str
    column: str
    label: NotRequired[str]
    low_column: NotRequired[str]


@functools.lru_cache(maxsize=1)
def get_store() -> DataStore:
    """The store of this server."""
    return DataStore(settings.data_storage_root)


def _short(rows: list[list[Any]]) -> list[list[Any]]:
    return [[v[:_MAX_CELL] if isinstance(v, str) else v for v in row] for row in rows]


def describe(data: Dataset) -> dict[str, Any]:
    """What a model needs to know about a table."""
    rows, columns = data.table.rows, []
    for i, name in enumerate(data.table.columns):
        filled = [r[i] for r in rows if r[i] is not None]
        fact: dict[str, Any] = {"name": name, "filled": len(filled)}
        if filled and all(isinstance(v, (int, float)) for v in filled):
            fact |= {"type": "number", "min": min(filled), "max": max(filled)}
        elif filled and all(isinstance(v, str) for v in filled) and compute._is_day(filled[0]):
            fact |= {"type": "day", "min": min(filled), "max": max(filled)}
        else:
            different = dict.fromkeys(map(str, filled))
            fact |= {"type": "text", "different": len(different)}
            if len(different) <= _MAX_VALUES:
                fact["values"] = [v[:_MAX_CELL] for v in different]
        columns.append(fact)
    return {"dataset": data.name, "source": data.source, "rows": len(rows), "columns": columns,
            "about": data.table.meta, "notes": data.table.notes, "first_rows": _short(rows[:3]),
            "last_rows": _short(rows[-2:]) if len(rows) > 5 else []}


def _filtered(table: Table, contains: list[str] | None) -> Table:
    if not contains:
        return table
    words = [w.lower() for w in contains if w.strip()]
    rows = [r for r in table.rows if any(w in " ".join(str(v) for v in r).lower() for w in words)]
    if not rows:
        raise DataError(f"None of the {len(table.rows)} rows contains {' or '.join(contains)}.")
    return Table(table.columns, rows, table.meta, table.notes)


def _answers(fn: Callable[..., dict[str, Any]]) -> Callable[..., dict[str, Any]]:
    """A mistake in the request is an answer that the model can act on."""
    @functools.wraps(fn)
    def call(*args: Any, **kwargs: Any) -> dict[str, Any]:
        try:
            return {"ok": True, **fn(*args, **kwargs)}
        except DataError as exc:
            return {"ok": False, "error": str(exc)}
    return call


@_answers
def fetch_dataset(workspace_id: str, url: str, name: str, contains: list[str] | None = None) -> dict[str, Any]:
    """Download a complete data file or API answer (CSV, JSON, Excel, or a page with a table) and keep it as a dataset.

    You get its columns and a few rows; all rows stay on the server under the name.

    Args:
        workspace_id: The conversation.
        url:          Address of the data itself, not of a page about it.
        name:         A short name, such as "sbi_nav".
        contains:     Keep only rows with one of these texts, for example ["119609"].
    """
    table = _filtered(read_table(download(url)), contains)
    return describe(get_store().save(workspace_id, name, table, url))


@_answers
def save_dataset(workspace_id: str, name: str, csv_text: str, source: str) -> dict[str, Any]:
    """Keep a small table that you have as text, for example numbers from a page or a document.

    Args:
        workspace_id: The conversation.
        name:         A short name.
        csv_text:     The table with a header row. Copy the numbers exactly; never estimate one.
        source:       Where the numbers are from.
    """
    return describe(get_store().save(workspace_id, name, read_table(csv_text.encode()), source))


@_answers
def list_datasets(workspace_id: str) -> dict[str, Any]:
    """List the datasets of this conversation.

    Args:
        workspace_id: The conversation.
    """
    store = get_store()
    return {"datasets": [
        {"dataset": d.name, "source": d.source, "rows": len(d.table.rows), "columns": d.table.columns}
        for d in (store.load(workspace_id, n) for n in store.names(workspace_id))]}


@_answers
def read_dataset(workspace_id: str, name: str, start: int = 0, rows: int = 40,
                 contains: list[str] | None = None) -> dict[str, Any]:
    """Read some rows of a dataset.

    Args:
        workspace_id: The conversation.
        name:         The dataset.
        start:        The first row, counted from 0; negative counts from the end.
        rows:         How many, at most 200.
        contains:     Only rows with one of these texts.
    """
    data = get_store().load(workspace_id, name)
    found = _filtered(data.table, contains).rows
    begin = max(0, len(found) + start if start < 0 else start)
    return {"dataset": data.name, "columns": data.table.columns, "of": len(found),
            "rows": _short(found[begin:begin + max(1, min(rows, _MAX_ROWS_SHOWN))])}


@_answers
def summarise_dataset(
    workspace_id: str, name: str, new_name: str, value_column: str,
    period: Literal["week", "month", "quarter", "year"] = "month",
    measures: list[Literal["high", "low", "open", "close", "average", "sum", "count", "change_pct"]] | None = None,
    day_column: str | None = None, since: str | None = None, until: str | None = None,
) -> dict[str, Any]:
    """Make a new dataset with one row per week, month, quarter or year, for example the high and low of each month.

    Args:
        workspace_id: The conversation.
        name:         The dataset with the single values.
        new_name:     Name of the new one.
        value_column: The numbers.
        period:       Length of a period.
        measures:     What to work out; close if left out. change_pct is the change against the period before.
        day_column:   The days; found by itself if left out.
        since:        First day, "2021-12-31".
        until:        Last day.
    """
    store = get_store()
    data = store.load(workspace_id, name)
    series = compute.points(data, value_column, day_column, since, until)
    table = compute.by_period(series, period, list(dict.fromkeys(measures or ["close"])))
    table.meta = {**data.table.meta, "made_from": data.name, "column": value_column,
                  "covers": f"{series[0][0]} to {series[-1][0]}"}
    return describe(store.save(workspace_id, new_name, table, data.source))


@_answers
def series_statistics(workspace_id: str, name: str, value_column: str, day_column: str | None = None,
                      since: str | None = None, until: str | None = None) -> dict[str, Any]:
    """Work out first, last, highest and lowest value, growth per year and the deepest fall (drawdown), with the days.

    To compare several things, use the same "since" and "until" for all of them.

    Args:
        workspace_id: The conversation.
        name:         The dataset.
        value_column: The numbers.
        day_column:   The days; found by itself if left out.
        since:        First day, "2021-12-31".
        until:        Last day.
    """
    data = get_store().load(workspace_id, name)
    return {"dataset": data.name, "source": data.source, "about": data.table.meta,
            **compute.statistics(compute.points(data, value_column, day_column, since, until))}


def _thinned(rows: list[tuple], limit: int = _MAX_POINTS) -> list[tuple]:
    """Fewer points for the screen. The highest and the lowest of each part stay, so no peak is lost."""
    if len(rows) <= limit:
        return rows
    size = len(rows) / (limit // 2)
    kept: list[tuple] = []
    for i in range(limit // 2):
        part = rows[int(i * size):int((i + 1) * size)]
        kept += sorted({min(part, key=lambda r: r[1]), max(part, key=lambda r: r[1])})
    return sorted({rows[0], *kept, rows[-1]})


@_answers
def draw_chart(
    workspace_id: str, title: str, series: list[Series], kind: Literal["line", "area", "bar", "scatter"] = "line",
    x_column: str | None = None, y_label: str = "", since: str | None = None, until: str | None = None,
    start_at_100: bool = False,
) -> dict[str, Any]:
    """Draw a chart from datasets and show it to the user. The numbers come straight from the data.

    Make one chart for each thing if the user wants "a graph for each", or if the values are of a different size.

    Args:
        workspace_id: The conversation.
        title:        Says what is shown, for whom and which time.
        series:       The lines or bars: dataset, column, label. With "low_column" the space between
                      the two columns is filled, which suits the high and low of a month.
        kind:         line or area for a course over time, bar to compare a few things, scatter for two numbers.
        x_column:     What goes along the bottom; the days if left out, otherwise the first column.
        y_label:      What the numbers are, with the unit: "NAV (Rs)".
        since:        First day, "2021-12-31".
        until:        Last day.
        start_at_100: Let every line begin at 100, to compare growth.
    """
    store, lines, facts = get_store(), [], []
    if not 1 <= len(series) <= _MAX_SERIES:
        raise DataError(f"Give 1 to {_MAX_SERIES} series.")
    x_types = set()
    for item in series:
        data = store.load(workspace_id, item["dataset"])
        label = item.get("label") or (item["column"] if len({s["dataset"] for s in series}) == 1 else data.name)
        low = item.get("low_column")
        try:
            days = compute.day_column(data, x_column)
        except DataError:
            days = None
        if days:
            upper = compute.points(data, item["column"], days, since, until)
            lower = dict(compute.points(data, low, days, since, until)) if low else {}
            rows = [(d.isoformat(), v, *((lower.get(d),) if low else ())) for d, v in upper]
            x_types.add("day")
        else:
            x = data.index(x_column) if x_column else 0
            y, y2 = data.index(item["column"]), data.index(low) if low else None
            rows = [(r[x], r[y], *((r[y2],) if low else ())) for r in data.table.rows
                    if r[x] is not None and isinstance(r[y], (int, float))]
            numeric = kind == "scatter" or kind != "bar" and all(isinstance(r[0], (int, float)) for r in rows)
            x_types.add("number" if numeric else "text")
            if numeric and not all(isinstance(r[0], (int, float)) for r in rows):
                raise DataError("A scatter chart needs numbers along the bottom.")
            if numeric:
                rows.sort(key=lambda r: r[0])
        if not rows:
            raise DataError(f'"{data.name}" has nothing to draw in "{item["column"]}".')
        if start_at_100:
            base = rows[0][1]
            if not base:
                raise DataError(f'"{data.name}" begins with 0 and cannot start at 100.')
            rows = [(r[0], *(None if v is None else v / base * 100 for v in r[1:])) for r in rows]
        if x_types == {"text"} and len(rows) > 60:
            raise DataError(f"{len(rows)} bars cannot be read. Keep the most important ones.")
        drawn = rows if x_types == {"text"} else _thinned(rows)
        lines.append({"label": label, "points": [
            [r[0], *(None if v is None else round(v, 4) for v in r[1:])] for r in drawn]})
        top, bottom = max(rows, key=lambda r: r[1]), min(rows, key=lambda r: r[-1] if r[-1] is not None else r[1])
        facts.append({"label": label, "values": len(rows), "from": rows[0][0], "to": rows[-1][0],
                      "highest": [top[0], round(top[1], 4)], "lowest": [bottom[0], round(bottom[-1] or bottom[1], 4)],
                      "source": data.source})
    if len(x_types) > 1:
        raise DataError("These datasets have different things along the bottom. Draw them apart.")
    if not lines:
        raise DataError("Nothing to draw.")
    return {"drawn": facts, "chart": {
        "title": title, "kind": kind, "x": x_types.pop(), "y_label": y_label, "series": lines,
        "sources": list(dict.fromkeys(f["source"] for f in facts))}}


# ── Workbooks ────────────────────────────────────────────────────────────────

def _book_path(workspace_id: str, name: str) -> Path:
    stem = Path(name).name.removesuffix(".xlsx").strip().strip(".")
    stem = "".join(c if c.isalnum() or c in " -_()" else "_" for c in stem)[:60].strip()
    if not stem:
        raise DataError("Give the workbook a name.")
    return get_store().folder(workspace_id) / "books" / f"{stem}.xlsx"


def _open_book(workspace_id: str, path: Path) -> dict[str, Any]:
    from ..excel.runtime import get_session_manager

    workbook_id, manager = f"{workspace_id}/{path.name}", get_session_manager()
    manager.open(workbook_id, path)
    engine = manager.get_engine(workbook_id)
    sheets = [{"sheet": s, "range": engine.get_used_range(s)} for s in engine.list_sheets()]
    return {"workbook": path.name, "workbook_id": workbook_id, "sheets": sheets}


def _write_book(path: Path, datasets: list[Dataset]) -> None:
    import openpyxl
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    book = openpyxl.Workbook()
    book.remove(book.active)
    for data in datasets:
        sheet = book.create_sheet(data.name[:31])
        sheet.append(data.table.columns)
        for cell in sheet[1]:
            cell.font = Font(bold=True)
        for row in data.table.rows:
            # A text that begins with "=" would become a formula
            sheet.append([date.fromisoformat(v) if isinstance(v, str) and compute._is_day(v)
                          else f"'{v}" if isinstance(v, str) and v[:1] == "=" else v for v in row])
        for i, name in enumerate(data.table.columns, 1):
            sheet.column_dimensions[get_column_letter(i)].width = max(12, min(40, len(name) + 3))
        sheet.freeze_panes = "A2"
    path.parent.mkdir(exist_ok=True)
    book.save(path)


@_answers
def create_workbook(workspace_id: str, name: str, datasets: list[str]) -> dict[str, Any]:
    """Make an Excel workbook with one sheet per dataset and open it. The user can download it.

    Args:
        workspace_id: The conversation.
        name:         File name, such as "Fund comparison". An existing one is not replaced.
        datasets:     The datasets, one sheet each.
    """
    from ..excel.runtime import EXCEL_LOCK

    path, store = _book_path(workspace_id, name), get_store()
    if not datasets:
        raise DataError("Give at least one dataset.")
    with EXCEL_LOCK:
        if path.exists():
            raise DataError(f'"{path.name}" exists already. Open it with open_workbook, or choose another name.')
        _write_book(path, [store.load(workspace_id, d) for d in dict.fromkeys(datasets)])
        return _open_book(workspace_id, path)


def _keep_book(workspace_id: str, filename: str, content: bytes) -> str:
    """Put a copy of an uploaded Excel file with the workbooks. Nothing that is there is replaced."""
    stem, digest = Path(filename).stem[:50], hashlib.sha256(content).hexdigest()
    for number in range(1, 100):
        path = _book_path(workspace_id, stem if number == 1 else f"{stem} ({number})")
        mark = path.with_name(f".{path.stem}.upload")
        if path.exists() and mark.is_file() and mark.read_text() == digest:
            return path.name   # the same file; it may have been changed since, and stays so
        if not path.exists():
            path.parent.mkdir(exist_ok=True)
            path.write_bytes(content)
            mark.write_text(digest)
            return path.name
    raise DataError("There are too many files with this name.")


@_answers
def import_file(workspace_id: str, filename: str, content: str) -> dict[str, Any]:
    """Put an uploaded CSV or Excel file into a conversation. For the application, not for a model.

    Every sheet becomes a dataset. Of an Excel file a copy is kept as a workbook, with its formulas and formats.

    Args:
        workspace_id: The conversation.
        filename:     Name of the file.
        content:      The file as base64.
    """
    try:
        data = base64.b64decode(content, validate=True)
    except (binascii.Error, ValueError):
        raise DataError("The content is not base64.") from None
    filename, store = Path(filename).name, get_store()
    book_name = filename
    if data.startswith(b"\xd0\xcf\x11\xe0") and "Workbook".encode("utf-16-le") in data:   # an old Excel file
        from ..documents.office import convert

        data, book_name = convert(data, ".xls", "xlsx"), f"{Path(filename).stem}.xlsx"
    tables, source = read_tables(data), f"uploaded file {filename}"
    stem = _name_of(Path(filename).stem) or "table"
    written: list[Dataset] = []
    for sheet, table in tables.items():
        if not table.rows:
            continue
        wanted = stem if len(tables) == 1 else f"{stem[:30]}_{_name_of(sheet) or 'sheet'}"
        table.meta = {"file": filename, **({"sheet": sheet} if sheet else {})}
        name, number = wanted, 1
        while name in {d.name for d in written} or (
                (old := store.facts(workspace_id, name)) and old["source"] != source):   # a table from elsewhere stays
            number += 1
            name = f"{wanted[:55]}_{number}"
        written.append(store.save(workspace_id, name, table, source))
    if not written:
        raise DataError("The file has no rows.")
    for name in store.names(workspace_id):   # sheets that an earlier version of the file had
        meta = (store.facts(workspace_id, name) or {}).get("meta", {})
        if meta.get("file") == filename and "made_from" not in meta and name not in {d.name for d in written}:
            store.remove(workspace_id, name)
    result: dict[str, Any] = {"file": filename, "datasets": [d.name for d in written], "workbook": None}
    if data.startswith(b"PK"):
        if reason := why_not_open(data):
            result["workbook_note"] = f"The file itself cannot be opened as a workbook here, because {reason}. " \
                                      "Its tables can be used, also for a new workbook."
        else:
            with _BOOKS_LOCK:
                result["workbook"] = _keep_book(workspace_id, book_name, data)
    return {**result, "tables": [describe(d) for d in written]}


def _name_of(text: str) -> str:
    return re.sub(r"[^\w-]+", "_", text.strip().lower()).strip("_")[:60]


@_answers
def open_workbook(workspace_id: str, name: str) -> dict[str, Any]:
    """Open a workbook that was made earlier in this conversation.

    Args:
        workspace_id: The conversation.
        name:         Its file name.
    """
    from ..excel.runtime import EXCEL_LOCK

    path = _book_path(workspace_id, name)
    if not path.is_file():
        books = sorted(p.name for p in path.parent.glob("*.xlsx")) if path.parent.is_dir() else []
        raise DataError(f"There is no such workbook. Available: {', '.join(books) or 'none'}.")
    with EXCEL_LOCK:
        return _open_book(workspace_id, path)


@_answers
def download_workbook(workspace_id: str, name: str) -> dict[str, Any]:
    """Return a workbook as a file. For the application, not for a model.

    Args:
        workspace_id: The conversation.
        name:         Its file name.
    """
    from ..excel.runtime import EXCEL_LOCK, get_session_manager

    path = _book_path(workspace_id, name)
    if not path.is_file():
        raise DataError("There is no such workbook.")
    with EXCEL_LOCK:
        workbook_id, manager = f"{workspace_id}/{path.name}", get_session_manager()
        if manager.is_open(workbook_id):
            manager.get_engine(workbook_id).save()
        return {"workbook": path.name, "content": base64.b64encode(path.read_bytes()).decode(),
                "saved_at": datetime.now().isoformat(timespec="seconds")}


def register_data_tools(mcp: FastMCP) -> None:
    for tool in (fetch_dataset, save_dataset, list_datasets, read_dataset, summarise_dataset, series_statistics,
                 draw_chart, create_workbook, open_workbook, download_workbook,
                 import_file):
        mcp.tool()(tool)
