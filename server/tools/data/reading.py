"""Downloads a file and finds the table in it: CSV and other delimited text, JSON, Excel, HTML."""

from __future__ import annotations

import csv
import io
import ipaddress
import json
import re
import socket
import zipfile
from collections import Counter
from collections.abc import Callable
from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Any
from urllib.parse import urljoin, urlsplit

import httpx

MAX_BYTES = 40 * 1024 * 1024
MAX_UNPACKED_BYTES = 300 * 1024 * 1024   # of an Excel file
MAX_CELLS = 1_500_000
_TIMEOUT_S = 60
_MAX_REDIRECTS = 5
_MAX_META = 20
_HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; mcp-tools-library)", "Accept": "*/*"}
_DATE_FORMATS = ("%Y-%m-%d", "%d-%m-%Y", "%d-%b-%Y", "%d/%m/%Y", "%m/%d/%Y", "%d %b %Y", "%d %B %Y", "%b %d, %Y",
                 "%B %d, %Y", "%d.%m.%Y", "%Y/%m/%d", "%Y-%m", "%b %Y", "%b-%Y")
_EMPTY = {"", "-", "--", "na", "n/a", "n.a.", "nan", "null", "none"}


class DataError(Exception):
    """The data cannot be used. The message is for the caller."""


@dataclass
class Table:
    """Columns and rows. Values are numbers, text, or None; days are ISO text."""

    columns: list[str]
    rows: list[list[Any]]
    meta: dict[str, Any] = field(default_factory=dict)   # what the file says about the table
    notes: list[str] = field(default_factory=list)


def _check_address(url: str) -> None:
    """Only public web addresses: the server must not be used to look into the local network."""
    parts = urlsplit(url)
    if parts.scheme not in ("http", "https") or not parts.hostname:
        raise DataError("Give a complete address that begins with https://.")
    try:
        found = socket.getaddrinfo(parts.hostname, parts.port or 443, proto=socket.IPPROTO_TCP)
    except (OSError, UnicodeError):
        raise DataError(f"The address {parts.hostname} does not exist.") from None
    if any(not ipaddress.ip_address(f[4][0].split("%")[0]).is_global for f in found):
        raise DataError("Addresses of the local network cannot be opened.")


def download(url: str) -> bytes:
    """Load a public file.

    Raises:
        DataError: If it cannot be loaded or is too large.
    """
    try:
        with httpx.Client(timeout=_TIMEOUT_S, headers=_HEADERS) as client:
            for _ in range(_MAX_REDIRECTS + 1):
                _check_address(url)
                with client.stream("GET", url) as response:
                    if response.is_redirect:
                        url = urljoin(url, response.headers.get("location", ""))
                        continue
                    if response.status_code >= 400:
                        raise DataError(f"The server answered with HTTP {response.status_code}.")
                    content = bytearray()
                    for part in response.iter_bytes():
                        content += part
                        if len(content) > MAX_BYTES:
                            raise DataError(f"The file is larger than {MAX_BYTES // 2**20} MB.")
                    return bytes(content)
    except httpx.HTTPError as exc:
        raise DataError(f"The file could not be loaded: {type(exc).__name__}.") from exc
    raise DataError("Too many redirects.")


# ── From bytes to a table ────────────────────────────────────────────────────

def read_table(content: bytes) -> Table:
    """Find the table in a file.

    Raises:
        DataError: If there is none.
    """
    if content.startswith(b"%PDF"):
        raise DataError("This is a PDF. Look for the same data as CSV, Excel or JSON.")
    if content.startswith(b"\xd0\xcf\x11\xe0"):
        raise DataError("This is an old Excel file (.xls) or it has a password. Save it as .xlsx without a password.")
    if content.startswith(b"PK"):
        table = _from_excel(content)
    else:
        text = _decode(content)
        start = text.lstrip()[:1]
        if start in ("{", "["):
            table = _from_json(text)
        elif start == "<" and re.search(r"<table[\s>]", text, re.IGNORECASE):
            table = _from_html(text)
        elif start == "<":
            raise DataError("This is a web page without a table. Look for a file or an API with the data.")
        else:
            table = _from_text(text)
    table.columns = _unique(table.columns)
    _set_types(table)
    if not table.rows:
        raise DataError("The table has no rows.")
    return table


def _decode(content: bytes) -> str:
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            return content.decode(encoding)
        except UnicodeDecodeError:
            continue
    return content.decode("latin-1")


def _unique(names: list[Any]) -> list[str]:
    seen: Counter[str] = Counter()
    result = []
    for i, name in enumerate(names, 1):
        text = " ".join(str(name if name is not None else "").split()) or f"column {i}"
        seen[text] += 1
        result.append(text if seen[text] == 1 else f"{text} {seen[text]}")
    return result


def _from_text(text: str) -> Table:
    """Delimited text. Titles and empty lines between the rows are left out, as in the price list of AMFI."""
    lines = [line for line in text.splitlines() if line.strip()]
    sample = lines[:200]

    def width(delimiter: str) -> tuple[int, int]:
        counts = Counter(len(next(csv.reader([line], delimiter=delimiter), [])) for line in sample)
        fields, times = max(((f, n) for f, n in counts.items() if f > 1), key=lambda x: (x[1], x[0]), default=(1, 0))
        return times, fields

    delimiter = max((",", ";", "\t", "|"), key=width)
    fields = width(delimiter)[1]
    if fields < 2:
        raise DataError("No table was found in this text.")
    parsed = [row for row in csv.reader(io.StringIO("\n".join(lines)), delimiter=delimiter) if row]
    rows = [row for row in parsed if len(row) == fields]
    table = Table(rows[0], rows[1:])
    if skipped := len(parsed) - len(rows):
        table.notes.append(f"{skipped} lines with another number of fields were left out (titles, comments).")
    return table


def _sheets(content: bytes) -> dict[str, list[list[Any]]]:
    """The filled rows of every sheet. Formulas count with the result that was saved in the file."""
    import openpyxl

    try:
        with zipfile.ZipFile(io.BytesIO(content)) as package:
            if sum(f.file_size for f in package.infolist()) > MAX_UNPACKED_BYTES:
                raise DataError("The Excel file is too large when it is unpacked.")
        book = openpyxl.load_workbook(io.BytesIO(content), read_only=True, data_only=True)
        sheets: dict[str, list[list[Any]]] = {}
        cells = 0
        for sheet in book.worksheets:
            sheet.reset_dimensions()   # some programs write a wrong size, and rows would be missing
            rows = sheets[sheet.title] = []
            for row in sheet.iter_rows(values_only=True):
                values = list(row)
                while values and values[-1] is None:
                    values.pop()
                if values:
                    rows.append(values)
                    cells += len(values)
                    if cells > MAX_CELLS:
                        raise DataError(f"The Excel file has more than {MAX_CELLS:,} cells.")
        return sheets
    except DataError:
        raise
    except Exception as exc:
        raise DataError("The Excel file cannot be read.") from exc


def _sheet_table(rows: list[list[Any]]) -> Table | None:
    """The table of a sheet, or None if there is none."""
    if len(rows) < 2:
        return None
    # The header is the first row that is as full as most rows; above it are titles
    counts = Counter(sum(v is not None for v in r) for r in rows)
    usual = max(counts, key=lambda n: (counts[n], n))
    head = next((i for i, r in enumerate(rows[:30]) if sum(v is not None for v in r) >= usual), 0)
    body = rows[head + 1:]
    if not body:
        return None
    width = max(len(r) for r in rows[head:])
    full = [r + [None] * (width - len(r)) for r in rows[head:]]
    used = [i for i in range(width) if any(r[i] is not None for r in full)]
    table = Table([str(full[0][i]) if full[0][i] is not None else "" for i in used],
                  [[r[i] for i in used] for r in full[1:]])
    if head:
        table.notes.append("Above the table: " + " | ".join(
            " ".join(str(v) for v in r if v is not None) for r in rows[:head])[:300])
    empty = [name for i, name in enumerate(table.columns) if name and all(r[i] is None for r in table.rows)]
    if empty:
        table.notes.append(f"No values in: {', '.join(empty)}. If these are formulas, their results were not saved "
                           "in the file; the workbook itself has them.")
    return table


def _from_excel(content: bytes) -> Table:
    sheets = _sheets(content)
    name = max(sheets, key=lambda s: len(sheets[s]), default="")
    table = _sheet_table(sheets.get(name, []))
    if table is None:
        raise DataError("The Excel file has no table.")
    table.notes.append(f'Sheet "{name}"' + (f"; other sheets: {', '.join(s for s in sheets if s != name)}"
                                            if len(sheets) > 1 else ""))
    return table


def read_tables(content: bytes) -> dict[str, Table]:
    """Every table of a file: one per sheet of an Excel file, otherwise one with the name "".

    Raises:
        DataError: If there is none.
    """
    if not content.startswith(b"PK"):
        return {"": read_table(content)}
    tables = {name: table for name, rows in _sheets(content).items() if (table := _sheet_table(rows)) is not None}
    if not tables:
        raise DataError("The Excel file has no table.")
    for table in tables.values():
        table.columns = _unique(table.columns)
        _set_types(table)
    return tables


def why_not_open(content: bytes) -> str | None:
    """Why LibreOffice must not open this Excel file: opening it could load other files or addresses."""
    with zipfile.ZipFile(io.BytesIO(content)) as package:
        for name in package.namelist():
            if name.endswith(".rels"):
                for relation in re.findall(rb"<[^<>]*Relationship\s[^<>]*>", package.read(name)):
                    if re.search(rb"""TargetMode\s*=\s*["']External""", relation) and b"/hyperlink" not in relation:
                        return "it has links to other files"
            elif re.search(r"vbaProject|activeX|embeddings/|connections\.xml", name):
                return "it has macros, embedded objects or data connections"
            elif name.startswith("xl/") and name.endswith(".xml"):
                if re.search(rb"WEBSERVICE|\bDDE\s*\(|\bRTD\s*\(|ddeLink|file:/", package.read(name), re.IGNORECASE):
                    return "it has formulas that load data from elsewhere"
    return None


def _from_html(text: str) -> Table:
    from bs4 import BeautifulSoup

    best: list[list[str]] = []
    for element in BeautifulSoup(text, "html.parser").find_all("table"):
        rows = [[c.get_text(" ", strip=True) for c in tr.find_all(["th", "td"])] for tr in element.find_all("tr")]
        width = Counter(len(r) for r in rows if len(r) > 1).most_common(1)
        rows = [r for r in rows if width and len(r) == width[0][0]]
        best = max(best, rows, key=len)
    if len(best) < 2:
        raise DataError("The tables of this page are empty; the page probably loads them later. Look for a file or API.")
    return Table(best[0], best[1:])


def _flat(record: dict, prefix: str = "") -> dict[str, Any]:
    flat: dict[str, Any] = {}
    for key, value in record.items():
        if isinstance(value, dict):
            flat |= _flat(value, f"{prefix}{key}.")
        else:
            flat[prefix + str(key)] = json.dumps(value) if isinstance(value, list) else value
    return flat


def _from_json(text: str) -> Table:
    try:
        data = json.loads(text)
    except ValueError as exc:
        raise DataError("The file looks like JSON but cannot be read.") from exc
    tables: list[Table] = []
    meta: dict[str, Any] = {}

    def visit(value: Any, name: str) -> None:
        if isinstance(value, list):
            records = [v for v in value if isinstance(v, dict)]
            if records and len(records) == len(value) and not any(_is_columns(r) for r in records):
                flat = [_flat(r) for r in records]
                columns = list(dict.fromkeys(k for r in flat for k in r))
                tables.append(Table(columns, [[r.get(c) for c in columns] for r in flat]))
            elif len(value) > 1 and all(isinstance(v, list) and len(v) == len(value[0]) for v in value):
                has_head = all(isinstance(v, str) for v in value[0])
                tables.append(Table(value[0] if has_head else [""] * len(value[0]), value[has_head:]))
            else:
                for v in value:
                    visit(v, name)
        elif isinstance(value, dict):
            if _is_columns(value):
                lists = {k: v for k, v in value.items() if isinstance(v, list)}
                tables.append(Table(list(lists), [list(row) for row in zip(*lists.values())]))
                return
            inner = list(value.values())
            if len(inner) > 2 and all(isinstance(v, dict) for v in inner):  # {"2024-01-02": {"INR": 83.3}, ...}
                flat = [{"key": k, **_flat(v)} for k, v in value.items()]
                columns = list(dict.fromkeys(k for r in flat for k in r))
                tables.append(Table(columns, [[r.get(c) for c in columns] for r in flat]))
                return
            for k, v in value.items():
                if isinstance(v, (dict, list)):
                    visit(v, str(k))
                elif v is not None and len(meta) < _MAX_META:
                    meta[str(k)] = v

    visit(data, "")
    if not tables:
        raise DataError("The JSON has no table in it. Its beginning: " + text[:300])
    table = max(tables, key=lambda t: len(t.rows))
    table.meta = meta
    return table


def _is_columns(value: dict) -> bool:
    """{"time": [...], "temperature": [...]}: every list is a column."""
    lengths = {len(v) for v in value.values() if isinstance(v, list) and not any(isinstance(x, (dict, list)) for x in v)}
    return sum(isinstance(v, list) for v in value.values()) > 1 and len(lengths) == 1 and lengths.pop() > 1


# ── Types ────────────────────────────────────────────────────────────────────

_THOUSANDS = re.compile(r"[-+]?\d{1,3}(?:,\d{2,3})*,\d{3}(?:\.\d+)?")        # 1,234.50 and 1,23,456
_DECIMAL_COMMA = re.compile(r"[-+]?(?:\d+|\d{1,3}(?:\.\d{3})+),\d+")         # 3,5 and 1.234,50
_CODE = re.compile(r"0\d+|\d{16,}")                                          # 00123, card and account numbers


def _decimal_comma(values: list[str]) -> bool:
    """Does this column write 3,5 for three and a half?"""
    commas = [v for v in values if "," in v]
    return any(not _THOUSANDS.fullmatch(v) for v in commas) and all(_DECIMAL_COMMA.fullmatch(v) for v in commas)


def to_number(value: Any) -> float | int | None:
    """Read "1,234.50", "12%" or "₹ 5"; None if it is no number."""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return value if value == value else None
    text = re.sub(r"^(?:₹|Rs\.?|INR|\$|€|£)\s*|\s*%$", "", str(value).strip())
    if "," in text:
        if not _THOUSANDS.fullmatch(text):
            return None
        text = text.replace(",", "")
    try:
        number = float(text)
    except ValueError:
        return None
    if number != number or number in (float("inf"), float("-inf")):
        return None
    return int(number) if re.fullmatch(r"-?\d{1,15}", text) else number


def _day_reader(values: list[str]) -> Callable[[str], str] | None:
    """How to read this column as days, if it has days."""
    if sum(bool(re.match(r"\d{4}-\d\d-\d\d[T ]", v)) for v in values) >= 0.9 * len(values):
        return lambda v: v[:10]
    best, hits = "", 0
    for pattern in _DATE_FORMATS:
        n = 0
        for v in values:
            try:
                datetime.strptime(v, pattern)
                n += 1
            except ValueError:
                pass
        if n > hits:   # day/month comes before month/day, so it wins if both fit
            best, hits = pattern, n
    return (lambda v: datetime.strptime(v, best).date().isoformat()) if hits >= 0.9 * len(values) else None


def _either_way(values: list[str]) -> bool:
    """Do all these days also make sense with day and month exchanged?"""
    parts = [v.split("/") for v in values if v.count("/") == 2]
    return bool(parts) and all(p[0].isdigit() and int(p[0]) <= 12 and p[1].isdigit() and int(p[1]) <= 12 for p in parts)


def _set_types(table: Table) -> None:
    """Numbers become numbers and days ISO text, column by column."""
    width = len(table.columns)
    table.rows = [(r + [None] * width)[:width] for r in table.rows]
    for i, name in enumerate(table.columns):
        column = [r[i] for r in table.rows]
        if any(isinstance(v, datetime) and (v.hour or v.minute or v.second) for v in column) or any(
                isinstance(v, str) and re.match(r"\d{4}-\d\d-\d\d[T ](?!00:00)\d\d:", v) for v in column[:500]):
            table.notes.append(f'"{name}" has times of day in the file; only the days are kept here.')
        column = [v.date().isoformat() if isinstance(v, datetime) else v.isoformat() if isinstance(v, date)
                  else str(v).upper() if isinstance(v, bool)
                  else v if v is None or isinstance(v, (int, float, str)) else str(v) for v in column]
        column = [None if v is None or isinstance(v, str) and v.strip().lower() in _EMPTY
                  else v.strip() if isinstance(v, str) else v for v in column]
        filled = [v for v in column if v is not None]
        texts = [v for v in filled if isinstance(v, str)]
        if filled and len(texts) == len(filled) and (read := _day_reader(texts[:500])):
            def day(v: Any, read: Callable[[str], str] = read) -> str | None:
                try:
                    return None if v is None else read(v)
                except ValueError:
                    return None
            if any("/" in v for v in texts) and _either_way(texts):
                table.notes.append(f'The days of "{name}" could be day/month or month/day; they were read as day/month.')
            column = [day(v) for v in column]
        elif any(_CODE.fullmatch(v) for v in texts):
            column = [None if v is None else str(v) for v in column]   # a code, not an amount
        elif texts and _decimal_comma(texts) and len(texts) == len(filled):
            table.notes.append(f'"{name}" was read with a decimal comma.')
            column = [None if v is None else to_number(v.replace(".", "").replace(",", ".")) for v in column]
        elif texts and sum(to_number(v) is not None for v in filled) >= 0.9 * len(filled):
            lost = sum(v is not None and to_number(v) is None for v in column)
            if lost:
                table.notes.append(f'{lost} values of "{name}" are no numbers and are empty now.')
            column = [to_number(v) for v in column]
        for row, value in zip(table.rows, column):
            row[i] = value
