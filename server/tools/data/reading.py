"""Downloads a file and finds the table in it: CSV and other delimited text, JSON, Excel, HTML."""

from __future__ import annotations

import csv
import io
import ipaddress
import json
import re
import socket
from collections import Counter
from collections.abc import Callable
from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Any
from urllib.parse import urljoin, urlsplit

import httpx

MAX_BYTES = 40 * 1024 * 1024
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


def _from_excel(content: bytes) -> Table:
    import openpyxl

    try:
        book = openpyxl.load_workbook(io.BytesIO(content), read_only=True, data_only=True)
    except Exception as exc:
        raise DataError("The Excel file cannot be read.") from exc
    sheets = {sheet.title: [list(r) for r in sheet.iter_rows(values_only=True) if any(v is not None for v in r)]
              for sheet in book.worksheets}
    name, rows = max(sheets.items(), key=lambda s: len(s[1]))
    if len(rows) < 2:
        raise DataError("The Excel file has no table.")
    # The header is the first row that is as full as most rows; above it are titles
    usual = Counter(sum(v is not None for v in r) for r in rows).most_common(1)[0][0]
    head = next((i for i, r in enumerate(rows[:30]) if sum(v is not None for v in r) >= usual), 0)
    table = Table([str(v) if v is not None else "" for v in rows[head]], rows[head + 1:])
    table.notes.append(f'Sheet "{name}"' + (f"; other sheets: {', '.join(s for s in sheets if s != name)}"
                                            if len(sheets) > 1 else ""))
    return table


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

def to_number(value: Any) -> float | int | None:
    """Read "1,234.50", "12%" or "₹ 5"; None if it is no number."""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return value if value == value else None
    text = re.sub(r"^(?:₹|Rs\.?|INR|\$|€|£)\s*|\s*%$|(?<=\d),(?=\d)", "", str(value).strip())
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


def _set_types(table: Table) -> None:
    """Numbers become numbers and days ISO text, column by column."""
    width = len(table.columns)
    table.rows = [(r + [None] * width)[:width] for r in table.rows]
    for i, name in enumerate(table.columns):
        column = [r[i] for r in table.rows]
        column = [v.date().isoformat() if isinstance(v, datetime) else v.isoformat() if isinstance(v, date) else v
                  for v in column]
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
            column = [day(v) for v in column]
        elif texts and sum(to_number(v) is not None for v in filled) >= 0.9 * len(filled):
            lost = sum(v is not None and to_number(v) is None for v in column)
            if lost:
                table.notes.append(f'{lost} values of "{name}" are no numbers and are empty now.')
            column = [to_number(v) for v in column]
        for row, value in zip(table.rows, column):
            row[i] = value
