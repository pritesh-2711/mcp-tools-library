"""The tables and workbooks of one conversation, in a folder of its own.

The caller names the folder (workspace_id). An application must set it itself and
never let a model choose it: that is what keeps the data of two users apart.
"""

from __future__ import annotations

import csv
import json
import re
import shutil
import threading
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from .reading import DataError, Table, to_number

_WORKSPACE = re.compile(r"[A-Za-z0-9_-]{1,80}")
_KEEP_DAYS = 14
_MARK = ".workspace"       # only folders with this file are ever deleted


@dataclass
class Dataset:
    """A saved table."""

    name: str
    source: str
    table: Table

    def index(self, column: str) -> int:
        """Where a column is; upper and lower case do not matter."""
        names = [c.lower() for c in self.table.columns]
        if column.lower() not in names:
            raise DataError(f'"{self.name}" has no column "{column}". Its columns: {", ".join(self.table.columns)}.')
        return names.index(column.lower())


def _safe_name(name: str) -> str:
    text = re.sub(r"[^\w-]+", "_", name.strip().lower()).strip("_")[:60]
    if not text:
        raise DataError("Give the dataset a name.")
    return text


class DataStore:
    """Saves tables as CSV with a JSON file beside it.

    Args:
        root: Holds one folder per workspace.
    """

    def __init__(self, root: Path) -> None:
        self._root = Path(root).resolve()
        self._lock = threading.Lock()

    def folder(self, workspace_id: str) -> Path:
        """The folder of a workspace; it is created if needed."""
        if not _WORKSPACE.fullmatch(workspace_id):
            raise DataError("Invalid workspace.")
        folder = self._root / workspace_id
        with self._lock:
            if not folder.is_dir():
                self._forget_old()
                folder.mkdir(parents=True)
            (folder / _MARK).touch()
        return folder

    def _forget_old(self) -> None:
        if not self._root.is_dir():
            return
        limit = time.time() - _KEEP_DAYS * 86400
        for folder in self._root.iterdir():
            mark = folder / _MARK
            if not folder.is_symlink() and mark.is_file() and mark.stat().st_mtime < limit:
                shutil.rmtree(folder, ignore_errors=True)

    def save(self, workspace_id: str, name: str, table: Table, source: str) -> Dataset:
        """Save a table. One with the same name is replaced."""
        name, folder = _safe_name(name), self.folder(workspace_id)
        numbers = [all(r[i] is None or isinstance(r[i], (int, float)) for r in table.rows)
                   for i in range(len(table.columns))]
        with self._lock:
            with (folder / f"{name}.csv").open("w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow(table.columns)
                writer.writerows(table.rows)
            (folder / f"{name}.json").write_text(json.dumps({
                "source": source, "meta": table.meta, "notes": table.notes, "numbers": numbers,
            }, ensure_ascii=False, default=str), encoding="utf-8")
        return Dataset(name, source, table)

    def load(self, workspace_id: str, name: str) -> Dataset:
        """Read a table.

        Raises:
            DataError: If there is none with this name.
        """
        safe, folder = _safe_name(name), self.folder(workspace_id)
        path = folder / f"{safe}.csv"
        if not path.is_file():
            raise DataError(f'There is no dataset "{name}". Available: {", ".join(self.names(workspace_id)) or "none"}.')
        with self._lock:
            facts = json.loads((folder / f"{safe}.json").read_text(encoding="utf-8"))
            with path.open(newline="", encoding="utf-8") as f:
                columns, *rows = list(csv.reader(f))
        numbers = facts["numbers"]
        typed: list[list[Any]] = [
            [None if v == "" else to_number(v) if numbers[i] else v for i, v in enumerate(row)] for row in rows]
        return Dataset(safe, facts["source"], Table(columns, typed, facts["meta"], facts["notes"]))

    def facts(self, workspace_id: str, name: str) -> dict[str, Any] | None:
        """Source, meta and notes of a table without its rows, or None if there is no such table."""
        path = self.folder(workspace_id) / f"{_safe_name(name)}.json"
        return json.loads(path.read_text(encoding="utf-8")) if path.is_file() else None

    def remove(self, workspace_id: str, name: str) -> None:
        for suffix in ("csv", "json"):
            (self.folder(workspace_id) / f"{_safe_name(name)}.{suffix}").unlink(missing_ok=True)

    def csv_path(self, workspace_id: str, name: str) -> Path:
        self.load(workspace_id, name)
        return self.folder(workspace_id) / f"{_safe_name(name)}.csv"

    def names(self, workspace_id: str) -> list[str]:
        return sorted(p.stem for p in self.folder(workspace_id).glob("*.csv"))
