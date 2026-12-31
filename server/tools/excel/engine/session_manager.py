"""Owns the mapping from a caller-supplied `workbook_id` to a live LibreOffice session.

This is what keeps Excel tools "stateless" from the caller's point of view (see
plan.md section 3): every tool call passes a `workbook_id` string; this manager
resolves it to a real live session, evicts idle sessions, and checkpoints versions —
so the whole live-editing lifecycle stays inside one component instead of leaking
engine/process state to whoever calls the tools.
"""

from __future__ import annotations

import threading
import time
from dataclasses import dataclass, field
from pathlib import Path

from .base import ExcelEngineError
from .soffice_process import start_soffice
from .uno_engine import LibreOfficeUnoEngine


@dataclass
class _Session:
    engine: LibreOfficeUnoEngine
    file_path: Path
    versions_dir: Path
    last_used: float
    version_no: int = 0
    lock: threading.RLock = field(default_factory=threading.RLock)


class WorkbookSessionManager:
    """workbook_id -> live LibreOffice session, with idle eviction + version checkpoints."""

    def __init__(
        self,
        *,
        profile_root: Path,
        idle_timeout_seconds: float = 900,
        soffice_binary: str = "soffice",
    ) -> None:
        self._profile_root = profile_root
        self._idle_timeout = idle_timeout_seconds
        self._soffice_binary = soffice_binary
        self._sessions: dict[str, _Session] = {}
        self._lock = threading.RLock()

    def open(self, workbook_id: str, file_path: str | Path) -> None:
        """Open (or reuse) a workbook under the given id. Idempotent if already open."""
        with self._lock:
            self.evict_idle()
            if workbook_id in self._sessions:
                self._sessions[workbook_id].last_used = time.monotonic()
                return
            resolved_path = Path(file_path).resolve()
            soffice = start_soffice(self._profile_root, binary=self._soffice_binary)
            engine = LibreOfficeUnoEngine(soffice)
            engine.open(str(resolved_path))
            versions_dir = resolved_path.parent / "versions"
            versions_dir.mkdir(parents=True, exist_ok=True)
            self._sessions[workbook_id] = _Session(
                engine=engine,
                file_path=resolved_path,
                versions_dir=versions_dir,
                last_used=time.monotonic(),
            )

    def is_open(self, workbook_id: str) -> bool:
        with self._lock:
            return workbook_id in self._sessions

    def get_engine(self, workbook_id: str) -> LibreOfficeUnoEngine:
        with self._lock:
            session = self._sessions.get(workbook_id)
            if session is None:
                raise ExcelEngineError(
                    f"No open session for workbook_id={workbook_id!r}. Call open() first."
                )
            session.last_used = time.monotonic()
            return session.engine

    def checkpoint(self, workbook_id: str) -> Path:
        """Save the live workbook and copy it to versions/vN.xlsx, returning that path."""
        with self._lock:
            session = self._sessions.get(workbook_id)
            if session is None:
                raise ExcelEngineError(f"No open session for workbook_id={workbook_id!r}.")
        with session.lock:
            session.engine.save()
            session.version_no += 1
            version_path = session.versions_dir / f"{session.file_path.stem}.v{session.version_no}.xlsx"
            session.engine.save_copy_as(str(version_path))
            session.last_used = time.monotonic()
            return version_path

    def close(self, workbook_id: str, *, save: bool = True) -> None:
        with self._lock:
            session = self._sessions.pop(workbook_id, None)
        if session is None:
            return
        with session.lock:
            if save:
                session.engine.save()
            session.engine.close()
            session.engine.terminate_process()

    def evict_idle(self) -> list[str]:
        """Close sessions idle longer than the configured timeout. Returns evicted ids."""
        now = time.monotonic()
        evicted = []
        with self._lock:
            idle_ids = [
                wid for wid, s in self._sessions.items() if now - s.last_used > self._idle_timeout
            ]
        for workbook_id in idle_ids:
            self.close(workbook_id, save=True)
            evicted.append(workbook_id)
        return evicted

    def close_all(self, *, save: bool = False) -> None:
        with self._lock:
            workbook_ids = list(self._sessions.keys())
        for workbook_id in workbook_ids:
            self.close(workbook_id, save=save)
