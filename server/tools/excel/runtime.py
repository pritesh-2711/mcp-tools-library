"""Owns the process-wide WorkbookSessionManager singleton for the Excel tools.

This MCP server process is exactly what plan.md's architecture calls for: the one
place that resolves a caller-supplied `workbook_id` to a live LibreOffice session,
keeping every Excel tool "stateless" from the caller's point of view (see the
excel-analytics sandbox's plan.md, section 3). Lazily constructed from
`server.config.settings` on first use so no explicit startup wiring is needed.
"""

from __future__ import annotations

import atexit
import threading
from pathlib import Path

from ...config import settings
from .engine.session_manager import WorkbookSessionManager
from .engine.uno_engine import LibreOfficeUnoEngine

_manager: WorkbookSessionManager | None = None

# Tools run in threads, and LibreOffice must not get two orders at the same time.
EXCEL_LOCK = threading.RLock()


def get_session_manager() -> WorkbookSessionManager:
    global _manager
    if _manager is None:
        _manager = WorkbookSessionManager(
            profile_root=Path(settings.excel_storage_root) / ".soffice-profiles",
            idle_timeout_seconds=settings.excel_session_idle_timeout_seconds,
            soffice_binary=settings.excel_soffice_binary,
        )
        atexit.register(_manager.close_all, save=True)  # or LibreOffice stays when the server stops
    return _manager


def get_engine(workbook_id: str) -> LibreOfficeUnoEngine:
    return get_session_manager().get_engine(workbook_id)


def set_session_manager(manager: WorkbookSessionManager) -> None:
    """Override the singleton - used by tests to inject an isolated manager."""
    global _manager
    _manager = manager
