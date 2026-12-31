"""Shared pytest fixtures for live-engine integration tests.

Each test gets its own workbook_id + soffice process (via WorkbookSessionManager),
so tests stay fully isolated from each other even though real headless
LibreOffice processes are slower to start than a fake would be.
"""

from __future__ import annotations

import shutil
import uuid
from pathlib import Path

import pytest

from server.tools.excel.engine.session_manager import WorkbookSessionManager
from server.tools.excel import runtime as tool_runtime

FIXTURES_DIR = Path(__file__).parent / "fixtures"


@pytest.fixture(scope="session")
def session_manager(tmp_path_factory):
    profile_root = tmp_path_factory.mktemp("soffice-profiles")
    manager = WorkbookSessionManager(profile_root=profile_root, idle_timeout_seconds=3600)
    tool_runtime.set_session_manager(manager)
    yield manager
    manager.close_all()


@pytest.fixture
def open_fixture(session_manager, tmp_path):
    """Returns a function(fixture_filename) -> (workbook_id, engine, live_path),
    opening a fresh copy of the named fixture under a unique workbook_id. Closes
    every workbook it opened (without saving) at the end of the test.
    """
    opened_ids: list[str] = []

    def _open(fixture_filename: str):
        workbook_id = f"test-{uuid.uuid4().hex[:8]}"
        live_path = tmp_path / f"{workbook_id}.xlsx"
        shutil.copy(FIXTURES_DIR / fixture_filename, live_path)
        session_manager.open(workbook_id, live_path)
        opened_ids.append(workbook_id)
        return workbook_id, session_manager.get_engine(workbook_id), live_path

    yield _open

    for workbook_id in opened_ids:
        session_manager.close(workbook_id, save=False)
