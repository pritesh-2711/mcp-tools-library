"""Tests for soffice_process.start_soffice - specifically the relative-path
regression: every existing fixture-based test passes an already-absolute
profile_root (pytest's tmp_path is always absolute), so a relative path never
got exercised until it hit the real server (whose default
excel_storage_root=".mcp-data/excel" IS relative) and hung indefinitely with
no error - LibreOffice doesn't reject a malformed "file://" URI, it just never
finishes starting up. Confirmed with a live 30s hang before this was fixed.
"""

from __future__ import annotations

import os

from server.tools.excel.engine.soffice_process import start_soffice


def test_start_soffice_with_relative_profile_root(tmp_path, monkeypatch):
    """The regression case: a relative Path, resolved against cwd - exactly
    what settings.excel_storage_root's default (".mcp-data/excel") produces."""
    monkeypatch.chdir(tmp_path)
    relative_root = os.path.relpath(tmp_path / "profiles", tmp_path)  # == "profiles"

    handle = start_soffice(type(tmp_path)(relative_root), startup_timeout=30.0)
    try:
        assert handle.is_running()
        assert handle.user_installation_dir.is_absolute()
    finally:
        handle.terminate()


def test_start_soffice_with_absolute_profile_root(tmp_path):
    handle = start_soffice(tmp_path / "profiles", startup_timeout=30.0)
    try:
        assert handle.is_running()
    finally:
        handle.terminate()
