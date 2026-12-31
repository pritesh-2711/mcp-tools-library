"""Launches and manages a headless LibreOffice process for UNO automation.

Each managed process gets its own `-env:UserInstallation` profile directory so multiple
concurrent soffice instances (one per live workbook session, per
`server.tools.excel.engine.session_manager.WorkbookSessionManager`) never contend for
the same LibreOffice user profile lock.
"""

from __future__ import annotations

import shutil
import socket
import subprocess
import sys
import time
from dataclasses import dataclass
from pathlib import Path

_SYSTEM_UNO_PATH = "/usr/lib/python3/dist-packages"


def ensure_uno_importable() -> None:
    """Make the system `uno`/`unohelper` bridge importable from this interpreter.

    The UNO Python bridge ships as part of the LibreOffice/system Python install, not
    as a pip package, so a plain venv can't `pip install` it. It only needs the system
    site-packages directory added to `sys.path` once per process.
    """
    try:
        import uno  # noqa: F401

        return
    except ImportError:
        pass
    if _SYSTEM_UNO_PATH not in sys.path:
        sys.path.append(_SYSTEM_UNO_PATH)
    import uno  # noqa: F401  (raises ImportError with a clear traceback if still missing)


def _free_tcp_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("localhost", 0))
        return s.getsockname()[1]


@dataclass
class SofficeHandle:
    process: subprocess.Popen
    port: int
    user_installation_dir: Path

    def is_running(self) -> bool:
        return self.process.poll() is None

    def terminate(self, timeout: float = 10.0) -> None:
        if self.is_running():
            self.process.terminate()
            try:
                self.process.wait(timeout=timeout)
            except subprocess.TimeoutExpired:
                self.process.kill()
                self.process.wait(timeout=timeout)
        shutil.rmtree(self.user_installation_dir, ignore_errors=True)


def start_soffice(
    profile_root: Path, *, binary: str = "soffice", startup_timeout: float = 30.0
) -> SofficeHandle:
    """Start a headless soffice instance listening on a fresh local UNO socket."""
    ensure_uno_importable()
    port = _free_tcp_port()
    # Must be absolute: a relative profile_root (e.g. the default
    # "excel_storage_root" setting, ".mcp-data/excel") produces a malformed
    # "file://" URI below - LibreOffice doesn't error on this, it just hangs
    # forever during startup without ever opening its listening socket
    # (confirmed empirically: process stays alive the whole time, no crash,
    # no log output, socket never opens - this cost real debugging time
    # because every ad-hoc test happened to use an already-absolute path).
    profile_root = profile_root.resolve()
    profile_root.mkdir(parents=True, exist_ok=True)
    user_installation_dir = profile_root / f"soffice-profile-{port}"
    user_installation_dir.mkdir(parents=True, exist_ok=True)

    accept = f"socket,host=localhost,port={port};urp;"
    args = [
        binary,
        "--headless",
        "--invisible",
        "--nocrashreport",
        "--nodefault",
        "--norestore",
        "--nologo",
        "--nofirststartwizard",
        f"-env:UserInstallation=file://{user_installation_dir}",
        f"--accept={accept}",
    ]
    process = subprocess.Popen(args, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    handle = SofficeHandle(process=process, port=port, user_installation_dir=user_installation_dir)
    _wait_for_socket("localhost", port, startup_timeout, handle)
    return handle


def _wait_for_socket(host: str, port: int, timeout: float, handle: SofficeHandle) -> None:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if not handle.is_running():
            raise RuntimeError("soffice process exited before it started listening.")
        try:
            with socket.create_connection((host, port), timeout=1.0):
                return
        except OSError:
            time.sleep(0.3)
    handle.terminate()
    raise TimeoutError(f"soffice did not start listening on {host}:{port} within {timeout}s.")
