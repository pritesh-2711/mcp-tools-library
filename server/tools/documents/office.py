"""Converts Office files with LibreOffice, one at a time and without the network.

Every call has a profile of its own, so it never meets the Excel tools' LibreOffice. The
profile switches macros off and does not follow links to other files or addresses.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
import threading
from pathlib import Path

from ...config import settings
from ..data.reading import DataError

_TIMEOUT_S = 120
_LOCK = threading.Lock()   # LibreOffice takes a lot of memory
_WRITER = {".doc", ".docx", ".odt", ".rtf"}
_INSTALL = "LibreOffice Writer is not installed on the tool server. It is needed for this: sudo apt install libreoffice-writer"
# Not the keys of this server: the file comes from others
_ENV = {k: v for k, v in os.environ.items() if k in ("PATH", "HOME", "LANG", "LC_ALL", "TMPDIR")}
_PROFILE = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="DisableMacrosExecution" oor:op="fuse"><value>true</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="BlockUntrustedRefererLinks" oor:op="fuse"><value>true</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="DisableActiveContent" oor:op="fuse"><value>true</value></prop></item>
<item oor:path="/org.openoffice.Office.Writer/Content/Update"><prop oor:name="Link" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetProxyType" oor:op="fuse"><value>2</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetHTTPProxyName" oor:op="fuse"><value>127.0.0.1</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetHTTPProxyPort" oor:op="fuse"><value>9</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetHTTPSProxyName" oor:op="fuse"><value>127.0.0.1</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetHTTPSProxyPort" oor:op="fuse"><value>9</value></prop></item>
</oor:items>
"""


def _program() -> Path | None:
    found = shutil.which(settings.excel_soffice_binary)
    return Path(found).resolve().parent if found else None


def has_writer() -> bool:
    """Can Word files be opened? Calc and Impress can be installed without Writer."""
    program = _program()
    return program is not None and (program / "libswlo.so").exists()


def convert(content: bytes, suffix: str, to: str) -> bytes:
    """Convert a file.

    Args:
        content: The file.
        suffix:  Its kind, ".doc".
        to:      The wanted kind without the dot, "pdf".

    Raises:
        DataError: If it cannot be done.
    """
    if _program() is None:
        raise DataError("LibreOffice is not installed on the tool server.")
    if suffix in _WRITER and not has_writer():
        raise DataError(_INSTALL)
    with tempfile.TemporaryDirectory(prefix="vaani-office-") as folder:
        root = Path(folder)
        (root / "profile" / "user").mkdir(parents=True)
        (root / "profile" / "user" / "registrymodifications.xcu").write_text(_PROFILE, encoding="utf-8")
        source = root / f"file{suffix}"
        source.write_bytes(content)
        out = root / "out"
        command = [settings.excel_soffice_binary, "--headless", "--norestore", "--nologo", "--nofirststartwizard",
                   f"-env:UserInstallation=file://{root / 'profile'}", "--convert-to", to, "--outdir", str(out), str(source)]
        with _LOCK:
            try:
                subprocess.run(command, cwd=root, env=_ENV, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=_TIMEOUT_S, check=False)
            except subprocess.TimeoutExpired:
                raise DataError("The file is too large or too complicated to convert.") from None
        made = next(out.glob("file.*"), None) if out.is_dir() else None
        if made is None or not made.stat().st_size:
            raise DataError("The file cannot be opened. It may be damaged or have a password.")
        return made.read_bytes()
