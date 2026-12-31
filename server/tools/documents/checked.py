"""RaV-IDP as a second look at a PDF: it extracts, draws again what it extracted, and compares.

It is slow to start and needs large packages (docling, torch), so it is offered only if it can
run: in this environment, or with the Python of another one (RAV_IDP_PYTHON).
"""

from __future__ import annotations

import functools
import importlib.util
import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

from ...config import ROOT_DIR, settings
from ..data.reading import DataError

_TIMEOUT_S = 240
_NEEDS = ("cv2", "docling", "pytesseract", "torch", "fitz")
_MAX_TEXT = 1200
_RUN = """
import json, sys
from pathlib import Path
from rav_idp.pipeline import RaVIDPPipeline
out = []
for r in RaVIDPPipeline(mode=sys.argv[2]).run(Path(sys.argv[1])):
    d = r.model_dump(mode="python")
    c = d.get("content") or {}
    kind = getattr(d["entity_type"], "value", str(d["entity_type"]))
    out.append({"page": d["page_index"], "kind": kind, "score": d["fidelity_score"], "unsure": d["low_confidence_flag"],
                "text": c.get("text") or c.get("dataframe_json") or c.get("markdown") or ""})
Path(sys.argv[3]).write_text(json.dumps(out, default=str))
"""


@functools.lru_cache(maxsize=1)
def python() -> str | None:
    """The Python that can run RaV-IDP, or None."""
    if settings.rav_idp_python:
        found = Path(settings.rav_idp_python).expanduser()
        return str(found) if found.is_file() else None
    return sys.executable if all(importlib.util.find_spec(name) for name in _NEEDS) else None


def extract(pdf: bytes) -> list[dict[str, Any]]:
    """Text, tables and pictures of a PDF, each with a score from 0 to 1.

    Raises:
        DataError: If it fails.
    """
    program = python()
    if program is None:
        raise DataError("RaV-IDP cannot run on this server.")
    with tempfile.TemporaryDirectory(prefix="vaani-rav-") as folder:
        source, result = Path(folder) / "document.pdf", Path(folder) / "result.json"
        source.write_bytes(pdf)
        env = {**os.environ, "PYTHONPATH": str(ROOT_DIR)}
        if settings.rav_idp_mode != "full":   # only the full mode asks a paid model where the score is low
            env["OPENAI_API_KEY"] = ""
        try:
            done = subprocess.run([program, "-c", _RUN, str(source), settings.rav_idp_mode, str(result)],
                                  capture_output=True, text=True, timeout=_TIMEOUT_S, env=env, cwd=folder)
        except subprocess.TimeoutExpired:
            raise DataError("The check took too long. Give fewer pages.") from None
        if not result.is_file():
            last = (done.stderr.strip().splitlines() or ["no message"])[-1]
            raise DataError(f"RaV-IDP failed: {last[:200]}")
        found = json.loads(result.read_text())
    for entry in found:
        entry["score"] = None if entry["score"] is None else round(entry["score"], 2)
        entry["text"] = str(entry["text"])[:_MAX_TEXT]
    return found
