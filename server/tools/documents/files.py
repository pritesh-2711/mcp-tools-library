"""The documents of one conversation, in its folder beside the tables and workbooks."""

from __future__ import annotations

import hashlib
import io
import re
import threading
import zipfile
from pathlib import Path

from ..data.reading import DataError
from . import office

OPENED = (".pdf", ".docx", ".doc", ".pptx", ".ppt", ".odt", ".odp", ".rtf", ".txt", ".md")
_MAX_UNPACKED = 400 * 1024 * 1024
_TWINS_LOCK = threading.Lock()


def _folder(workspace_id: str) -> Path:
    from ..data.tools import get_store

    folder = get_store().folder(workspace_id) / "documents"
    folder.mkdir(exist_ok=True)
    return folder


def clean_name(name: str, suffix: str) -> str:
    """A safe file name with this suffix."""
    stem = Path(name.replace("\\", "/")).name
    if stem.lower().endswith((*OPENED, ".csv", ".xlsx", ".xls")):
        stem = stem.rsplit(".", 1)[0]
    stem = " ".join(re.sub(r"[^\w .()&+-]+", " ", stem).split()).strip(". ")[:80]
    if not stem:
        raise DataError("Give the file a name.")
    return stem + suffix


def suffix_of(content: bytes, name: str) -> str:
    """What a file really is; its name decides only for plain text.

    Raises:
        DataError: If it is no document.
    """
    if content[:1024].lstrip().startswith(b"%PDF"):
        return ".pdf"
    if content.startswith(b"PK"):
        try:
            with zipfile.ZipFile(io.BytesIO(content)) as z:
                names = set(z.namelist())
                if sum(i.file_size for i in z.infolist()) > _MAX_UNPACKED:
                    raise DataError("The file is too large when it is unpacked.")
                kind = z.read("mimetype")[:80].decode(errors="ignore") if "mimetype" in names else ""
        except zipfile.BadZipFile:
            raise DataError("The file is damaged.") from None
        if "word/document.xml" in names:
            return ".docx"
        if "ppt/presentation.xml" in names:
            return ".pptx"
        if "opendocument.text" in kind:
            return ".odt"
        if "opendocument.presentation" in kind:
            return ".odp"
        if "xl/workbook.xml" in names or "xl/workbook.bin" in names:
            raise DataError("This is an Excel file. It belongs to the data and Excel tools (fetch_dataset).")
        raise DataError("This is a packed file without a document.")
    if content.startswith(b"\xd0\xcf\x11\xe0"):
        if "WordDocument".encode("utf-16-le") in content:
            return ".doc"
        if "PowerPoint Document".encode("utf-16-le") in content:
            return ".ppt"
        if "EncryptedPackage".encode("utf-16-le") in content:
            raise DataError("The file has a password. Save it without one.")
        raise DataError("This is an old Office file that is neither Word nor PowerPoint.")
    if content.startswith(b"{\\rtf"):
        return ".rtf"
    suffix = Path(name).suffix.lower()
    if suffix in (".txt", ".md") and b"\0" not in content[:4096]:
        return suffix
    raise DataError("This is no PDF, Word, PowerPoint or text file.")


def names(workspace_id: str) -> list[str]:
    return sorted(p.name for p in _folder(workspace_id).iterdir() if p.is_file() and not p.name.startswith("."))


def path_of(workspace_id: str, name: str) -> Path:
    """The path of a document that exists. Upper and lower case do not matter.

    Raises:
        DataError: If there is none with this name.
    """
    wanted, there = Path(name.replace("\\", "/")).name.casefold(), names(workspace_id)
    exact = [n for n in there if n.casefold() == wanted]
    similar = [n for n in there if wanted and n.casefold().rsplit(".", 1)[0] == wanted.rsplit(".", 1)[0]]
    found = exact or (similar if len(similar) == 1 else [])
    if not found:
        raise DataError(f'There is no document "{name}". Available: {", ".join(there) or "none"}.')
    return _folder(workspace_id) / found[0]


def save(workspace_id: str, name: str, suffix: str, content: bytes, replace: bool = False) -> Path:
    """Save a document. Without ``replace``, one with the same name and other content stays and the new one gets a number."""
    folder, wanted = _folder(workspace_id), clean_name(name, suffix)
    path, number = folder / wanted, 1
    while not replace and path.exists() and path.read_bytes() != content:
        number += 1
        path = folder / f"{wanted[:-len(suffix)]} ({number}){suffix}"
    path.write_bytes(content)
    return path


def as_pdf(path: Path) -> Path:
    """The document as PDF: that is how it gets pages. The result is kept until the document changes."""
    if path.suffix == ".pdf":
        return path
    content = path.read_bytes()
    twin = path.with_name(f".{path.stem[:60]}.{hashlib.sha256(content).hexdigest()[:16]}.twin")
    with _TWINS_LOCK:
        if not twin.exists():
            for old in path.parent.glob(f".{_escaped(path.stem[:60])}.*.twin"):
                old.unlink(missing_ok=True)
            twin.write_bytes(to_pdf(content, path.suffix))
    return twin


def _escaped(stem: str) -> str:
    return re.sub(r"([\[\]*?])", r"[\1]", stem)


def to_pdf(content: bytes, suffix: str) -> bytes:
    """Convert to PDF. A .docx file also works without LibreOffice Writer, with a simpler layout."""
    from . import writing

    if suffix == ".pdf":
        return content
    if suffix in (".txt", ".md"):
        return writing.html_to_pdf(writing.to_html(writing.blocks_of(content.decode("utf-8", "replace"))))
    if suffix == ".docx" and not office.has_writer():
        return writing.html_to_pdf(writing.to_html(writing.docx_blocks(content)))
    return office.convert(content, suffix, "pdf")
