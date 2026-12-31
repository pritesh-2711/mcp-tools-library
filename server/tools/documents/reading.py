"""Text and tables of a document, page by page. A slide is a page."""

from __future__ import annotations

import functools
import re
import shutil
import subprocess
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterator

import pymupdf

from ..data.reading import DataError

_FEW_CHARS = 25            # a page with less text is probably a picture of text
_OCR_DPI, _OCR_S = 200, 60
_MAX_PAGES = 30            # of one call
_MAX_OCR_PAGES = 8
_AROUND = 160              # characters beside a word that was found
pymupdf.TOOLS.mupdf_display_errors(False)
pymupdf.TOOLS.mupdf_display_warnings(False)


@dataclass
class Page:
    """The text of a page."""

    number: int
    text: str
    by_ocr: bool = False


@contextmanager
def opened(pdf: Path | bytes) -> Iterator[Any]:
    """Open a PDF.

    Raises:
        DataError: If it is damaged or has a password.
    """
    try:
        document = pymupdf.open(stream=pdf, filetype="pdf") if isinstance(pdf, bytes) else pymupdf.open(pdf, filetype="pdf")
    except Exception:
        raise DataError("The PDF is damaged.") from None
    try:
        if document.needs_pass:
            raise DataError("The PDF has a password. Save it without one.")
        if not document.page_count:
            raise DataError("The PDF has no pages.")
        yield document
    finally:
        document.close()


def page_numbers(wanted: str, count: int, limit: int = _MAX_PAGES) -> list[int]:
    """Read "1-3,7". Empty: from the first page on.

    Raises:
        DataError: If it cannot be read or no such page exists.
    """
    if not wanted.strip():
        return list(range(1, min(count, limit) + 1))
    numbers: list[int] = []
    for part in wanted.replace(" ", "").split(","):
        match = re.fullmatch(r"(\d+)(?:-(\d*))?", part)
        if not match:
            raise DataError(f'"{wanted}" are no page numbers. Write them like "1-3,7".')
        first = int(match[1])
        last = first if match[2] is None else int(match[2] or count)
        numbers += range(first, min(last, count) + 1)
    numbers = [n for n in dict.fromkeys(numbers) if 1 <= n <= count]
    if not numbers:
        raise DataError(f"The document has {count} pages.")
    return numbers[:limit]


@functools.lru_cache(maxsize=1)
def _ocr_languages() -> str:
    if shutil.which("tesseract") is None:
        return ""
    listed = subprocess.run(["tesseract", "--list-langs"], capture_output=True, text=True, timeout=20).stdout.split()
    return "+".join(name for name in ("eng", "hin") if name in listed)


def _ocr(page: Any) -> str:
    if not _ocr_languages():
        return ""
    picture = page.get_pixmap(dpi=_OCR_DPI, colorspace=pymupdf.csGRAY).tobytes("png")
    try:
        done = subprocess.run(["tesseract", "-", "-", "-l", _ocr_languages()], input=picture, capture_output=True, timeout=_OCR_S)
    except subprocess.TimeoutExpired:
        return ""
    return done.stdout.decode("utf-8", "ignore").strip()


def _tables(page: Any) -> list[str]:
    """Tables with lines, as Markdown: in the plain text their columns are lost."""
    if len(page.get_drawings()) < 4:
        return []
    try:
        found = page.find_tables(strategy="lines_strict").tables
    except Exception:
        return []
    texts = []
    for table in found:
        rows = [[" ".join((c or "").split()).replace("|", "\\|") for c in row] for row in table.extract()]
        used = [i for i in range(table.col_count) if any(row[i] for row in rows)]   # merged cells leave empty columns
        if len(rows) > 1 and len(used) > 1:
            lines = ["| " + " | ".join(row[i] for i in used) + " |" for row in rows]
            texts.append("\n".join([lines[0], "|" + "---|" * len(used), *lines[1:]]))
    return texts


def read(pdf: Path | bytes, wanted: str = "", ocr: bool = True) -> tuple[list[Page], int]:
    """Return the text of some pages, and how many pages there are."""
    pages, scanned = [], 0
    with opened(pdf) as document:
        for number in page_numbers(wanted, document.page_count):
            page = document[number - 1]
            text, by_ocr = page.get_text(sort=True).strip(), False
            if len(text) < _FEW_CHARS and ocr and scanned < _MAX_OCR_PAGES and (page.get_images() or page.get_drawings()):
                scanned += 1
                if len(seen := _ocr(page)) > len(text):
                    text, by_ocr = seen, True
            text = re.sub(r"[ \t]{3,}", "   ", text)
            text = re.sub(r"\n{3,}", "\n\n", text)
            if not by_ocr and (tables := _tables(page)):
                text += "\n\nTables of this page:\n\n" + "\n\n".join(tables)
            pages.append(Page(number, text, by_ocr))
        return pages, document.page_count


def find(pdf: Path, words: str) -> dict[str, Any]:
    """Pages that contain the words, the best first, and the pages without any text."""
    asked = [w for w in re.findall(r"[^\W_]+", words.casefold()) if len(w) > 1 or w.isdigit()]
    if not asked:
        raise DataError("Say what to look for.")
    hits, silent = [], []
    with opened(pdf) as document:
        for page in document:
            text = " ".join(page.get_text(sort=True).split())
            if len(text) < _FEW_CHARS:
                silent.append(page.number + 1)
                continue
            low = text.casefold()
            there = [w for w in asked if w in low]
            if not there:
                continue
            at = low.find(words.casefold().strip())
            whole = at >= 0
            at = at if whole else low.find(max(there, key=len))
            hits.append((whole, len(there), {
                "page": page.number + 1, "words": there,
                "text": text[max(0, at - _AROUND):at + len(words) + _AROUND]}))
        count = document.page_count
    hits.sort(key=lambda h: (h[0], h[1]), reverse=True)
    result: dict[str, Any] = {"pages": count, "found": [h[2] for h in hits[:15]]}
    if silent:
        result["pages_without_text"] = silent[:40]
        result["note"] = ("These pages are pictures. The search cannot see into them: read them with read_pages, "
                          "which uses text recognition, or look at them.")
    return result


def outline(pdf: Path) -> dict[str, Any]:
    """What the document is, for the first look."""
    with opened(pdf) as document:
        lines = [f"{'  ' * (level - 1)}{title.strip()} (page {page})" for level, title, page in document.get_toc()[:40]]
        texts = [" ".join(p.get_text(sort=True).split()) for p in document]
        silent = [i for i, t in enumerate(texts, 1) if len(t) < _FEW_CHARS]
        facts: dict[str, Any] = {"pages": document.page_count, "title": (document.metadata or {}).get("title") or ""}
        if lines:
            facts["contents"] = lines
        else:
            facts["page_beginnings"] = {i: t[:90] for i, t in enumerate(texts[:40], 1) if t}
        if silent:
            facts["pages_without_text"] = silent[:40]
        return facts
