"""The document tools of the MCP server: PDF, Word (docx, doc), PowerPoint (pptx, ppt), text and pictures."""

from __future__ import annotations

import base64
import binascii
import csv
import io
from pathlib import Path
from typing import Any, Literal

from mcp.server.fastmcp import FastMCP
from typing_extensions import NotRequired, TypedDict

from ..data.reading import DataError, download
from ..data.tools import _answers, _book_path, download_workbook, get_store
from . import checked, files, office, pictures, reading, writing

_MAX_CHARS = 16_000        # of one reading
_MAX_CHECKED_PAGES = 6


class Slide(TypedDict):
    """One slide."""

    title: str
    bullets: NotRequired[list[str]]
    table: NotRequired[list[list[str]]]
    picture: NotRequired[str]
    notes: NotRequired[str]


class Replacement(TypedDict):
    """Text that is there, and what it becomes."""

    old: str
    new: str


class Part(TypedDict):
    """Some pages of a document."""

    document: str
    pages: NotRequired[str]


def _decoded(content: str) -> bytes:
    try:
        return base64.b64decode(content, validate=True)
    except (binascii.Error, ValueError):
        raise DataError("The content is not base64.") from None


def _first_look(path: Path) -> dict[str, Any]:
    return {"document": path.name, **reading.outline(files.as_pdf(path))}


def _pages(path: Path, wanted: str) -> tuple[list[reading.Page], int, dict[int, str]]:
    """The text of some pages, how many there are, and the speaker's notes by slide."""
    content = path.read_bytes()
    notes = writing.slide_notes(content) if path.suffix == ".pptx" else {}
    if (own := writing.own_text(content, path.suffix)) is not None:
        return [reading.Page(n, own[n - 1]) for n in reading.page_numbers(wanted, len(own))], len(own), notes
    return *reading.read(files.as_pdf(path), wanted), notes


def _picture_bytes(workspace_id: str) -> Any:
    return lambda picture: base64.b64decode(pictures.get(workspace_id, picture, 1600)["jpeg"])


# ── Reading ──────────────────────────────────────────────────────────────────

@_answers
def open_document(workspace_id: str, url: str) -> dict[str, Any]:
    """Load a PDF, Word or PowerPoint file from the web, so that you can read it and take pictures from it.

    You get its name, the number of pages and what is on them. Then use read_pages, find_in_document and
    find_document_pictures with that name.

    Args:
        workspace_id: The conversation.
        url:          Address of the file itself.
    """
    content = download(url)
    if content[:300].lstrip()[:1] == b"<":
        raise DataError("This address is a web page, not a file. Read it with fetch_webpage and look for the link to the file.")
    name = Path(url.split("?")[0].split("#")[0]).name or "document"
    path = files.save(workspace_id, name, files.suffix_of(content, name), content)
    return {**_first_look(path), "url": url}


@_answers
def list_documents(workspace_id: str) -> dict[str, Any]:
    """List the documents that are open in this conversation, also those you have made.

    Args:
        workspace_id: The conversation.
    """
    return {"documents": files.names(workspace_id)}


@_answers
def read_pages(workspace_id: str, document: str, pages: str = "") -> dict[str, Any]:
    """Read the text and tables of a document. Pages that are only pictures are read with text recognition.

    Args:
        workspace_id: The conversation.
        document:     Its name.
        pages:        Which pages, such as "1-3,7"; all from the first on if left out.
    """
    path = files.path_of(workspace_id, document)
    found, count, notes = _pages(path, pages)
    result: list[dict[str, Any]] = []
    space = _MAX_CHARS
    for page in found:
        if space <= 0:
            break
        entry: dict[str, Any] = {"page": page.number, "text": page.text[:space]}
        space -= len(page.text)
        if page.by_ocr:
            entry["note"] = "by text recognition; it may contain mistakes"
        elif not page.text:
            entry["note"] = "no text on this page, only pictures"
        if page.number in notes:
            entry["speaker_notes"] = notes[page.number]
        result.append(entry)
    answer: dict[str, Any] = {"document": path.name, "pages": count, "text": result}
    if result[-1]["page"] < count and not pages.strip() or len(result) < len(found):
        answer["more"] = f"Read on from page {result[-1]['page'] + (space > 0)}."
    return answer


@_answers
def find_in_document(workspace_id: str, document: str, words: str) -> dict[str, Any]:
    """Find the pages of a document that contain some words.

    Args:
        workspace_id: The conversation.
        document:     Its name.
        words:        What to look for, in the words of the document.
    """
    path = files.path_of(workspace_id, document)
    return {"document": path.name, **reading.find(files.as_pdf(path), words)}


@_answers
def extract_with_check(workspace_id: str, document: str, pages: str) -> dict[str, Any]:
    """Extract some pages with RaV-IDP and get a score from 0 to 1 for each piece: how sure is it?

    Slow (some seconds per page). For tables and numbers that must be right, or if read_pages gave something odd.

    Args:
        workspace_id: The conversation.
        document:     Its name.
        pages:        At most 6 pages, such as "4-5".
    """
    path = files.path_of(workspace_id, document)
    content = files.as_pdf(path).read_bytes()
    with reading.opened(content) as opened:
        numbers = reading.page_numbers(pages, opened.page_count, _MAX_CHECKED_PAGES)
    found = checked.extract(writing.combine([(content, numbers)]))
    for entry in found:
        entry["page"] = numbers[min(entry["page"], len(numbers) - 1)]
    scores = [e["score"] for e in found if e["score"] is not None]
    return {"document": path.name, "average_score": round(sum(scores) / len(scores), 2) if scores else None,
            "unsure": [e for e in found if e["unsure"]], "found": [e for e in found if not e["unsure"]][:60]}


# ── Pictures ─────────────────────────────────────────────────────────────────

@_answers
def find_document_pictures(workspace_id: str, document: str, pages: str = "") -> dict[str, Any]:
    """List the pictures in a document, with the text beside them. Every whole page can be shown as a picture too.

    The text does not say what a picture shows: look at the likely ones with look_at_pictures.

    Args:
        workspace_id: The conversation.
        document:     Its name.
        pages:        Which pages, such as "1-3,7"; the first 40 if left out.
    """
    return pictures.in_document(workspace_id, document, pages)


@_answers
def find_web_pictures(workspace_id: str, url: str, about: str) -> dict[str, Any]:
    """List the pictures of a web page. File names and descriptions often say what they show.

    Args:
        workspace_id: The conversation.
        url:          Address of the page.
        about:        What you are looking for; the likely ones come first.
    """
    return pictures.on_web_page(workspace_id, url, about)


@_answers
def search_pictures(workspace_id: str, query: str, include_domains: list[str] | None = None) -> dict[str, Any]:
    """Search the web for pictures. You get their descriptions and ids, and the pages that fit.

    Args:
        workspace_id:    The conversation.
        query:           What the picture shows, exactly: name, model, variant, colour, view.
        include_domains: Only these sites, for example the maker's.
    """
    from ..utility import _get_tavily_api_key

    try:
        key = _get_tavily_api_key()
    except ValueError as exc:
        raise DataError(str(exc)) from None
    return pictures.by_search(workspace_id, query, key, include_domains)


@_answers
def crop_picture(workspace_id: str, picture: str, left: float, top: float, right: float, bottom: float) -> dict[str, Any]:
    """Cut a part out of a picture, for example the car out of a whole page. You get the id of the new picture.

    Args:
        workspace_id: The conversation.
        picture:      Its id.
        left:         Left edge in percent of the picture's width.
        top:          Upper edge in percent of its height.
        right:        Right edge in percent of its width.
        bottom:       Lower edge in percent of its height.
    """
    return pictures.crop(workspace_id, picture, left, top, right, bottom)


@_answers
def get_picture(workspace_id: str, picture: str, width: int = 1400) -> dict[str, Any]:
    """Return a picture as JPEG. For the application, not for a model.

    Args:
        workspace_id: The conversation.
        picture:      Its id.
        width:        The most pixels it may be wide.
    """
    return pictures.get(workspace_id, picture, width)


@_answers
def picture_sheet(workspace_id: str, pictures_wanted: list[str]) -> dict[str, Any]:
    """Return up to 12 pictures on one sheet with their ids. For the application, not for a model.

    Args:
        workspace_id:    The conversation.
        pictures_wanted: Their ids.
    """
    return pictures.sheet(workspace_id, pictures_wanted)


# ── Writing ──────────────────────────────────────────────────────────────────

@_answers
def create_document(workspace_id: str, name: str, text: str, format: Literal["docx", "pdf", "doc"] = "docx") -> dict[str, Any]:
    """Make a Word or PDF file. The user can download it.

    Args:
        workspace_id: The conversation.
        name:         File name, such as "Meeting notes".
        text:         The complete text in Markdown: headings, lists, tables, **bold**. A line with \\pagebreak begins a new page.
        format:       docx, pdf, or doc for old versions of Word.
    """
    if not text.strip():
        raise DataError("The text is empty.")
    if format == "pdf":
        content = writing.html_to_pdf(writing.to_html(writing.blocks_of(text)))
    else:
        content = writing.new_docx(text)
        if format == "doc":
            content = office.convert(content, ".docx", "doc")
    return _first_look(files.save(workspace_id, name, f".{format}", content))


@_answers
def create_presentation(workspace_id: str, name: str, slides: list[Slide], format: Literal["pptx", "ppt", "pdf"] = "pptx") -> dict[str, Any]:
    """Make a PowerPoint file. The user can download it.

    Args:
        workspace_id: The conversation.
        name:         File name.
        slides:       Each with a title and bullets (at most 9 short ones), a table (rows, the first is the header) or a
                      picture (the id of one you have found), and notes for the speaker.
        format:       pptx, pdf, or ppt for old versions of PowerPoint.
    """
    if not slides:
        raise DataError("Give at least one slide.")
    content = writing.new_pptx([dict(s) for s in slides], _picture_bytes(workspace_id))
    if format != "pptx":
        content = office.convert(content, ".pptx", format)
    return _first_look(files.save(workspace_id, name, f".{format}", content))


@_answers
def edit_document(
    workspace_id: str, document: str, replace: list[Replacement] | None = None, append: str = "",
    add_slides: list[Slide] | None = None, remove_slides: list[int] | None = None, new_name: str = "",
) -> dict[str, Any]:
    """Change a Word or PowerPoint file and keep its look. The user can download the result.

    A PDF cannot be changed like this: use combine_pdf for its pages, or make a new file from its text.

    Args:
        workspace_id:  The conversation.
        document:      Its name.
        replace:       Texts to replace. "old" must be copied exactly from the document and lie within one paragraph.
        append:        Text in Markdown for the end of a Word file.
        add_slides:    New slides for the end of a presentation, as in create_presentation.
        remove_slides: Numbers of slides to remove.
        new_name:      Save under this name; the old file stays. Empty: change the file itself.
    """
    path = files.path_of(workspace_id, document)
    content, suffix = path.read_bytes(), path.suffix
    if newer := {".doc": "docx", ".odt": "docx", ".rtf": "docx", ".ppt": "pptx", ".odp": "pptx"}.get(suffix):
        content, suffix = office.convert(content, suffix, newer), f".{newer}"
    if suffix not in (".docx", ".pptx"):
        raise DataError("Only Word and PowerPoint files can be changed like this.")
    content, done = writing.change(content, suffix, [dict(r) for r in replace or []], append, [dict(s) for s in add_slides or []],
                                   remove_slides or [], _picture_bytes(workspace_id))
    saved = files.save(workspace_id, new_name or path.name, suffix, content, replace=not new_name and suffix == path.suffix)
    return {"changed": done, **_first_look(saved)}


@_answers
def convert_document(workspace_id: str, document: str, to: Literal["pdf", "docx", "doc", "pptx", "ppt", "txt"]) -> dict[str, Any]:
    """Convert a document, or an Excel workbook of this conversation to PDF. The user can download the result.

    Args:
        workspace_id: The conversation.
        document:     Its name.
        to:           The new format.
    """
    if document.lower().endswith(".xlsx"):
        if to != "pdf":
            raise DataError("A workbook can be converted to PDF only.")
        answer = download_workbook(workspace_id, document)
        if not answer["ok"]:
            raise DataError(answer["error"])
        return _first_look(files.save(workspace_id, document, ".pdf", office.convert(_decoded(answer["content"]), ".xlsx", "pdf")))
    path = files.path_of(workspace_id, document)
    content, source, note = path.read_bytes(), path.suffix, ""
    slides, texts = {".pptx", ".ppt", ".odp"}, {".docx", ".doc", ".odt", ".rtf"}
    if f".{to}" == source:
        raise DataError(f"It is a {to} file already.")
    if to == "pdf":
        content = files.to_pdf(content, source)
    elif to == "txt" or (to in ("docx", "doc") and source not in texts):
        pages, _ = reading.read(files.as_pdf(path), "1-")
        text = "\n\n\\pagebreak\n\n".join(p.text for p in pages)
        content = text.replace("\\pagebreak\n\n", "").encode()
        if to != "txt":
            content, note = writing.new_docx(text), "Only the text was taken over, not the layout and the pictures."
            if to == "doc":
                content = office.convert(content, ".docx", "doc")
    elif (source in slides) == (to in ("pptx", "ppt")):
        content = office.convert(content, source, to)
    else:
        raise DataError("A text cannot be converted to slides by itself. Read it and use create_presentation.")
    return {**_first_look(files.save(workspace_id, path.name, f".{to}", content)), **({"note": note} if note else {})}


@_answers
def combine_pdf(workspace_id: str, parts: list[Part], name: str) -> dict[str, Any]:
    """Make a PDF from pages of one or several documents: join, split, take out or reorder pages. The user can download it.

    Args:
        workspace_id: The conversation.
        parts:        In the wanted order, each with a document and its pages, such as "2-4"; all pages if left out.
        name:         Name of the new file.
    """
    if not parts:
        raise DataError("Give at least one document.")
    chosen = []
    for part in parts:
        content = files.as_pdf(files.path_of(workspace_id, part["document"])).read_bytes()
        with reading.opened(content) as opened:
            chosen.append((content, reading.page_numbers(part.get("pages", ""), opened.page_count, 2000)))
    return _first_look(files.save(workspace_id, name, ".pdf", writing.combine(chosen)))


@_answers
def export_csv(workspace_id: str, dataset: str, name: str = "") -> dict[str, Any]:
    """Give the user a dataset as a CSV file to download.

    Args:
        workspace_id: The conversation.
        dataset:      Its name.
        name:         File name; that of the dataset if left out.
    """
    table = get_store().load(workspace_id, dataset).table
    out = io.StringIO()
    writer = csv.writer(out)
    for row in [table.columns, *table.rows]:
        # A text that begins like a formula would run in Excel
        writer.writerow([f"'{v}" if isinstance(v, str) and v[:1] in "=+@" and v[:1] else v for v in row])
    path = files.save(workspace_id, name or dataset, ".csv", ("\ufeff" + out.getvalue()).encode())
    return {"document": path.name, "rows": len(table.rows)}


# ── For the application ──────────────────────────────────────────────────────

@_answers
def import_document(workspace_id: str, filename: str, content: str) -> dict[str, Any]:
    """Put an uploaded document into a conversation. For the application, not for a model.

    Args:
        workspace_id: The conversation.
        filename:     Its name.
        content:      The file as base64.
    """
    data = _decoded(content)
    return _first_look(files.save(workspace_id, filename, files.suffix_of(data, filename), data))


@_answers
def document_pages(workspace_id: str, document: str, first: int = 1) -> dict[str, Any]:
    """Return the complete text of up to 8 pages. For the application, not for a model.

    Args:
        workspace_id: The conversation.
        document:     Its name.
        first:        The first page.
    """
    path = files.path_of(workspace_id, document)
    pages, count, notes = _pages(path, f"{first}-{first + 7}")
    texts = [f"{p.text}\n\nSpeaker's notes: {notes[p.number]}" if p.number in notes else p.text for p in pages]
    return {"pages": count, "text": [{"page": p.number, "text": t} for p, t in zip(pages, texts)]}


@_answers
def download_file(workspace_id: str, name: str) -> dict[str, Any]:
    """Return a document, CSV file or workbook. For the application, not for a model.

    Args:
        workspace_id: The conversation.
        name:         Its file name.
    """
    if name.lower().endswith(".xlsx") and _book_path(workspace_id, name).is_file():
        answer = download_workbook(workspace_id, name)
        return {"name": answer["workbook"], "content": answer["content"]}
    path = files.path_of(workspace_id, name)
    return {"name": path.name, "content": base64.b64encode(path.read_bytes()).decode()}


def register_document_tools(mcp: FastMCP) -> None:
    tools = [open_document, list_documents, read_pages, find_in_document, find_document_pictures, find_web_pictures,
             search_pictures, crop_picture, get_picture, picture_sheet, create_document, create_presentation, edit_document,
             convert_document, combine_pdf, export_csv, import_document, document_pages, download_file]
    if checked.python():
        tools.append(extract_with_check)
    for tool in tools:
        mcp.tool()(tool)
