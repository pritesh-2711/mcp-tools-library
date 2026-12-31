"""Makes and changes Word, PowerPoint and PDF files."""

from __future__ import annotations

import html
import io
import re
from collections.abc import Callable, Iterator
from dataclasses import dataclass, field
from typing import Any

import pymupdf

from ..data.reading import DataError

_INLINE = re.compile(r"(\*\*.+?\*\*|__.+?__|\*[^*\s](?:[^*]*[^*\s])?\*|`[^`]+`|\[[^\]]+\]\([^)\s]+\))")
_JOINING = re.compile(r"[\u0590-\u109f\u1780-\u17ff]")   # Hebrew and Arabic to Burmese, and Khmer
_BREAK = "<!--page-->"
_CSS = """body{font-family:sans-serif;font-size:10.5pt;line-height:1.4;color:#1b1f24}
h1{font-size:19pt;margin:0 0 8pt}h2{font-size:14.5pt;margin:12pt 0 5pt}h3{font-size:12pt;margin:10pt 0 4pt}
p{margin:0 0 6pt}li{margin:0 0 3pt}table{border-collapse:collapse;margin:6pt 0}
td,th{border:0.6pt solid #9aa3ad;padding:3pt 5pt}th{background-color:#eef1f4;font-weight:bold}
code{font-family:monospace}blockquote{margin-left:14pt;color:#4b5560}"""


@dataclass
class Block:
    """A piece of a text: heading (level), paragraph, bullet, number, quote, code, table or page break."""

    kind: str
    text: str = ""
    level: int = 0
    rows: list[list[str]] = field(default_factory=list)


# ── Markdown ─────────────────────────────────────────────────────────────────

def blocks_of(markdown: str) -> list[Block]:
    """Read simple Markdown."""
    blocks: list[Block] = []
    lines, i, open_paragraph = markdown.replace("\r\n", "\n").split("\n"), 0, False
    while i < len(lines):
        line = lines[i]
        text = line.strip()
        i += 1
        if not text:
            open_paragraph = False
            continue
        block = None
        if text.startswith("```"):
            code = []
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code.append(lines[i])
                i += 1
            i += 1
            block = Block("code", "\n".join(code))
        elif match := re.match(r"(#{1,6})\s+(.*)", text):
            block = Block("heading", match[2].rstrip("# "), min(len(match[1]), 4))
        elif text in ("\\pagebreak", "<!-- pagebreak -->"):
            block = Block("break")
        elif re.fullmatch(r"([-*_])(\s*\1){2,}", text):
            open_paragraph = False
            continue
        elif text.startswith("|") and i < len(lines) and re.fullmatch(r"\|?[\s:|-]+\|?", lines[i].strip() or "x"):
            rows = [_cells(text)]
            i += 1
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(_cells(lines[i].strip()))
                i += 1
            width = len(rows[0])
            block = Block("table", rows=[(r + [""] * width)[:width] for r in rows])
        elif match := re.match(r"(\s*)[-*+•]\s+(.*)", line):
            block = Block("bullet", match[2].strip(), min(len(match[1]) // 2, 2))
        elif match := re.match(r"(\s*)\d+[.)]\s+(.*)", line):
            block = Block("number", match[2].strip(), min(len(match[1]) // 2, 2))
        elif text.startswith(">"):
            block = Block("quote", text.lstrip("> "))
        if block is not None:
            blocks.append(block)
            open_paragraph = False
        elif open_paragraph:
            blocks[-1].text += " " + text
        else:
            blocks.append(Block("paragraph", text))
            open_paragraph = True
    return blocks


def _cells(line: str) -> list[str]:
    return [c.strip().replace("\\|", "|") for c in re.split(r"(?<!\\)\|", line.strip().strip("|"))]


def _pieces(text: str) -> Iterator[tuple[str, str]]:
    """Text and its form: "", bold, italic or code."""
    for part in _INLINE.split(text):
        if part.startswith(("**", "__")) and len(part) > 4:
            yield part[2:-2], "bold"
        elif part.startswith("`") and len(part) > 2:
            yield part[1:-1], "code"
        elif part.startswith("*") and len(part) > 2:
            yield part[1:-1], "italic"
        elif match := re.fullmatch(r"\[([^\]]+)\]\(([^)\s]+)\)", part):
            yield match[1] if match[1] == match[2] else f"{match[1]} ({match[2]})", ""
        elif part:
            yield part, ""


def plain(text: str) -> str:
    return "".join(piece for piece, _ in _pieces(text))


def to_html(blocks: list[Block]) -> str:
    tags = {"bold": "b", "italic": "i", "code": "code"}

    def inline(text: str) -> str:
        return "".join(f"<{tags[form]}>{html.escape(piece)}</{tags[form]}>" if form else html.escape(piece)
                       for piece, form in _pieces(text))

    out, listed = [], ""
    for block in blocks:
        wanted = {"bullet": "ul", "number": "ol"}.get(block.kind, "")
        if listed != wanted:
            out.append((f"</{listed}>" if listed else "") + (f"<{wanted}>" if wanted else ""))
            listed = wanted
        if wanted:
            out.append(f"<li>{inline(block.text)}</li>")
        elif block.kind == "heading":
            out.append(f"<h{min(block.level, 3)}>{inline(block.text)}</h{min(block.level, 3)}>")
        elif block.kind == "table":
            out.append("<table>" + "".join(
                "<tr>" + "".join(f"<{'td' if i else 'th'}>{inline(c)}</{'td' if i else 'th'}>" for c in row) + "</tr>"
                for i, row in enumerate(block.rows)) + "</table>")
        elif block.kind == "code":
            out.append("<p><code>" + html.escape(block.text).replace("\n", "<br/>").replace(" ", "&#160;") + "</code></p>")
        elif block.kind == "break":
            out.append(_BREAK)
        else:
            tag = "blockquote" if block.kind == "quote" else "p"
            out.append(f"<{tag}>{inline(block.text)}</{tag}>")
    return "".join(out) + (f"</{listed}>" if listed else "")


def html_to_pdf(body: str) -> bytes:
    """Lay out simple HTML on A4 pages."""
    paper = pymupdf.paper_rect("a4")
    inside = paper + (54, 54, -54, -54)
    out = io.BytesIO()
    writer = pymupdf.DocumentWriter(out)
    pages = 0
    for part in [p for p in body.split(_BREAK) if p.strip()] or ["<p></p>"]:
        story, more = pymupdf.Story(html=part, user_css=_CSS), 1
        while more and pages < 500:
            device = writer.begin_page(paper)
            more, _ = story.place(inside)
            story.draw(device)
            writer.end_page()
            pages += 1
    writer.close()
    return out.getvalue()


# ── Word ─────────────────────────────────────────────────────────────────────

def _open_docx(content: bytes) -> Any:
    import docx

    try:
        return docx.Document(io.BytesIO(content))
    except Exception:
        raise DataError("The Word file is damaged.") from None


def _saved(document: Any) -> bytes:
    out = io.BytesIO()
    document.save(out)
    return out.getvalue()


def _style(document: Any, *names: str) -> Any:
    """The first of these styles that the document has: files of others often lack some."""
    there = {s.name for s in document.styles}
    return next((n for n in names if n in there), None)


def _add(document: Any, blocks: list[Block]) -> None:
    def write(paragraph: Any, text: str) -> None:
        for piece, form in _pieces(text):
            run = paragraph.add_run(piece)
            run.bold = True if form == "bold" else None
            run.italic = True if form == "italic" else None
            if form == "code":
                run.font.name = "Courier New"

    for block in blocks:
        if block.kind == "break":
            document.add_page_break()
        elif block.kind == "table":
            table = document.add_table(len(block.rows), len(block.rows[0]), _style(document, "Table Grid"))
            for r, row in enumerate(block.rows):
                for c, text in enumerate(row):
                    paragraph = table.cell(r, c).paragraphs[0]
                    write(paragraph, text)
                    if r == 0:
                        for run in paragraph.runs:
                            run.bold = True
            document.add_paragraph()
        elif block.kind == "code":
            document.add_paragraph().add_run(block.text).font.name = "Courier New"
        else:
            deeper = f" {block.level + 1}" if block.level and block.kind in ("bullet", "number") else ""
            names = {"heading": (f"Heading {block.level}",), "bullet": (f"List Bullet{deeper}", "List Bullet"),
                     "number": (f"List Number{deeper}", "List Number"), "quote": ("Quote",)}.get(block.kind, ("Normal",))
            style = _style(document, *names)
            paragraph = document.add_paragraph(style=style)
            if style is None and block.kind == "bullet":
                paragraph.add_run("• ")
            write(paragraph, block.text)


def new_docx(markdown: str) -> bytes:
    """A Word file from Markdown."""
    import docx

    document = docx.Document()
    _add(document, blocks_of(markdown))
    return _saved(document)


def docx_blocks(content: bytes) -> list[Block]:
    """The headings, text, lists and tables of a Word file, in their order."""
    from docx.table import Table

    document, blocks = _open_docx(content), []

    def styled(paragraph: Any) -> str:
        return "".join(f"**{r.text}**" if r.bold and r.text.strip() and "*" not in r.text else r.text for r in paragraph.runs)

    for item in document.iter_inner_content():
        if isinstance(item, Table):
            blocks.append(Block("table", rows=[[" ".join(c.text.split()) for c in row.cells] for row in item.rows]))
            continue
        if item.paragraph_format.page_break_before or item._p.xpath(".//w:br[@w:type='page']"):
            blocks.append(Block("break"))
        name = item.style.name if item.style is not None else ""
        if not item.text.strip():
            continue
        if name == "Title" or name.startswith("Heading"):
            blocks.append(Block("heading", item.text, int(name[-1]) if name[-1].isdigit() else 1))
        else:
            kind = "bullet" if name.startswith("List Bullet") else "number" if name.startswith("List Number") else "paragraph"
            blocks.append(Block(kind, styled(item)))
    return blocks


def own_text(content: bytes, suffix: str) -> list[str] | None:
    """The text of a Word or PowerPoint file in Hindi and other scripts whose letters join, page by page.

    Such text cannot be read back from a PDF without damage. None for all other files.
    """
    if suffix == ".docx":
        pages, forms = [""], {"heading": "# ", "bullet": "- ", "number": "1. "}
        for block in docx_blocks(content):
            if block.kind == "break":
                pages.append("")
            elif block.kind == "table":
                lines = ["| " + " | ".join(row) + " |" for row in block.rows]
                pages[-1] += "\n".join([lines[0], "|" + "---|" * len(block.rows[0]), *lines[1:]]) + "\n\n"
            else:
                pages[-1] += forms.get(block.kind, "") + block.text + "\n\n"
    elif suffix == ".pptx":
        pages = ["\n".join(p.text for p in _slide_paragraphs(slide) if p.text.strip()) for slide in _open_pptx(content).slides]
    else:
        return None
    return [p.strip() for p in pages] if _JOINING.search("".join(pages)) else None


# ── PowerPoint ───────────────────────────────────────────────────────────────

def _open_pptx(content: bytes) -> Any:
    import pptx

    try:
        return pptx.Presentation(io.BytesIO(content))
    except Exception:
        raise DataError("The PowerPoint file is damaged.") from None


def add_slides(presentation: Any, slides: list[dict[str, Any]], picture: Callable[[str], bytes]) -> None:
    """Add slides.

    Args:
        presentation: Where to.
        slides:       title, bullets, table (rows, the first is the header), picture (id), notes.
        picture:      Returns the bytes for a picture id.
    """
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Pt

    width, height = presentation.slide_width, presentation.slide_height
    left, right = int(width * 0.06), int(width * 0.94)
    top, bottom = int(height * 0.24), int(height * 0.93)
    layouts = list(presentation.slide_layouts)
    title_only = next((l for l in layouts if l.name.lower() == "title only"), layouts[min(5, len(layouts) - 1)])
    for number, facts in enumerate(slides, 1):
        slide = presentation.slides.add_slide(title_only)
        title = str(facts.get("title") or "").strip()
        if slide.shapes.title is not None:
            box = slide.shapes.title
            box.left, box.top, box.width, box.height = left, int(height * 0.07), right - left, int(height * 0.14)
            box.text_frame.word_wrap = True
            box.text_frame.text = title
            box.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
            for run in box.text_frame.paragraphs[0].runs:
                run.font.size, run.font.bold = Pt(30 if len(title) < 55 else 24), True
        elif title:
            slide.shapes.add_textbox(left, int(height * 0.07), right - left, int(height * 0.14)).text_frame.text = title
        bullets = [plain(str(b)) for b in facts.get("bullets") or [] if str(b).strip()]
        table = [[plain(str(c)) for c in row] for row in facts.get("table") or [] if row]
        shown = facts.get("picture")
        if len(bullets) > 9 or sum(map(len, bullets)) > 900 or len(table) > 13:
            raise DataError(f'Slide {number} "{title}" has too much for one slide. Split it, at most 9 short points or 12 rows each.')
        beside = bool(bullets) and bool(table or shown)
        middle = int(width * 0.47) if beside else right
        if bullets:
            frame = slide.shapes.add_textbox(left, top, middle - left, bottom - top).text_frame
            frame.word_wrap = True
            load = sum(map(len, bullets)) * (2 if beside else 1) + 45 * len(bullets)
            size = 22 if load < 420 else 18 if load < 800 else 14
            for i, text in enumerate(bullets):
                paragraph = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
                paragraph.text = f"•  {text}"
                paragraph.space_after = Pt(size * 0.45)
                for run in paragraph.runs:
                    run.font.size = Pt(size)
        start = int(width * 0.51) if beside else left
        if table:
            columns = max(map(len, table))
            rows = min(bottom - top, int(height * 0.07) * len(table))
            grid = slide.shapes.add_table(len(table), columns, start, top, right - start, rows).table
            for r, row in enumerate(table):
                for c in range(columns):
                    grid.cell(r, c).text = row[c] if c < len(row) else ""
                    for paragraph in grid.cell(r, c).text_frame.paragraphs:
                        for run in paragraph.runs:
                            run.font.size = Pt(14 if len(table) < 8 and columns < 5 else 11)
        elif shown:
            image = slide.shapes.add_picture(io.BytesIO(picture(str(shown))), start, top)
            scale = min((right - start) / image.width, (bottom - top) / image.height)
            image.width, image.height = int(image.width * scale), int(image.height * scale)
            image.left = start + (right - start - image.width) // 2
        if notes := str(facts.get("notes") or "").strip():
            slide.notes_slide.notes_text_frame.text = notes


def new_pptx(slides: list[dict[str, Any]], picture: Callable[[str], bytes]) -> bytes:
    """A wide PowerPoint file."""
    import pptx
    from pptx.util import Inches

    presentation = pptx.Presentation()
    presentation.slide_width, presentation.slide_height = Inches(13.333), Inches(7.5)
    add_slides(presentation, slides, picture)
    return _saved(presentation)


def slide_notes(content: bytes) -> dict[int, str]:
    """The speaker's notes by slide: they are not on the pages."""
    return {i: s.notes_slide.notes_text_frame.text.strip() for i, s in enumerate(_open_pptx(content).slides, 1)
            if s.has_notes_slide and s.notes_slide.notes_text_frame and s.notes_slide.notes_text_frame.text.strip()}


# ── Changes ──────────────────────────────────────────────────────────────────

def _replace_in(paragraph: Any, old: str, new: str) -> int:
    """Replace text in a paragraph. Word cuts a sentence into runs at any place; the first of them gives the form."""
    count, start = 0, 0
    while True:
        runs = list(paragraph.runs)
        at = "".join(r.text for r in runs).find(old, start)
        if at < 0:
            return count
        end, position, first = at + len(old), 0, True
        for run in runs:
            text, begin = run.text, position
            position += len(text)
            if position <= at or begin >= end:
                continue
            run.text = text[:max(0, at - begin)] + (new if first else "") + text[max(0, end - begin):]
            first = False
        count, start = count + 1, at + len(new)


def _docx_paragraphs(document: Any) -> Iterator[Any]:
    def of(part: Any) -> Iterator[Any]:
        yield from part.paragraphs
        for table in part.tables:
            seen = set()
            for row in table.rows:
                for cell in row.cells:
                    if cell._tc not in seen:   # a merged cell comes several times
                        seen.add(cell._tc)
                        yield from of(cell)

    yield from of(document)
    for section in document.sections:
        for part in (section.header, section.footer):
            if not part.is_linked_to_previous:
                yield from of(part)


def _slide_paragraphs(slide: Any) -> Iterator[Any]:
    def of(shapes: Any) -> Iterator[Any]:
        for shape in shapes:
            if shape.shape_type == 6:   # a group
                yield from of(shape.shapes)
            elif shape.has_text_frame:
                yield from shape.text_frame.paragraphs
            elif getattr(shape, "has_table", False) and shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        yield from cell.text_frame.paragraphs

    yield from of(slide.shapes)


def _pptx_paragraphs(presentation: Any) -> Iterator[Any]:
    for slide in presentation.slides:
        yield from _slide_paragraphs(slide)
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            yield from slide.notes_slide.notes_text_frame.paragraphs


def change(content: bytes, suffix: str, replace: list[dict[str, str]], append: str, slides: list[dict[str, Any]],
           remove_slides: list[int], picture: Callable[[str], bytes]) -> tuple[bytes, dict[str, Any]]:
    """Change a Word or PowerPoint file and keep its look.

    Returns:
        The new file, and what was done.
    """
    is_word = suffix == ".docx"
    if is_word and (slides or remove_slides):
        raise DataError("A Word file has no slides.")
    if not is_word and append.strip():
        raise DataError("Add to a presentation with new slides.")
    document = _open_docx(content) if is_word else _open_pptx(content)
    done: dict[str, Any] = {}
    counts, missing = {}, []
    for pair in replace:
        old, new = str(pair.get("old") or ""), str(pair.get("new") or "")
        if not old:
            raise DataError('Every replacement needs the present text as "old".')
        paragraphs = _docx_paragraphs(document) if is_word else _pptx_paragraphs(document)
        counts[old] = sum(_replace_in(p, old, new) for p in list(paragraphs))
        if not counts[old]:
            missing.append(old)
    if missing:
        raise DataError(f"Nothing was changed. This text is not in the file exactly like that: {missing}. Read the page and copy the text.")
    if counts:
        done["replaced"] = counts
    if append.strip():
        _add(document, blocks_of(append))
        done["added"] = "text at the end"
    if remove_slides:
        entries = document.slides._sldIdLst
        there = list(entries)
        if wrong := [n for n in remove_slides if not 1 <= n <= len(there)]:
            raise DataError(f"There is no slide {wrong[0]}. The file has {len(there)}.")
        for number in set(remove_slides):
            document.part.drop_rel(there[number - 1].rId)
            entries.remove(there[number - 1])
        done["removed_slides"] = sorted(set(remove_slides))
    if slides:
        add_slides(document, slides, picture)
        done["added_slides"] = len(slides)
    if not done:
        raise DataError("Say what to change.")
    return _saved(document), done


def combine(parts: list[tuple[bytes, list[int]]]) -> bytes:
    """A PDF from pages of other PDFs, in this order."""
    result = pymupdf.open()
    for content, numbers in parts:
        with pymupdf.open(stream=content, filetype="pdf") as source:
            for number in numbers:
                result.insert_pdf(source, from_page=number - 1, to_page=number - 1)
    return result.tobytes(garbage=3, deflate=True)
