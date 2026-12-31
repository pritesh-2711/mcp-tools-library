"""PDF, Word and PowerPoint files and pictures, with real files."""

import base64
import io
import os
import shutil

import docx
import pptx
import pymupdf
import pytest
from PIL import Image

from server.config import settings
from server.tools.data import tools as data_tools
from server.tools.data.store import DataStore
from server.tools.documents import checked, files, office, pictures, tools, writing
from server.tools.utility import register_utility_tools
from tests.test_mcp_tools import _CaptureMCP

WS = "conversation-1"
needs_office = pytest.mark.skipif(shutil.which("soffice") is None, reason="needs LibreOffice")


@pytest.fixture(autouse=True)
def store(tmp_path, monkeypatch):
    data = DataStore(tmp_path / "data")
    monkeypatch.setattr(data_tools, "get_store", lambda: data)
    monkeypatch.setattr(tools, "get_store", lambda: data)
    return data


def picture(colour="red", size=(800, 500), form="PNG") -> bytes:
    out = io.BytesIO()
    Image.new("RGB", size, colour).save(out, form)
    return out.getvalue()


def brochure() -> bytes:
    """Three pages: text with a table, a picture with a caption, and a page that is only a picture of text."""
    pdf = pymupdf.open()
    page = pdf.new_page()
    page.insert_text((72, 72), "The XUV comes as AX5 and AX5L. The AX5L has six airbags.")
    for y in (100, 120, 140):
        page.draw_line((72, y), (272, y))
    for x in (72, 172, 272):
        page.draw_line((x, 100), (x, 140))
    for (x, y), text in {(76, 114): "Variant", (176, 114): "Airbags", (76, 134): "AX5L", (176, 134): "6"}.items():
        page.insert_text((x, y), text)
    page = pdf.new_page()
    page.insert_image(pymupdf.Rect(72, 72, 400, 280), stream=picture("gray"))
    page.insert_text((72, 300), "Galaxy Grey")
    drawn = pymupdf.open()
    text = drawn.new_page()
    text.insert_text((72, 100), "Warranty is five years", fontsize=28)
    pdf.new_page().insert_image(pymupdf.Rect(0, 0, 595, 842), stream=text.get_pixmap(dpi=150).tobytes("png"))
    return pdf.tobytes()


def put(name: str, content: bytes) -> dict:
    answer = tools.import_document(WS, name, base64.b64encode(content).decode())
    assert answer["ok"], answer
    return answer


# ── Reading ──

def test_a_pdf_is_read_page_by_page_with_its_tables_and_its_scanned_pages() -> None:
    first = put("Brochure.pdf", brochure())
    assert first["pages"] == 3 and first["pages_without_text"] == [2, 3]
    answer = tools.read_pages(WS, "brochure.PDF", "1,3")
    assert "six airbags" in answer["text"][0]["text"] and "|AX5L|6|" in answer["text"][0]["text"].replace(" ", "")
    if shutil.which("tesseract"):
        assert "Warranty is five years" in answer["text"][1]["text"] and "recognition" in answer["text"][1]["note"]


def test_words_are_found_and_silent_pages_are_named() -> None:
    put("b.pdf", brochure())
    found = tools.find_in_document(WS, "b", "six airbags")
    assert found["found"][0]["page"] == 1 and 3 in found["pages_without_text"]


def test_wrong_requests_say_what_is_there() -> None:
    put("b.pdf", brochure())
    assert "b.pdf" in tools.read_pages(WS, "other.pdf")["error"]
    assert "3 pages" in tools.read_pages(WS, "b.pdf", "9")["error"]
    assert "Write them like" in tools.read_pages(WS, "b.pdf", "two")["error"]


@pytest.mark.parametrize(("name", "content"), [
    ("x.pdf", b"%PDF-1.4 broken"), ("x.docx", b"PK\x03\x04 broken"), ("x.exe", b"MZ\0\0"), ("x.txt", b"a\0b")])
def test_broken_and_foreign_files_are_refused(name, content) -> None:
    answer = tools.import_document(WS, name, base64.b64encode(content).decode())
    assert not answer["ok"] and len(answer["error"]) < 120


def test_a_pdf_with_a_password_is_refused() -> None:
    locked = pymupdf.open(stream=brochure()).tobytes(encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="x", owner_pw="y")
    assert "password" in tools.import_document(WS, "l.pdf", base64.b64encode(locked).decode())["error"]


def test_names_cannot_leave_the_folder_and_conversations_are_apart(tmp_path) -> None:
    assert put("../../evil.pdf", brochure())["document"] == "evil.pdf"
    assert tools.list_documents(WS)["documents"] == ["evil.pdf"]
    assert tools.list_documents("other")["documents"] == []
    assert not tools.read_pages("other", "evil.pdf")["ok"]
    assert not tools.download_file(WS, "../../../etc/passwd")["ok"]


def test_the_same_name_with_other_content_does_not_replace() -> None:
    put("a.txt", b"one")
    assert put("a.txt", b"one")["document"] == "a.txt"
    assert put("a.txt", b"two")["document"] == "a (2).txt"


def test_a_pdf_from_the_web_is_opened_and_a_page_is_not(monkeypatch) -> None:
    monkeypatch.setattr(tools, "download", lambda url: brochure() if url.endswith("pdf") else b"<html>no</html>")
    assert tools.open_document(WS, "https://a.org/x/Car%20File.pdf")["pages"] == 3
    assert "web page" in tools.open_document(WS, "https://a.org/x")["error"]


def test_fetch_webpage_reads_a_pdf(monkeypatch) -> None:
    from server.tools import utility

    mcp = _CaptureMCP()
    register_utility_tools(mcp)
    monkeypatch.setattr(utility, "download", lambda url: brochure())
    text = mcp._tools["fetch_webpage"]("https://a.org/b.pdf")
    assert text.startswith("Content from https://a.org/b.pdf") and "[Page 1]" in text and "six airbags" in text


def test_fetch_webpage_names_linked_files_and_says_when_scripts_make_the_page(monkeypatch) -> None:
    from server.tools import utility

    mcp = _CaptureMCP()
    register_utility_tools(mcp)
    monkeypatch.setattr(utility, "download", lambda url: b"<p>Hi</p><a href='/f/b.pdf?x=1'>Brochure</a><a href='/n'>No</a>")
    text = mcp._tools["fetch_webpage"]("https://a.org/x/")
    assert "with scripts" in text and text.endswith("Brochure: https://a.org/f/b.pdf?x=1")


def test_fetch_webpage_does_not_look_into_the_local_network() -> None:
    mcp = _CaptureMCP()
    register_utility_tools(mcp)
    assert "local network" in mcp._tools["fetch_webpage"]("http://127.0.0.1:5433/")


# ── Pictures ──

def test_pictures_of_a_document_can_be_seen_cropped_and_shown() -> None:
    put("b.pdf", brochure())
    pages = tools.find_document_pictures(WS, "b.pdf")["found"]
    grey = pages[1]["pictures"][0]
    assert "Galaxy Grey" in grey["near"] and pages[1]["whole_page"] != grey["id"]
    got = tools.get_picture(WS, grey["id"], 600)
    image = Image.open(io.BytesIO(base64.b64decode(got["jpeg"])))
    assert image.width == 600 and abs(image.getpixel((300, 100))[0] - 128) < 6 and got["page"] == 2
    part = tools.crop_picture(WS, grey["id"], 0, 0, 50, 50)
    assert part["id"] not in (grey["id"], pages[1]["whole_page"])
    half = tools.get_picture(WS, part["id"], 600)
    assert half["width"] <= 300
    # Looking for the pictures again gives the same ids, not the cropped one
    assert tools.find_document_pictures(WS, "b.pdf")["found"][1]["pictures"][0]["id"] == grey["id"]
    assert not tools.crop_picture(WS, grey["id"], 50, 0, 10, 50)["ok"]
    sheet = tools.picture_sheet(WS, [grey["id"], part["id"], "p99"])
    assert sheet["shown"] == [grey["id"], part["id"]] and "p99" in sheet["failed"]


PAGE = b"""<title>XUV 3XO</title><meta property="og:image" content="/main.jpg"><img src="/logo.png">
<img src="data:x" data-src="/car/galaxy-grey-front.jpg" alt="Front">
<img srcset="/s.webp 300w, /large-red.webp 1200w"><script>var c={"u":"https:\\/\\/cdn.a.org\\/col\\/ax5l_galaxy_grey.png"}</script>"""


def test_pictures_of_a_web_page_also_from_its_scripts_the_likely_first(monkeypatch) -> None:
    monkeypatch.setattr(pictures, "download", lambda url: PAGE if url == "https://a.org/x" else picture("gray", form="JPEG"))
    found = tools.find_web_pictures(WS, "https://a.org/x", "AX5L galaxy grey")["found"]
    assert [f["file"] for f in found[:2]] == ["ax5l_galaxy_grey.png", "galaxy-grey-front.jpg"]
    assert {"main.jpg", "large-red.webp"} <= {f["file"] for f in found} and "logo.png" not in str(found)
    got = tools.get_picture(WS, found[0]["id"])
    assert got["url"] == "https://cdn.a.org/col/ax5l_galaxy_grey.png" and got["from"] == "https://a.org/x"


def test_a_picture_that_is_none_is_refused(monkeypatch) -> None:
    ids = pictures._keep(WS, [{"url": "https://a.org/a.png", "title": "", "from": "https://a.org"}])
    monkeypatch.setattr(pictures, "download", lambda url: b"<html>blocked</html>")
    assert "usable picture" in tools.get_picture(WS, ids[0])["error"]
    monkeypatch.setattr(pictures, "download", lambda url: picture(size=(20, 20)))
    assert "too small" in tools.get_picture(WS, ids[0])["error"]


# ── Writing ──

TEXT = """# Trip plan

Leave **early** and take the *old* road.

- Water
  - two bottles
- Maps

1. Pune
2. Goa

| Day | Place |
|---|---|
| 1 | Satara |
| 2 | नमस्ते |

\\pagebreak

## Second page
Done."""


def test_a_word_file_has_real_headings_lists_and_tables() -> None:
    answer = tools.create_document(WS, "Trip: plan?", TEXT)
    assert answer["document"] == "Trip plan.docx" and answer["pages"] == 2
    document = docx.Document(io.BytesIO(base64.b64decode(tools.download_file(WS, "Trip plan.docx")["content"])))
    styles = {p.text: p.style.name for p in document.paragraphs}
    assert styles["Trip plan"] == "Heading 1" and styles["Water"] == "List Bullet" and styles["two bottles"] == "List Bullet 2"
    assert styles["Pune"] == "List Number" and document.tables[0].cell(1, 1).text == "Satara"
    assert [r.text for r in document.paragraphs[1].runs if r.bold] == ["early"]
    assert "नमस्ते" in str(tools.read_pages(WS, "Trip plan.docx"))


def test_a_pdf_is_made_from_the_same_text() -> None:
    tools.create_document(WS, "Trip", TEXT, "pdf")
    text = str(tools.read_pages(WS, "Trip.pdf")["text"])
    assert "Leave early" in text and "Satara" in text and "Second page" in text and "**" not in text


SLIDES = [{"title": "Shade", "bullets": ["Cools streets", "Costs little"], "notes": "Smile"},
          {"title": "Numbers", "table": [["City", "Temp"], ["Pune", "31"]]}]


def test_slides_are_made_changed_and_checked() -> None:
    put("b.pdf", brochure())
    grey = tools.find_document_pictures(WS, "b.pdf", "2")["found"][0]["pictures"][0]["id"]
    assert tools.create_presentation(WS, "Talk", [*SLIDES, {"title": "Car", "bullets": ["Grey"], "picture": grey}])["pages"] == 3
    answer = tools.edit_document(WS, "Talk.pptx", replace=[{"old": "Pune", "new": "Delhi"}, {"old": "Costs", "new": "Needs"}],
                                 remove_slides=[3], add_slides=[{"title": "End"}])
    assert answer["changed"] == {"replaced": {"Pune": 1, "Costs": 1}, "removed_slides": [3], "added_slides": 1}
    deck = pptx.Presentation(io.BytesIO(base64.b64decode(tools.download_file(WS, "Talk.pptx")["content"])))
    assert [s.shapes.title.text for s in deck.slides] == ["Shade", "Numbers", "End"]
    pages = tools.read_pages(WS, "Talk.pptx")
    whole = tools.document_pages(WS, "Talk.pptx", 2)
    assert [p["page"] for p in whole["text"]] == [2, 3] and "Smile" in tools.document_pages(WS, "Talk.pptx")["text"][0]["text"]
    assert pages["text"][0]["speaker_notes"] == "Smile" and "Delhi" in pages["text"][1]["text"]
    assert "Split it" in tools.create_presentation(WS, "x", [{"title": "t", "bullets": ["a"] * 12}])["error"]


def test_words_are_replaced_across_runs_and_keep_their_form() -> None:
    document = docx.Document()
    paragraph = document.add_paragraph("Dear ")
    paragraph.add_run("Mr ").bold = True
    paragraph.add_run("Sha").italic = True
    paragraph.add_run("rma, hello")
    document.add_table(1, 1).cell(0, 0).text = "Mr Sharma"
    out = io.BytesIO()
    document.save(out)
    put("letter.docx", out.getvalue())
    answer = tools.edit_document(WS, "letter.docx", replace=[{"old": "Mr Sharma", "new": "Ms Rao"}], append="## More\nText",
                                 new_name="letter to Rao")
    assert answer["changed"]["replaced"] == {"Mr Sharma": 2} and answer["document"] == "letter to Rao.docx"
    new = docx.Document(io.BytesIO(base64.b64decode(tools.download_file(WS, "letter to Rao.docx")["content"])))
    assert new.paragraphs[0].text == "Dear Ms Rao, hello" and new.paragraphs[0].runs[1].bold
    assert new.paragraphs[-1].text == "Text"
    assert "not in the file" in tools.edit_document(WS, "letter.docx", replace=[{"old": "Nobody", "new": "x"}])["error"]


def test_pages_are_joined_and_reordered() -> None:
    put("b.pdf", brochure())
    tools.create_document(WS, "t", "Hello page", "pdf")
    answer = tools.combine_pdf(WS, [{"document": "t.pdf"}, {"document": "b.pdf", "pages": "2-3,1"}], "All")
    assert answer["pages"] == 4 and "six airbags" in tools.read_pages(WS, "All.pdf", "4")["text"][0]["text"]


def test_a_dataset_becomes_a_csv_file() -> None:
    data_tools.save_dataset(WS, "cars", "name,price\nA,1\n=1+1,2", "me")
    assert tools.export_csv(WS, "cars")["document"] == "cars.csv"
    text = base64.b64decode(tools.download_file(WS, "cars.csv")["content"]).decode("utf-8-sig")
    assert text.splitlines() == ["name,price", "A,1", "'=1+1,2"]


# ── LibreOffice ──

@needs_office
def test_old_powerpoint_files_are_read_changed_and_converted() -> None:
    old = office.convert(writing.new_pptx(SLIDES, lambda p: b""), ".pptx", "ppt")
    assert files.suffix_of(old, "x") == ".ppt"
    assert put("old.ppt", old)["pages"] == 2
    assert "Pune" in str(tools.read_pages(WS, "old.ppt"))
    changed = tools.edit_document(WS, "old.ppt", replace=[{"old": "Pune", "new": "Delhi"}])
    assert changed["document"] == "old.pptx" and "Delhi" in str(tools.read_pages(WS, "old.pptx"))
    assert tools.convert_document(WS, "old.ppt", "pdf")["document"] == "old.pdf"
    assert "slides by itself" in tools.convert_document(WS, "old.pdf", "pptx")["error"]


@needs_office
def test_an_old_excel_file_is_read() -> None:
    import openpyxl

    book, out = openpyxl.Workbook(), io.BytesIO()
    book.active.append(["City", "Temp"])
    book.active.append(["Pune", 31])
    book.save(out)
    old = office.convert(out.getvalue(), ".xlsx", "xls")
    answer = data_tools.import_file(WS, "Cities.xls", base64.b64encode(old).decode())
    assert answer["ok"] and answer["tables"][0]["first_rows"] == [["Pune", 31]] and answer["workbook"] == "Cities.xlsx"
    assert tools.convert_document(WS, "Cities.xlsx", "pdf")["pages"] == 1


def test_without_writer_word_files_work_and_old_ones_say_what_is_missing(monkeypatch) -> None:
    monkeypatch.setattr(office, "has_writer", lambda: False)
    assert tools.create_document(WS, "a", TEXT)["pages"] == 2
    assert "libreoffice-writer" in tools.create_document(WS, "b", TEXT, "doc")["error"]


@pytest.mark.skipif(not (os.getenv("TEST_SOFFICE_WRITER") or office.has_writer()), reason="needs LibreOffice Writer")
def test_old_word_files_with_writer(monkeypatch) -> None:
    if os.getenv("TEST_SOFFICE_WRITER"):
        monkeypatch.setattr(settings, "excel_soffice_binary", os.environ["TEST_SOFFICE_WRITER"])
    assert tools.create_document(WS, "Old", TEXT, "doc")["pages"] == 2
    old = base64.b64decode(tools.download_file(WS, "Old.doc")["content"])
    assert files.suffix_of(old, "x") == ".doc" and "Satara" in str(tools.read_pages(WS, "Old.doc"))
    assert tools.edit_document(WS, "Old.doc", append="New end")["document"] == "Old.docx"
    assert "New end" in str(tools.read_pages(WS, "Old.docx"))
    assert len(tools.document_pages(WS, "Old.doc")["text"]) == 2


@needs_office
def test_a_file_cannot_make_the_server_load_an_address(tmp_path) -> None:
    """A linked picture is not fetched when the file is converted."""
    import http.server
    import threading

    asked = []

    class Handler(http.server.BaseHTTPRequestHandler):
        def do_GET(self):
            asked.append(self.path)
            self.send_error(404)
        do_HEAD = do_OPTIONS = do_GET

        def log_message(self, *a):
            pass

    server = http.server.HTTPServer(("127.0.0.1", 0), Handler)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    url = f"http://127.0.0.1:{server.server_port}/x.png"
    page = f'<html><body><p>Hi</p><img src="{url}"></body></html>'
    odp = f"""<?xml version="1.0"?><office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"
 xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" office:version="1.2"
 office:mimetype="application/vnd.oasis.opendocument.presentation"><office:body><office:presentation><draw:page>
 <draw:frame svg:width="5cm" svg:height="5cm"><draw:image xlink:href="{url}"/></draw:frame></draw:page>
 </office:presentation></office:body></office:document>"""
    assert page and office.convert(odp.encode(), ".fodp", "pdf").startswith(b"%PDF")
    server.shutdown()
    assert asked == []


# ── RaV-IDP ──

def test_the_check_is_offered_only_if_it_can_run(monkeypatch) -> None:
    def names() -> set:
        checked.python.cache_clear()
        mcp = _CaptureMCP()
        tools.register_document_tools(mcp)
        return set(mcp._tools)

    monkeypatch.setattr(settings, "rav_idp_python", "/nowhere/python")
    assert "extract_with_check" not in names()
    monkeypatch.setattr(settings, "rav_idp_python", shutil.which("python3"))
    assert "extract_with_check" in names()
    checked.python.cache_clear()


def test_large_uploads_fit_into_one_request():
    from server.app import mcp

    assert mcp.settings.max_request_body_size > 50 * 2**20 * 4 / 3
