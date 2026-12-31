"""Pictures from documents, web pages and a web search.

Every picture that is found gets a short id ("p7") in the conversation. The page of the user
shows a picture only through its id, so nothing can be shown that was not found.
"""

from __future__ import annotations

import base64
import io
import json
import re
import threading
from pathlib import Path
from typing import Any
from urllib.parse import unquote, urljoin, urlsplit

import httpx
import pymupdf
from PIL import Image, ImageDraw, ImageFont, UnidentifiedImageError

from ..data.reading import DataError, download
from . import files, reading

_LOCK = threading.Lock()
_MAX_KEPT = 400
_MIN_SHARE = 0.02          # of the page: smaller pictures are logos and icons
_MIN_PIXELS = 120
_MAX_PIXELS = 60_000_000
_TILE, _PER_ROW, _MAX_TILES = 380, 4, 12
_DECORATION = re.compile(r"logo|icon|sprite|favicon|placeholder|spinner|loader|avatar|pixel|blank|\.svg|\.gif", re.IGNORECASE)
_ADDRESS = re.compile(r"""(?:https?:)?(?:\\?/){1,2}[^\s"'<>()\\]*(?:\\/[^\s"'<>()\\]*)*\.(?:jpe?g|png|webp|avif)(?:\?[^\s"'<>()\\]*)?""",
                      re.IGNORECASE)
Image.MAX_IMAGE_PIXELS = _MAX_PIXELS


# ── What was found ───────────────────────────────────────────────────────────

def _book(workspace_id: str) -> Path:
    return files._folder(workspace_id) / ".pictures.json"


def _keep(workspace_id: str, found: list[dict[str, Any]]) -> list[str]:
    """Remember pictures and return their ids. The same picture keeps its id."""
    with _LOCK:
        book = _book(workspace_id)
        known: dict[str, dict] = json.loads(book.read_text(encoding="utf-8")) if book.is_file() else {}
        by_place = {_place(p): i for i, p in known.items()}
        next_number = max((int(i[1:]) for i in known), default=0) + 1
        ids = []
        for picture in found:
            place = _place(picture)
            if place not in by_place:
                by_place[place] = f"p{next_number}"
                next_number += 1
            known[by_place[place]] = picture
            ids.append(by_place[place])
        kept = dict(list(known.items())[-_MAX_KEPT:])
        book.write_text(json.dumps(kept, ensure_ascii=False), encoding="utf-8")
    return ids


def _place(p: dict[str, Any]) -> str:
    place = p["url"] if "url" in p else f"{p['document']}|{p['page']}|{p.get('area')}"
    return f"{place}|{p.get('crop')}"


def _known(workspace_id: str, picture: str) -> dict[str, Any]:
    book = _book(workspace_id)
    known = json.loads(book.read_text(encoding="utf-8")) if book.is_file() else {}
    if picture.strip() not in known:
        raise DataError(f'There is no picture "{picture}". Use the ids from the results, for example "p3".')
    return known[picture.strip()]


# ── Finding ──────────────────────────────────────────────────────────────────

def in_document(workspace_id: str, name: str, wanted: str) -> dict[str, Any]:
    """The pictures on some pages of a document, with the text beside them."""
    path = files.path_of(workspace_id, name)
    pages, found, places = [], [], []
    with reading.opened(files.as_pdf(path)) as document:
        for number in reading.page_numbers(wanted, document.page_count, 40):
            page = document[number - 1]
            whole = {"document": path.name, "page": number, "area": None}
            entry: dict[str, Any] = {"page": number, "text": " ".join(page.get_text(sort=True).split())[:220], "pictures": []}
            found.append(whole)
            places.append((entry, None))
            for box in _boxes(page):
                area = [round(v, 1) for v in box]
                found.append({"document": path.name, "page": number, "area": area})
                places.append((entry, {"share_of_page": f"{100 * abs(box) / abs(page.rect):.0f}%", "near": _near(page, box)}))
            pages.append(entry)
        count = document.page_count
    for picture, (entry, facts) in zip(_keep(workspace_id, found), places):
        if facts is None:
            entry["whole_page"] = picture
        else:
            entry["pictures"].append({"id": picture, **facts})
    return {"document": path.name, "pages": count, "found": pages}


def _boxes(page: Any) -> list[pymupdf.Rect]:
    boxes: list[pymupdf.Rect] = []
    for info in page.get_image_info():
        box = pymupdf.Rect(info["bbox"]) & page.rect
        if box.is_empty or abs(box) < _MIN_SHARE * abs(page.rect) or abs(box) > 0.97 * abs(page.rect):
            continue
        if not any(abs(box & other) > 0.9 * abs(box) and abs(box) > 0.8 * abs(other) for other in boxes):
            boxes.append(box)
    return sorted(boxes, key=lambda b: -abs(b))[:12]


def _near(page: Any, box: pymupdf.Rect) -> str:
    """The text on and closely around a picture: usually its caption."""
    around = pymupdf.Rect(box.x0 - 10, box.y0 - 25, box.x1 + 10, box.y1 + 45) & page.rect
    return " ".join(page.get_textbox(around).split())[:160]


def on_web_page(workspace_id: str, url: str, about: str) -> dict[str, Any]:
    """The pictures of a web page, also those that its scripts would load."""
    from bs4 import BeautifulSoup

    content = download(url)
    if (kind := _picture_kind(content)) is not None:
        ids = _keep(workspace_id, [{"url": url, "title": Path(urlsplit(url).path).name or kind, "from": url}])
        return {"url": url, "found": [{"id": ids[0], "text": "The address is a picture itself."}]}
    soup = BeautifulSoup(content, "html.parser")
    title = soup.title.get_text(strip=True)[:150] if soup.title else ""
    texts: dict[str, str] = {}

    def add(address: str, text: str = "") -> None:
        address = address.replace("\\/", "/").strip()
        full = urljoin(url, address)
        if urlsplit(full).scheme in ("http", "https") and not _DECORATION.search(full):
            texts[full] = texts.get(full) or " ".join(text.split())[:160]

    for meta in soup.select('meta[property="og:image"], meta[name="twitter:image"]'):
        add(meta.get("content", ""), f"main picture of the page: {title}")
    for tag in soup.find_all(["img", "source"]):
        text = tag.get("alt") or tag.get("title") or ""
        if not text and (figure := tag.find_parent("figure")):
            text = figure.get_text(" ", strip=True)
        listed = tag.get("srcset") or tag.get("data-srcset") or ""
        if listed:
            add(max((p.split() for p in listed.split(",") if p.split()), key=_width)[0], text)
        for key in ("data-src", "data-original", "data-lazy", "data-lazy-src", "src"):
            if (address := tag.get(key)) and not address.startswith("data:"):
                add(address, text)
                break
    for address in _ADDRESS.findall(content.decode("utf-8", "ignore")):
        add(address)
    words = re.findall(r"[^\W_]+", about.casefold())

    def fits(item: tuple[str, str]) -> int:
        said = re.sub(r"[^a-z0-9\u0900-\u097f]+", " ", f"{unquote(item[0])} {item[1]}".casefold())
        return sum(w in said for w in words)

    best = sorted(texts.items(), key=fits, reverse=True)[:30]
    ids = _keep(workspace_id, [{"url": a, "title": t or title, "from": url} for a, t in best])
    result = {"url": url, "title": title, "of": len(texts), "found": [
        {"id": i, "file": unquote(urlsplit(a).path.rsplit("/", 1)[-1])[:100], "text": t} for i, (a, t) in zip(ids, best)]}
    if not best:
        result["note"] = "The page has no pictures in its source. Try another page, search_pictures, or a PDF of the same site."
    return result


def _width(entry: list[str]) -> float:
    try:
        return float(entry[1].rstrip("wx")) if len(entry) > 1 else 0
    except ValueError:
        return 0


def by_search(workspace_id: str, query: str, api_key: str, include_domains: list[str] | None) -> dict[str, Any]:
    """Search the web for pictures."""
    payload: dict[str, Any] = {"api_key": api_key, "query": query, "search_depth": "basic", "max_results": 8,
                               "include_images": True, "include_image_descriptions": True}
    if include_domains:
        payload["include_domains"] = include_domains
    try:
        response = httpx.post("https://api.tavily.com/search", json=payload, timeout=30)
        response.raise_for_status()
        data = response.json()
    except httpx.HTTPStatusError as exc:
        raise DataError(f"The search failed: HTTP {exc.response.status_code}.") from None
    except (httpx.HTTPError, ValueError) as exc:
        raise DataError(f"The search failed: {type(exc).__name__}.") from None
    images = [i if isinstance(i, dict) else {"url": i} for i in data.get("images") or []]
    images = [i for i in images if urlsplit(i.get("url") or "").scheme in ("http", "https")]
    ids = _keep(workspace_id, [{"url": i["url"], "title": (i.get("description") or query)[:200], "from": i["url"]} for i in images])
    return {"query": query,
            "found": [{"id": n, "site": urlsplit(i["url"]).hostname, "text": (i.get("description") or "")[:250]}
                      for n, i in zip(ids, images)],
            "pages": [{"title": r.get("title", ""), "url": r.get("url", "")} for r in data.get("results") or []]}


# ── The pictures themselves ──────────────────────────────────────────────────

def _picture_kind(content: bytes) -> str | None:
    if content[:3] == b"\xff\xd8\xff":
        return "jpeg"
    if content.startswith(b"\x89PNG"):
        return "png"
    if content[:4] == b"RIFF" and content[8:12] == b"WEBP":
        return "webp"
    return "avif" if content[4:12] == b"ftypavif" else None


def _load(workspace_id: str, picture: dict[str, Any], width: int) -> Image.Image:
    if "url" in picture:
        try:
            image = Image.open(io.BytesIO(download(picture["url"])))
            image.load()
        except (UnidentifiedImageError, OSError, Image.DecompressionBombError):
            raise DataError("The address does not lead to a usable picture.") from None
        if min(image.size) < _MIN_PIXELS:
            raise DataError("The picture is too small to show.")
        if image.mode in ("RGBA", "LA", "P"):   # on white, as on the page it comes from
            image = image.convert("RGBA")
            image = Image.alpha_composite(Image.new("RGBA", image.size, "white"), image)
        image = image.convert("RGB")
    else:
        pdf = files.as_pdf(files.path_of(workspace_id, picture["document"]))
        with reading.opened(pdf) as document:
            if picture["page"] > document.page_count:
                raise DataError("The document has changed. Look for its pictures again.")
            page = document[picture["page"] - 1]
            box = pymupdf.Rect(picture["area"]) if picture["area"] else page.rect
            scale = max(0.2, min(6.0, width / box.width))
            pixels = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), clip=box, alpha=False)
            image = Image.frombytes("RGB", (pixels.width, pixels.height), pixels.samples)
    if crop := picture.get("crop"):
        w, h = image.size
        image = image.crop((int(crop[0] * w / 100), int(crop[1] * h / 100), int(crop[2] * w / 100), int(crop[3] * h / 100)))
    image.thumbnail((width, width))
    return image


def _jpeg(image: Image.Image, quality: int = 86) -> str:
    out = io.BytesIO()
    image.save(out, "JPEG", quality=quality, optimize=True)
    return base64.b64encode(out.getvalue()).decode()


def crop(workspace_id: str, picture: str, left: float, top: float, right: float, bottom: float) -> dict[str, Any]:
    """Cut a part out of a picture. It becomes a picture of its own."""
    if not (0 <= left < right <= 100 and 0 <= top < bottom <= 100) or right - left < 3 or bottom - top < 3:
        raise DataError("Give the edges in percent of the picture, from 0 to 100, left before right and top before bottom.")
    old = _known(workspace_id, picture)
    l0, t0, r0, b0 = old.get("crop") or (0, 0, 100, 100)
    w, h = (r0 - l0) / 100, (b0 - t0) / 100
    return {"id": _keep(workspace_id, [
        {**old, "crop": [l0 + left * w, t0 + top * h, l0 + right * w, t0 + bottom * h]}])[0]}


def get(workspace_id: str, picture: str, width: int) -> dict[str, Any]:
    """One picture as JPEG, and where it is from."""
    known = _known(workspace_id, picture)
    image = _load(workspace_id, known, max(200, min(1800, width)))
    result = {"id": picture, "jpeg": _jpeg(image), "width": image.width, "height": image.height,
              "title": known.get("title", "")}
    if "url" in known:
        return {**result, "url": known["url"], "from": known["from"]}
    return {**result, "document": known["document"], "page": known["page"]}


def sheet(workspace_id: str, pictures: list[str]) -> dict[str, Any]:
    """Several pictures on one sheet, each with its id, so that a model can look at all of them at once."""
    tiles, failed = [], {}
    for picture in list(dict.fromkeys(pictures))[:_MAX_TILES]:
        try:
            tiles.append((picture, _load(workspace_id, _known(workspace_id, picture), 1400 if len(pictures) == 1 else _TILE)))
        except DataError as exc:
            failed[picture] = str(exc)
    if not tiles:
        raise DataError(f"None of the pictures could be loaded: {next(iter(failed.values()), 'no ids were given')}")
    if len(tiles) == 1:
        return {"jpeg": _jpeg(tiles[0][1]), "shown": [tiles[0][0]], "failed": failed}
    font, label = ImageFont.load_default(24), 34
    per_row = min(_PER_ROW, len(tiles))
    rows = [tiles[i:i + per_row] for i in range(0, len(tiles), per_row)]
    heights = [max(t.height for _, t in row) + label for row in rows]
    paper = Image.new("RGB", (per_row * (_TILE + 10), sum(heights) + 10 * len(rows)), "white")
    draw, y = ImageDraw.Draw(paper), 0
    for row, height in zip(rows, heights):
        for i, (picture, tile) in enumerate(row):
            draw.text((i * (_TILE + 10) + 6, y + 3), picture, fill="black", font=font)
            paper.paste(tile, (i * (_TILE + 10), y + label))
        y += height + 10
    return {"jpeg": _jpeg(paper, 80), "shown": [p for p, _ in tiles], "failed": failed}
