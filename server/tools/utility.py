"""Stateless MCP utility tools migrated from the application tool layer."""

from __future__ import annotations

import math
import os
import re
from typing import Any

import httpx
from mcp.server.fastmcp import FastMCP

from ..config import settings
from .data.reading import DataError, download

_TAVILY_BASE_URL = "https://api.tavily.com"
_DEFAULT_SEARCH_DEPTH = "advanced"
_DEFAULT_MAX_RESULTS = 5
_FILE_PAGES = 12
_LITTLE_TEXT = 600
_MAX_CONTENT_CHARS = 8000

_SAFE_MATH_GLOBALS: dict[str, Any] = {"__builtins__": {}}
_SAFE_MATH_LOCALS: dict[str, Any] = {
    name: getattr(math, name)
    for name in dir(math)
    if not name.startswith("_")
}


def _get_tavily_api_key() -> str:
    key = settings.tavily_api_key or os.getenv("TAVILY_API_KEY", "")
    if not key:
        raise ValueError(
            "TAVILY_API_KEY is not set. Add it to mcp-tools-library/.env "
            "or the process environment."
        )
    return key


def _linked_files(soup: Any, url: str) -> list[str]:
    """PDF, Word, PowerPoint and Excel files that a page links to."""
    from urllib.parse import urljoin

    found: dict[str, str] = {}
    for link in soup.find_all("a", href=True):
        address = urljoin(url, link["href"].strip())
        if re.search(r"\.(pdf|docx?|pptx?|xlsx?|csv)([?#]|$)", address, re.IGNORECASE):
            found.setdefault(address, " ".join(link.get_text(" ", strip=True).split())[:100])
    return [f"{text or 'file'}: {address}" for address, text in list(found.items())[:20]]


def _document_text(data: bytes, url: str) -> str:
    """The first pages of a file, each with its number."""
    from .documents import files, reading

    pages, count = reading.read(files.to_pdf(data, files.suffix_of(data, url)), f"1-{_FILE_PAGES}")
    texts = [f"[Page {p.number}{', by text recognition' if p.by_ocr else ''}]\n{p.text or '(only pictures)'}" for p in pages]
    if count > len(pages):
        texts.append(f"[The file has {count} pages. Use open_document for the others.]")
    return "\n\n".join(texts)


def register_utility_tools(mcp: FastMCP) -> None:
    @mcp.tool()
    def calculate(expression: str) -> str:
        """Evaluate a mathematical expression with Python math functions."""

        expression = expression.strip()
        if re.search(r"[;]|import|exec|eval|open|os\.|sys\.", expression):
            return "Expression rejected: contains disallowed keywords or operators."

        try:
            result = eval(expression, _SAFE_MATH_GLOBALS, _SAFE_MATH_LOCALS)  # noqa: S307
        except ZeroDivisionError:
            return "Error: division by zero."
        except (SyntaxError, NameError, TypeError, ValueError) as exc:
            return f"Could not evaluate expression: {exc}"
        except Exception as exc:
            return f"Unexpected error: {exc}"

        if isinstance(result, float):
            return f"{result:.10g}"
        return str(result)

    @mcp.tool()
    def web_search(
        query: str,
        max_results: int = _DEFAULT_MAX_RESULTS,
        include_domains: list[str] | None = None,
        search_depth: str = _DEFAULT_SEARCH_DEPTH,
    ) -> str:
        """Search the web for current information using Tavily."""

        try:
            api_key = _get_tavily_api_key()
        except ValueError as exc:
            return str(exc)

        max_results = min(max(max_results, 1), 10)
        payload: dict[str, Any] = {
            "api_key": api_key,
            "query": query,
            "search_depth": search_depth,
            "max_results": max_results,
            "include_answer": True,
            "include_raw_content": False,
        }
        if include_domains:
            payload["include_domains"] = include_domains

        try:
            with httpx.Client(timeout=30.0) as client:
                response = client.post(f"{_TAVILY_BASE_URL}/search", json=payload)
                response.raise_for_status()
                data = response.json()
        except httpx.HTTPStatusError as exc:
            return f"Search failed: HTTP {exc.response.status_code} from Tavily API."
        except httpx.RequestError as exc:
            return f"Search failed: Could not reach Tavily API. {exc}"

        results = data.get("results", [])
        if not results:
            return f"No results found for query: {query!r}"

        lines: list[str] = []
        if data.get("answer"):
            lines.append(f"Summary: {data['answer']}\n")

        for index, result in enumerate(results, 1):
            title = result.get("title", "No title")
            url = result.get("url", "")
            content = result.get("content", "")
            score = result.get("score", 0.0)
            lines.append(f"[{index}] {title}")
            lines.append(f"    URL: {url}")
            lines.append(f"    Relevance: {score:.2f}")
            if content:
                snippet = content[:300].replace("\n", " ")
                lines.append(f"    Excerpt: {snippet}...")
            lines.append("")

        return "\n".join(lines)

    @mcp.tool()
    def fetch_webpage(url: str, max_chars: int = _MAX_CONTENT_CHARS) -> str:
        """Read a web page, or the text of a PDF, Word or PowerPoint file on the web.

        For more than the first pages of a file, or for its pictures, use open_document.
        """

        if not url.startswith(("http://", "https://")):
            return f"Invalid URL: {url!r}. URL must start with http:// or https://"
        max_chars = min(max(max_chars, 1), 50000)
        try:
            data = download(url)
        except DataError as exc:
            return f"Failed to fetch page: {exc} ({url})"

        if data[:1024].lstrip().startswith(b"%PDF") or data[:2] == b"PK" or data[:4] == b"\xd0\xcf\x11\xe0":
            try:
                content = _document_text(data, url)
            except DataError as exc:
                return f"Failed to read the file: {exc} ({url})"
        else:
            from bs4 import BeautifulSoup

            soup = BeautifulSoup(data, "html.parser")
            linked = _linked_files(soup, url)
            for tag in soup(["script", "style", "nav", "footer", "header", "aside"]):
                tag.decompose()
            lines = soup.get_text(separator="\n", strip=True).splitlines()
            content = "\n".join(line for line in lines if line.strip())
            if len(content) < _LITTLE_TEXT:
                content += ("\n\n[This page builds its content with scripts, so its text is missing here. Look for a file or "
                            "another page with the same facts. find_web_pictures can still find its pictures.]")
            if linked:
                content = content[:max_chars] + "\n\n[Files linked on this page:]\n" + "\n".join(linked)
                max_chars = len(content)

        if len(content) > max_chars:
            content = content[:max_chars] + f"\n\n[Truncated at {max_chars} characters]"
        if not content.strip():
            return f"No readable text content found at {url}"
        return f"Content from {url}:\n\n{content}"
