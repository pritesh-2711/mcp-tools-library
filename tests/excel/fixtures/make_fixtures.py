"""Builds small sample .xlsx fixtures used by the test suite, via openpyxl (not the
live engine) so fixtures are cheap to regenerate and don't depend on LibreOffice.
"""

from __future__ import annotations

import struct
import zlib
from pathlib import Path

from openpyxl import Workbook
from openpyxl.drawing.image import Image

FIXTURES_DIR = Path(__file__).parent


def _png_chunk(chunk_type: bytes, data: bytes) -> bytes:
    return struct.pack(">I", len(data)) + chunk_type + data + struct.pack(">I", zlib.crc32(chunk_type + data))


def _write_minimal_png(path: Path, width: int = 4, height: int = 4, color: tuple[int, int, int] = (200, 50, 50)) -> None:
    """A tiny valid PNG built with stdlib only (no Pillow dependency needed just
    to give the shape-enumeration test fixture something image-like to find).
    """
    raw = b"".join(b"\x00" + bytes(color) * width for _ in range(height))
    compressed = zlib.compress(raw)
    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    png = b"\x89PNG\r\n\x1a\n" + _png_chunk(b"IHDR", ihdr) + _png_chunk(b"IDAT", compressed) + _png_chunk(b"IEND", b"")
    path.write_bytes(png)


def build_sales_workbook(path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sales"
    ws.append(["Region", "Product", "Units", "Revenue"])
    rows = [
        ("North", "Widget", 10, 100.0),
        ("North", "Gadget", 5, 75.0),
        ("South", "Widget", 8, 80.0),
        ("South", "Gadget", 12, 180.0),
        ("East", "Widget", 3, 30.0),
        ("East", "Gadget", 20, 300.0),
    ]
    for row in rows:
        ws.append(row)
    wb.save(path)
    return path


def build_forecast_workbook(path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Trend"
    ws.append(["Month", "Sales"])
    for i, sales in enumerate([100, 110, 121, 128, 140, 155], start=1):
        ws.append([i, sales])
    wb.save(path)
    return path


def build_loan_workbook(path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Loan"
    ws["A1"] = "Principal"
    ws["B1"] = 10000
    ws["A2"] = "Rate"
    ws["B2"] = 0.05
    ws["A3"] = "Years"
    ws["B3"] = 5
    ws["A4"] = "Payment"
    ws["B4"] = "=-PMT(B2,B3,B1)"
    wb.save(path)
    return path


def build_irregular_workbook(path: Path) -> Path:
    """A sheet with a title and an embedded image but no regular tabular data -
    stands in for dashboards/SmartArt-style sheets (plan.md constraint #5)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Dashboard"
    ws["B2"] = "Quarterly Overview"

    png_path = FIXTURES_DIR / "_logo.png"
    _write_minimal_png(png_path)
    ws.add_image(Image(str(png_path)), "A1")
    wb.save(path)
    return path


if __name__ == "__main__":
    build_sales_workbook(FIXTURES_DIR / "sales.xlsx")
    build_forecast_workbook(FIXTURES_DIR / "forecast.xlsx")
    build_loan_workbook(FIXTURES_DIR / "loan.xlsx")
    build_irregular_workbook(FIXTURES_DIR / "dashboard.xlsx")
    print("Fixtures written to", FIXTURES_DIR)
