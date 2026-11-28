"""unifyxl - one API for xlsx (openpyxl) and xls (xlrd + xlwt).

Example::

    import unifyxl
    from unifyxl import Font, Border

    wb = unifyxl.load_workbook("report.xls")   # or .xlsx
    ws = wb.active
    cell = ws["B2"]
    print(cell.value, cell.bg_color, cell.font.bold, ws.merged_ranges)

    cell.bg_color = "FFFF00"
    cell.font = cell.font.replace(bold=True, color="FF0000")
    ws.merge_cells("A1:C1")
    wb.save("report.xlsx")                       # converts to xlsx
"""

from __future__ import annotations

import os
from typing import IO

from ._base import Cell, Workbook, Worksheet
from .exceptions import (
    FormatLimitError,
    MergedCellError,
    UnifyXLError,
    UnsupportedFormatError,
)
from .styles import (
    THEME_COLOR_NAMES,
    Alignment,
    Border,
    CellStyle,
    Color,
    ColorLike,
    Fill,
    Font,
    Side,
    normalize_color,
)
from .utils import CellRange, column_index, column_letter, coordinate, parse_coordinate

__all__ = [
    "THEME_COLOR_NAMES", "Alignment", "Border", "Cell", "CellRange", "CellStyle",
    "Color", "ColorLike", "Fill", "Font",
    "FormatLimitError", "MergedCellError", "Side", "UnifyXLError",
    "UnsupportedFormatError", "Workbook", "Worksheet", "column_index",
    "column_letter", "coordinate", "detect_format", "load_workbook",
    "new_workbook", "normalize_color", "parse_coordinate",
]

_OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_ZIP_MAGIC = b"PK\x03\x04"


def detect_format(source: str | os.PathLike | IO[bytes]) -> str:
    """Return "xlsx" or "xls" judging by the file contents (not the name)."""
    if isinstance(source, (str, os.PathLike)):
        with open(source, "rb") as f:
            head = f.read(8)
    else:
        pos = source.tell()
        head = source.read(8)
        source.seek(pos)
    if head.startswith(_ZIP_MAGIC):
        return "xlsx"
    if head == _OLE2_MAGIC:
        return "xls"
    raise UnsupportedFormatError("not an xlsx or xls file")


def load_workbook(
    source: str | os.PathLike | IO[bytes],
    *,
    data_only: bool = False,
) -> Workbook:
    """Open an xlsx/xlsm or xls file.  The format is detected from the contents.

    ``data_only`` (xlsx only) returns cached formula results instead of
    formulas.  xls files always yield cached results because xlrd cannot read
    formulas.
    """
    fmt = detect_format(source)
    if fmt == "xlsx":
        from ._xlsx import XlsxWorkbook

        return XlsxWorkbook.load(source, data_only=data_only)
    from ._xls import XlsWorkbook

    return XlsWorkbook.load(source)


def new_workbook(format: str = "xlsx", *, _empty: bool = False) -> Workbook:
    """Create an empty workbook ("xlsx" or "xls") with one sheet named "Sheet"."""
    if format == "xlsx":
        from ._xlsx import XlsxWorkbook

        return XlsxWorkbook.new(with_sheet=not _empty)
    if format == "xls":
        from ._xls import XlsWorkbook

        return XlsWorkbook.new(with_sheet=not _empty)
    raise ValueError(f"unknown format: {format!r} (expected 'xlsx' or 'xls')")
