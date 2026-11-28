"""Backend-independent Workbook / Worksheet / Cell API."""

from __future__ import annotations

import datetime as _dt
import math
import os
from abc import ABC, abstractmethod
from collections.abc import Iterator
from decimal import Decimal
from typing import IO, Any, overload

from .exceptions import FormatLimitError, MergedCellError
from .styles import (
    DEFAULT_THEME_COLORS,
    Alignment,
    Border,
    CellStyle,
    Color,
    ColorLike,
    Fill,
    Font,
)
from .utils import CellRange, check_row, column_index, coordinate, parse_coordinate

__all__ = ["Cell", "Workbook", "Worksheet"]

FORMATS = ("xlsx", "xls")
_MISSING: Any = object()
_INVALID_TITLE_CHARS = set("[]:*?/\\")

CellValue = (
    str | int | float | bool | _dt.datetime | _dt.date | _dt.time | _dt.timedelta | None
)
#: Error values.  Like openpyxl, assigning one of these strings creates an
#: error cell (in both formats).
ERROR_CODES = ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A")
MAX_STRING_LENGTH = 32767


def _check_value(value: object) -> CellValue:
    if isinstance(value, Decimal):
        value = float(value)
    if isinstance(value, float) and not math.isfinite(value):
        raise ValueError(f"Excel cannot store {value!r}")
    if isinstance(value, str) and len(value) > MAX_STRING_LENGTH:
        raise FormatLimitError(f"a cell holds at most {MAX_STRING_LENGTH} characters")
    if value is None or isinstance(
        value, (str, bool, int, float, _dt.date, _dt.time, _dt.timedelta)
    ):
        return value  # type: ignore[return-value]
    raise TypeError(f"unsupported cell value type: {type(value).__name__}")


_STYLE_PART_TYPES = {
    "font": Font, "fill": Fill, "border": Border, "alignment": Alignment, "number_format": str,
}


class Cell:
    """A lightweight handle to one cell.  It holds no data itself; every
    attribute access reads or writes the underlying worksheet."""

    __slots__ = ("_ws", "column", "row")

    def __init__(self, ws: Worksheet, row: int, column: int) -> None:
        self._ws = ws
        self.row = check_row(row)
        self.column = column_index(column)

    def __repr__(self) -> str:
        return f"<Cell {self._ws.title!r}!{self.coordinate}>"

    @property
    def worksheet(self) -> Worksheet:
        return self._ws

    @property
    def coordinate(self) -> str:
        return coordinate(self.row, self.column)

    # ---- value -------------------------------------------------------
    @property
    def value(self) -> CellValue:
        return self._ws._get_value(self.row, self.column)

    @value.setter
    def value(self, value: CellValue) -> None:
        rng = self._ws.merged_range_at(self.row, self.column)
        if rng is not None and rng.start != (self.row, self.column):
            raise MergedCellError(
                f"{self.coordinate} is inside merged range {rng.coord}; "
                f"only the top-left cell can hold a value"
            )
        self._ws._set_value(self.row, self.column, _check_value(value))

    # ---- style -------------------------------------------------------
    @property
    def style(self) -> CellStyle:
        return self._ws._get_style(self.row, self.column)

    @style.setter
    def style(self, style: CellStyle) -> None:
        if not isinstance(style, CellStyle):
            raise TypeError("style must be a CellStyle")
        self._ws._set_style(self.row, self.column, style)

    def _update_style(self, **changes: Any) -> None:
        ((name, value),) = changes.items()
        if not isinstance(value, _STYLE_PART_TYPES[name]):
            raise TypeError(f"{name} must be a {_STYLE_PART_TYPES[name].__name__}")
        self._ws._set_style_part(self.row, self.column, name, value)

    @property
    def font(self) -> Font:
        return self.style.font

    @font.setter
    def font(self, font: Font) -> None:
        self._update_style(font=font)

    @property
    def fill(self) -> Fill:
        return self.style.fill

    @fill.setter
    def fill(self, fill: Fill) -> None:
        self._update_style(fill=fill)

    @property
    def border(self) -> Border:
        return self.style.border

    @border.setter
    def border(self, border: Border) -> None:
        self._update_style(border=border)

    @property
    def alignment(self) -> Alignment:
        return self.style.alignment

    @alignment.setter
    def alignment(self, alignment: Alignment) -> None:
        self._update_style(alignment=alignment)

    @property
    def number_format(self) -> str:
        return self.style.number_format

    @number_format.setter
    def number_format(self, fmt: str) -> None:
        self._update_style(number_format=fmt)

    @property
    def bg_color(self) -> Color | None:
        """Background color of a solid fill, or ``None``."""
        return self.fill.background_color

    @bg_color.setter
    def bg_color(self, color: ColorLike | None) -> None:
        self.fill = Fill() if color is None else Fill.solid(color)

    # ---- merge info --------------------------------------------------
    @property
    def merged_range(self) -> CellRange | None:
        """The merged range containing this cell, if any."""
        return self._ws.merged_range_at(self.row, self.column)

    @property
    def is_merged(self) -> bool:
        return self.merged_range is not None

    @property
    def is_formula(self) -> bool:
        """True if the cell holds a formula (the value is then "=...").
        Always False for cells read from xls, since xlrd cannot read formulas."""
        return self._ws._is_formula(self.row, self.column)


class Worksheet(ABC):
    """Common worksheet API.  Rows and columns are 1-based."""

    def __init__(self, workbook: Workbook) -> None:
        self._workbook = workbook

    @property
    def workbook(self) -> Workbook:
        return self._workbook

    def __repr__(self) -> str:
        return f"<{type(self).__name__} {self.title!r}>"

    # ---- title -------------------------------------------------------
    @property
    def title(self) -> str:
        return self._get_title()

    @title.setter
    def title(self, value: str) -> None:
        if value == self.title:
            return
        self._workbook._check_title(value)
        self._set_title(value)

    @abstractmethod
    def _get_title(self) -> str: ...

    @abstractmethod
    def _set_title(self, value: str) -> None: ...

    # ---- backend primitives -----------------------------------------
    @abstractmethod
    def _get_value(self, row: int, col: int) -> CellValue: ...

    @abstractmethod
    def _set_value(self, row: int, col: int, value: CellValue, as_text: bool = False) -> None:
        """Store a value.  A str starting with "=" becomes a formula and one of
        ERROR_CODES an error, unless ``as_text`` is true."""

    @abstractmethod
    def _is_formula(self, row: int, col: int) -> bool: ...

    @abstractmethod
    def _is_error(self, row: int, col: int) -> bool: ...

    def _set_style_part(self, row: int, col: int, name: str, value: Any) -> None:
        """Change one part of a cell style (backends may override this to
        keep formatting the common model cannot express)."""
        self._set_style(row, col, self._get_style(row, col).replace(**{name: value}))

    @abstractmethod
    def _get_style(self, row: int, col: int) -> CellStyle: ...

    @abstractmethod
    def _set_style(self, row: int, col: int, style: CellStyle) -> None: ...

    @abstractmethod
    def _stored_cells(self) -> list[tuple[int, int]]:
        """Coordinates of all cells that carry a value or a style, sorted."""

    @abstractmethod
    def _merge(self, rng: CellRange) -> None: ...

    @abstractmethod
    def _unmerge(self, rng: CellRange) -> None: ...

    @property
    @abstractmethod
    def merged_ranges(self) -> list[CellRange]:
        """All merged ranges of this sheet (sorted)."""

    @abstractmethod
    def get_column_width(self, col: int | str) -> float | None:
        """Width in Excel character units, or ``None`` for the default."""

    @abstractmethod
    def set_column_width(self, col: int | str, width: float | None) -> None: ...

    @abstractmethod
    def get_row_height(self, row: int) -> float | None:
        """Height in points, or ``None`` for the default."""

    @abstractmethod
    def set_row_height(self, row: int, height: float | None) -> None: ...

    @abstractmethod
    def _custom_column_widths(self) -> dict[int, float]:
        """All columns with an explicit width."""

    @abstractmethod
    def _custom_row_heights(self) -> dict[int, float]:
        """All rows with an explicit height."""

    @property
    def freeze_panes(self) -> str | None:
        """Top-left cell of the scrollable area (e.g. "B2"), or ``None``."""
        return self._get_freeze_panes()

    @freeze_panes.setter
    def freeze_panes(self, value: str | None) -> None:
        if value is not None:
            r, c = parse_coordinate(value)
            value = None if (r, c) == (1, 1) else coordinate(r, c)
        self._set_freeze_panes(value)

    @abstractmethod
    def _get_freeze_panes(self) -> str | None: ...

    @abstractmethod
    def _set_freeze_panes(self, value: str | None) -> None: ...

    # ---- dimensions --------------------------------------------------
    @property
    def max_row(self) -> int:
        """Largest row index that has a cell or merged range (0 if empty)."""
        rows = [r for r, _ in self._stored_cells()]
        rows += [m.max_row for m in self.merged_ranges]
        return max(rows, default=0)

    @property
    def max_column(self) -> int:
        cols = [c for _, c in self._stored_cells()]
        cols += [m.max_col for m in self.merged_ranges]
        return max(cols, default=0)

    # ---- cell access -------------------------------------------------
    def cell(self, row: int, column: int | str, value: Any = _MISSING) -> Cell:
        c = Cell(self, row, column_index(column))
        if value is not _MISSING:
            c.value = value
        return c

    @overload
    def __getitem__(self, key: str) -> Cell | tuple[tuple[Cell, ...], ...]: ...
    @overload
    def __getitem__(self, key: tuple[int, int]) -> Cell: ...
    def __getitem__(self, key):
        """``ws["B2"]`` -> Cell, ``ws[2, 3]`` -> Cell,
        ``ws["A1:C2"]`` -> tuple of rows of cells."""
        if isinstance(key, tuple):
            return self.cell(*key)
        if ":" in key:
            rng = CellRange.parse(key)
            return tuple(
                tuple(Cell(self, r, c) for c in range(rng.min_col, rng.max_col + 1))
                for r in range(rng.min_row, rng.max_row + 1)
            )
        return Cell(self, *parse_coordinate(key))

    def __setitem__(self, key: str | tuple[int, int], value: CellValue) -> None:
        if isinstance(key, str) and ":" in key:
            raise TypeError("assign to a single cell, not a range")
        cell = self.cell(*key) if isinstance(key, tuple) else self[key]
        cell.value = value  # type: ignore[union-attr]

    def iter_rows(
        self,
        min_row: int = 1,
        max_row: int | None = None,
        min_col: int = 1,
        max_col: int | None = None,
        values_only: bool = False,
    ) -> Iterator[tuple[Any, ...]]:
        check_row(min_row)
        column_index(min_col)
        max_row = self.max_row if max_row is None else max_row
        max_col = self.max_column if max_col is None else max_col
        if max_row >= min_row:
            check_row(max_row)
        if max_col >= min_col:
            column_index(max_col)
        for r in range(min_row, max_row + 1):
            if values_only:
                yield tuple(self._get_value(r, c) for c in range(min_col, max_col + 1))
            else:
                yield tuple(Cell(self, r, c) for c in range(min_col, max_col + 1))

    def values(self) -> list[list[CellValue]]:
        """All values as a list of rows (like a plain 2-D array)."""
        return [list(row) for row in self.iter_rows(values_only=True)]

    def append(self, values: list[Any] | tuple[Any, ...]) -> None:
        """Write ``values`` into the row after the current last row."""
        row = self.max_row + 1
        for i, v in enumerate(values, start=1):
            if v is not None:
                self.cell(row, i).value = v

    # ---- merged cells ------------------------------------------------
    def merged_range_at(self, row: int, col: int) -> CellRange | None:
        for rng in self.merged_ranges:
            if (row, col) in rng:
                return rng
        return None

    def merge_cells(self, ref: str | CellRange) -> CellRange:
        """Merge a range.  Values of all but the top-left cell are cleared."""
        rng = CellRange.parse(ref)
        if rng.size == (1, 1):
            raise ValueError("cannot merge a single cell")
        for existing in self.merged_ranges:
            if existing.intersects(rng):
                raise ValueError(f"{rng.coord} overlaps merged range {existing.coord}")
        self._merge(rng)
        return rng

    def unmerge_cells(self, ref: str | CellRange) -> None:
        rng = CellRange.parse(ref)
        if rng not in self.merged_ranges:
            raise ValueError(f"{rng.coord} is not a merged range")
        self._unmerge(rng)


class Workbook(ABC):
    """Common workbook API.  Create with :func:`unifyxl.new_workbook` or
    :func:`unifyxl.load_workbook`."""

    format: str  # "xlsx" or "xls"
    path: str | None = None

    def __repr__(self) -> str:
        return f"<{type(self).__name__} sheets={self.sheetnames!r}>"

    # ---- sheets ------------------------------------------------------
    @property
    @abstractmethod
    def worksheets(self) -> list[Worksheet]: ...

    @property
    def sheetnames(self) -> list[str]:
        return [ws.title for ws in self.worksheets]

    def __len__(self) -> int:
        return len(self.worksheets)

    def __iter__(self) -> Iterator[Worksheet]:
        return iter(self.worksheets)

    def __contains__(self, name: object) -> bool:
        return name in self.sheetnames

    def __getitem__(self, key: str | int) -> Worksheet:
        if isinstance(key, int):
            return self.worksheets[key]
        for ws in self.worksheets:
            if ws.title == key:
                return ws
        raise KeyError(f"no worksheet named {key!r}")

    def __delitem__(self, key: str | int) -> None:
        self.remove_sheet(self[key])

    @property
    def active(self) -> Worksheet:
        """The sheet selected when the file is opened."""
        return self.worksheets[self._get_active()]

    @active.setter
    def active(self, ws: Worksheet | int) -> None:
        idx = ws if isinstance(ws, int) else self.worksheets.index(ws)
        if not 0 <= idx < len(self.worksheets):
            raise IndexError("sheet index out of range")
        self._set_active(idx)

    @abstractmethod
    def _get_active(self) -> int: ...

    @abstractmethod
    def _set_active(self, index: int) -> None: ...

    def create_sheet(self, title: str | None = None, index: int | None = None) -> Worksheet:
        if title is None:
            n = len(self.worksheets) + 1
            while f"Sheet{n}" in self.sheetnames:
                n += 1
            title = f"Sheet{n}"
        self._check_title(title)
        return self._create_sheet(title, index)

    @abstractmethod
    def _create_sheet(self, title: str, index: int | None) -> Worksheet: ...

    def remove_sheet(self, ws: Worksheet) -> None:
        sheets = self.worksheets
        if ws not in sheets:
            raise ValueError("worksheet does not belong to this workbook")
        active = self.active
        index = sheets.index(ws)
        self._remove_sheet(ws)
        rest = self.worksheets
        if rest:
            # keep the same sheet active; if it was removed, select a neighbour
            self._set_active(rest.index(active) if active in rest else min(index, len(rest) - 1))

    @abstractmethod
    def _remove_sheet(self, ws: Worksheet) -> None: ...

    # ---- theme colors ------------------------------------------------
    @property
    def theme_colors(self) -> tuple[str, ...]:
        """The 12 theme colors ("RRGGBB") in ``theme=`` index order
        (see ``THEME_COLOR_NAMES``).  xls has no themes and reports the
        default Office theme."""
        return tuple(self._get_theme_colors())

    def theme_color(self, index: int, tint: float = 0.0) -> Color:
        """A theme color resolved against this workbook's theme.

        In xlsx it is saved as a theme reference (it follows a theme change
        in Excel); in xls only its RGB value is stored.
        """
        return Color.theme_color(index, tint, self.theme_colors)

    def _get_theme_colors(self) -> list[str] | tuple[str, ...]:
        return self._get_theme()[0]

    def _get_theme(self) -> tuple[tuple[str, ...], bytes | str | None]:
        """(theme colors, theme XML or None) -- carried through conversion."""
        return DEFAULT_THEME_COLORS, None

    @abstractmethod
    def _set_theme(self, colors: tuple[str, ...], xml: bytes | str | None) -> None: ...

    @abstractmethod
    def _get_palette(self) -> list[tuple[int, int, int]]:
        """The 56 custom palette entries (indexes 8-63)."""

    @abstractmethod
    def _set_palette(self, palette: list[tuple[int, int, int]]) -> None: ...

    def _check_title(self, title: str) -> None:
        if not isinstance(title, str) or not title:
            raise ValueError("sheet title must be a non-empty str")
        if len(title) > 31:
            raise ValueError(f"sheet title too long (max 31): {title!r}")
        if _INVALID_TITLE_CHARS & set(title) or title.startswith("'") or title.endswith("'"):
            raise ValueError(f"invalid character in sheet title: {title!r}")
        if title.casefold() in (n.casefold() for n in self.sheetnames):
            raise ValueError(f"duplicate sheet title: {title!r}")

    # ---- saving / conversion -----------------------------------------
    @abstractmethod
    def _save(self, target: str | os.PathLike | IO[bytes]) -> None: ...

    def save(self, target: str | os.PathLike | IO[bytes], format: str | None = None) -> None:
        """Save the workbook.

        The output format is taken from ``format``, else from the file
        extension (``.xls`` / ``.xlsx`` / ``.xlsm``), else the workbook's own
        format.  Saving to the other format converts the workbook.
        """
        fmt = format or _format_from_path(target) or self.format
        if fmt not in FORMATS:
            raise ValueError(f"unknown format: {fmt!r}")
        if fmt == self.format:
            self._save(target)
        else:
            self.convert(fmt)._save(target)

    def convert(self, format: str) -> Workbook:
        """Return a copy of this workbook in another format (values, styles,
        merged cells, column widths, row heights and freeze panes)."""
        from ._convert import convert_workbook

        return convert_workbook(self, format)


def _format_from_path(target: object) -> str | None:
    if isinstance(target, (str, os.PathLike)):
        ext = os.path.splitext(os.fspath(target))[1].lower()
        return {".xls": "xls", ".xlsx": "xlsx", ".xlsm": "xlsx"}.get(ext)
    return None
