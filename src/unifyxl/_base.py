"""Provide workbook, worksheet, and cell APIs shared by both backends.

Rows and columns use 1-based indexes; sheet positions use 0-based indexes.
Cell handles delegate reads and writes to the underlying worksheet. Immutable
style values describe the formatting shared by xlsx and xls.
"""

from __future__ import annotations

import datetime as _dt
import math
import os
import warnings
from abc import ABC, abstractmethod
from collections.abc import Iterator
from decimal import Decimal
from typing import IO, Any, overload

from ._drawing import Shape
from .exceptions import (
    FormatLimitError,
    MergedCellError,
    ShapeLossWarning,
    UnsupportedFeatureError,
)
from .shapes import ShapeAnchor, ShapeFill, ShapeLine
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
    """A lightweight handle that reads and writes a worksheet cell.

    The handle stores coordinates rather than a copy of the cell's contents.
    Use :meth:`Worksheet.cell` or worksheet indexing to obtain handles. Row and
    column validation uses xlsx bounds; xls checks its smaller bounds on writes.

    Args:
        ws: Worksheet containing the cell.
        row: 1-based integer row in ``1..1048576``.
        column: 1-based integer column in ``1..16384``.

    Attributes:
        row (int): 1-based row index supplied at construction.
        column (int): 1-based column index supplied at construction.

    Raises:
        ValueError: A coordinate is invalid, including a boolean index.
    """

    __slots__ = ("_ws", "column", "row")

    def __init__(self, ws: Worksheet, row: int, column: int) -> None:
        self._ws = ws
        self.row = check_row(row)
        self.column = column_index(column)

    def __repr__(self) -> str:
        return f"<Cell {self._ws.title!r}!{self.coordinate}>"

    @property
    def worksheet(self) -> Worksheet:
        """Worksheet: Read-only worksheet containing this cell."""
        return self._ws

    @property
    def coordinate(self) -> str:
        """str: Read-only uppercase A1 reference, such as ``"B2"``."""
        return coordinate(self.row, self.column)

    # ---- value -------------------------------------------------------
    @property
    def value(self) -> CellValue:
        """CellValue: Cell contents; settable to write or clear the cell.

        Values may be strings, integers, finite floats, booleans, ``datetime``,
        ``date``, ``time``, ``timedelta``, or ``None`` for an empty cell. Assigning a
        ``Decimal`` converts it to ``float``. A string beginning with ``=`` and
        containing more than one character becomes a formula; standard Excel error
        strings such as ``"#N/A"`` become error cells. Formulas are never calculated.
        Date/time assignment may set a suitable number format automatically.

        Loaded xls formulas expose cached results. For xlsx, ``data_only`` controls
        whether loading exposes formula strings or cached results.

        Raises:
            MergedCellError: Setting a non-anchor cell of a merged range, even to
                ``None``. Only the top-left cell may hold a value.
            FormatLimitError: A string exceeds 32,767 characters in either format,
                or an xls write exceeds 65,536 rows or 256 columns.
            ValueError: A floating-point value is not finite.
            TypeError: The assigned value has an unsupported type.
        """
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
        """CellStyle: Complete common formatting; settable to replace it.

        Use ``cell.style.replace(...)`` to derive a modified immutable style.
        For xlsx, assigning the complete style replaces all modeled parts and may
        lose details those parts cannot represent. Assigning an individual part,
        such as ``font``, preserves unrelated openpyxl formatting.

        Raises:
            TypeError: The assigned value is not a ``CellStyle``.
            FormatLimitError: An xls write exceeds 65,536 rows or 256 columns.
        """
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
        """Font: Font settings; settable to replace only the font.

        Use ``cell.font = cell.font.replace(bold=True)`` to change one field.

        Raises:
            TypeError: The assigned value is not a ``Font``.
            FormatLimitError: An xls write exceeds its row or column limit.
        """
        return self.style.font

    @font.setter
    def font(self, font: Font) -> None:
        self._update_style(font=font)

    @property
    def fill(self) -> Fill:
        """Fill: Pattern fill; settable to replace only the fill.

        Raises:
            TypeError: The assigned value is not a ``Fill``.
            FormatLimitError: An xls write exceeds its row or column limit.
        """
        return self.style.fill

    @fill.setter
    def fill(self, fill: Fill) -> None:
        self._update_style(fill=fill)

    @property
    def border(self) -> Border:
        """Border: Four edge borders; settable to replace only the border.

        Raises:
            TypeError: The assigned value is not a ``Border``.
            FormatLimitError: An xls write exceeds its row or column limit.
        """
        return self.style.border

    @border.setter
    def border(self, border: Border) -> None:
        self._update_style(border=border)

    @property
    def alignment(self) -> Alignment:
        """Alignment: Text layout; settable to replace only the alignment.

        Raises:
            TypeError: The assigned value is not an ``Alignment``.
            FormatLimitError: An xls write exceeds its row or column limit.
        """
        return self.style.alignment

    @alignment.setter
    def alignment(self, alignment: Alignment) -> None:
        self._update_style(alignment=alignment)

    @property
    def number_format(self) -> str:
        """str: Excel number format code; settable to replace only that code.

        Raises:
            TypeError: The assigned value is not a string.
            FormatLimitError: An xls write exceeds its row or column limit.
        """
        return self.style.number_format

    @number_format.setter
    def number_format(self, fmt: str) -> None:
        self._update_style(number_format=fmt)

    @property
    def bg_color(self) -> Color | None:
        """Color | None: Visible solid-fill color; settable as a shortcut.

        Returns ``None`` for a non-solid fill or automatic solid-fill color.
        Assigning a ``ColorLike`` value replaces the fill with ``Fill.solid(value)``.
        Assigning ``None`` removes the fill entirely.

        Raises:
            ValueError: The assigned color value is invalid.
            TypeError: The assigned color has an unsupported type.
            FormatLimitError: An xls write exceeds its row or column limit.
        """
        return self.fill.background_color

    @bg_color.setter
    def bg_color(self, color: ColorLike | None) -> None:
        self.fill = Fill() if color is None else Fill.solid(color)

    # ---- merge info --------------------------------------------------
    @property
    def merged_range(self) -> CellRange | None:
        """CellRange | None: Read-only merged range containing this cell.

        Returns ``None`` when the cell is outside all merged ranges.
        """
        return self._ws.merged_range_at(self.row, self.column)

    @property
    def is_merged(self) -> bool:
        """bool: Read-only flag for membership in a merged range.

        The top-left anchor of a merged range also returns ``True``.
        """
        return self.merged_range is not None

    @property
    def is_formula(self) -> bool:
        """bool: Read-only flag indicating a stored formula.

        Formula values are strings beginning with ``=``. Formulas loaded from xls
        always return ``False`` because xlrd reads only cached results; newly
        assigned xls formulas return ``True``. Xlsx loaded with ``data_only=True``
        also exposes cached results rather than formulas.
        """
        return self._ws._is_formula(self.row, self.column)



def _coordinate_key(key: tuple) -> tuple[int, int | str]:
    """Validate a ``ws[row, col]`` key, which must have exactly two entries."""
    if len(key) != 2:
        raise TypeError(f"coordinate tuple must be (row, column), got {key!r}")
    return key

class Worksheet(ABC):
    """Abstract worksheet API with 1-based row and column coordinates.

    Obtain worksheets from a :class:`Workbook`. Both backends support cell
    values, shared style parts, rectangular merges, dimensions, and freeze
    panes. Xlsx supports 1,048,576 rows and 16,384 columns; xls writes are
    limited to 65,536 rows and 256 columns. Reading an empty xls coordinate
    within xlsx bounds does not itself enforce the smaller xls limits.

    Args:
        workbook: Owning workbook, retained by the worksheet.
    """

    def __init__(self, workbook: Workbook) -> None:
        self._workbook = workbook

    @property
    def workbook(self) -> Workbook:
        """Workbook: Read-only workbook that owns this worksheet."""
        return self._workbook

    def __repr__(self) -> str:
        return f"<{type(self).__name__} {self.title!r}>"

    # ---- title -------------------------------------------------------
    @property
    def title(self) -> str:
        """str: Worksheet name; settable to rename the worksheet.

        Assigning the current title is a no-op. Names must be nonempty, at most
        31 characters, unique within the workbook ignoring case, and free of
        ``[]:*?/`` and backslashes. A name cannot start or end with an apostrophe.

        Raises:
            ValueError: The new title violates a naming rule.
        """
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
        """list[CellRange]: Read-only property returning sorted merged ranges.

        The returned list is a snapshot; change merges with ``merge_cells`` or
        ``unmerge_cells``.
        """

    @abstractmethod
    def get_column_width(self, col: int | str) -> float | None:
        """Read an explicit column width in Excel character units.

        Args:
            col: 1-based column index or case-insensitive letters in A through XFD.

        Returns:
            The explicit width, or ``None`` to use the sheet/application default.
            For xlsx this also recognizes widths shared by a grouped column span.

        Raises:
            ValueError: The column is invalid or outside xlsx bounds.
        """

    @abstractmethod
    def set_column_width(self, col: int | str, width: float | None) -> None:
        """Set one column's width or reset it to the default.

        Args:
            col: 1-based column index or case-insensitive column letters.
            width: Width in Excel character units, greater than 0 and at most 255.
                ``None`` removes the explicit width. Xls stores widths rounded to
                1/256 character when saved.

        Raises:
            ValueError: The column is invalid or the width is outside ``(0, 255]``.
            FormatLimitError: The column exceeds the xls limit of 256.
        """
        ...

    @abstractmethod
    def get_row_height(self, row: int) -> float | None:
        """Read an explicit row height in points.

        Args:
            row: 1-based integer row index within xlsx bounds.

        Returns:
            The explicit height, or ``None`` to use the sheet/application default.

        Raises:
            ValueError: The row is invalid or outside ``1..1048576``.
        """

    @abstractmethod
    def set_row_height(self, row: int, height: float | None) -> None:
        """Set one row's height or reset it to the default.

        Args:
            row: 1-based integer row index.
            height: Height in points, greater than 0 and at most 409.5. ``None``
                removes the explicit height. Xls stores heights rounded to
                1/20 point when saved.

        Raises:
            ValueError: The row is invalid or the height is outside ``(0, 409.5]``.
            FormatLimitError: The row exceeds the xls limit of 65,536.
        """
        ...

    @abstractmethod
    def _custom_column_widths(self) -> dict[int, float]:
        """All columns with an explicit width."""

    @abstractmethod
    def _custom_row_heights(self) -> dict[int, float]:
        """All rows with an explicit height."""

    @property
    def freeze_panes(self) -> str | None:
        """str | None: Top-left scrollable cell, such as ``"B2"``; settable.

        Rows above and columns to the left are frozen. Setting an A1 reference
        normalizes its case and removes dollar signs. Setting ``None`` or ``"A1"``
        unfreezes all panes.

        Raises:
            ValueError: The assigned reference is invalid or outside xlsx bounds.
            FormatLimitError: The reference exceeds xls row or column limits.
        """
        return self._get_freeze_panes()

    @freeze_panes.setter
    def freeze_panes(self, value: str | None) -> None:
        if value is not None:
            r, c = parse_coordinate(value)
            value = None if (r, c) == (1, 1) else coordinate(r, c)
        self._set_freeze_panes(value)

    @property
    def shapes(self) -> tuple[Shape, ...]:
        """tuple[Shape, ...]: Shapes on the sheet, back to front (xlsx only).

        Includes text boxes, connectors, groups, pictures and charts. Members of
        a group are available from the group's own ``shapes``. Pictures and charts
        added through openpyxl appear after saving and loading.

        Raises:
            UnsupportedFeatureError: The workbook is an xls workbook.
        """
        raise self._no_shapes()

    def add_shape(
        self, anchor: ShapeAnchor | CellRange | str, geometry: str = "rect", *, text: str = "",
        fill: ShapeFill | None = None, line: ShapeLine | None = None, name: str | None = None,
    ) -> Shape:
        """Add a shape in front of the others (xlsx only).

        Args:
            anchor: Position: a range such as ``"B2:D5"``, or a
                :class:`TwoCellAnchor`, :class:`OneCellAnchor` or
                :class:`AbsoluteAnchor`.
            geometry: DrawingML preset name, such as ``"rect"``, ``"roundRect"``,
                ``"ellipse"`` or ``"rightArrow"``.
            text: Text; ``"\\n"`` separates paragraphs.
            fill: Background. Defaults to the theme's style in accent color 1.
            line: Outline. Defaults to the theme's style in accent color 1.
            name: Name; generated if ``None``.

        Returns:
            A handle to the new shape.

        Raises:
            UnsupportedFeatureError: The workbook is an xls workbook.
            ValueError: The anchor, geometry, text, fill or line is invalid.
        """
        raise self._no_shapes()

    def add_text_box(
        self, anchor: ShapeAnchor | CellRange | str, text: str = "", *,
        fill: ShapeFill | None = None, line: ShapeLine | None = None, name: str | None = None,
    ) -> Shape:
        """Add a text box in front of the other shapes (xlsx only).

        Args:
            anchor: Position, as for :meth:`add_shape`.
            text: Text; ``"\\n"`` separates paragraphs.
            fill: Background. Defaults to the theme's light color.
            line: Outline. Defaults to a thin gray line.
            name: Name; generated if ``None``.

        Returns:
            A handle to the new text box.

        Raises:
            UnsupportedFeatureError: The workbook is an xls workbook.
            ValueError: The anchor, text, fill or line is invalid.
        """
        raise self._no_shapes()

    def add_connector(
        self, anchor: ShapeAnchor | CellRange | str, geometry: str = "line", *,
        flip_horizontal: bool = False, flip_vertical: bool = False,
        line: ShapeLine | None = None, name: str | None = None,
    ) -> Shape:
        """Add a line or connector in front of the other shapes (xlsx only).

        It runs from the top left to the bottom right of the anchor unless it
        is flipped, and is not attached to other shapes.

        Args:
            anchor: Position, as for :meth:`add_shape`.
            geometry: DrawingML preset name, such as ``"line"`` or
                ``"bentConnector3"``.
            flip_horizontal: Mirror left to right.
            flip_vertical: Mirror top to bottom.
            line: Stroke. Defaults to the theme's style in accent color 1.
            name: Name; generated if ``None``.

        Returns:
            A handle to the new connector.

        Raises:
            UnsupportedFeatureError: The workbook is an xls workbook.
            ValueError: The anchor, geometry or line is invalid.
        """
        raise self._no_shapes()

    def remove_shape(self, shape: Shape) -> None:
        """Remove a shape, picture, chart, connector or group (xlsx only).

        Args:
            shape: A handle obtained from this sheet, or from one of its groups.

        Raises:
            UnsupportedFeatureError: The workbook is an xls workbook.
            ValueError: The shape is not on this sheet, or is the last member
                of a group.
        """
        raise self._no_shapes()

    def _no_shapes(self) -> UnsupportedFeatureError:
        return UnsupportedFeatureError(f"shapes are not supported in {self._workbook.format} workbooks")

    def _lost_shapes(self, converting: bool) -> int:
        """Number of shapes that saving (or converting) would drop."""
        return 0

    @abstractmethod
    def _get_freeze_panes(self) -> str | None: ...

    @abstractmethod
    def _set_freeze_panes(self, value: str | None) -> None: ...

    # ---- dimensions --------------------------------------------------
    @property
    def max_row(self) -> int:
        """int: Read-only largest row containing a value, style, or merged range.

        Returns 0 for an empty sheet. Custom row heights alone do not extend it.
        """
        rows = [r for r, _ in self._stored_cells()]
        rows += [m.max_row for m in self.merged_ranges]
        return max(rows, default=0)

    @property
    def max_column(self) -> int:
        """int: Read-only largest column with a value, style, or merged range.

        Returns 0 for an empty sheet. Custom column widths alone do not extend it.
        """
        cols = [c for _, c in self._stored_cells()]
        cols += [m.max_col for m in self.merged_ranges]
        return max(cols, default=0)

    # ---- cell access -------------------------------------------------
    def cell(self, row: int, column: int | str, value: Any = _MISSING) -> Cell:
        """Get a cell handle and optionally assign a value.

        Args:
            row: 1-based integer row index within xlsx bounds.
            column: 1-based integer column index or case-insensitive column letters
                within xlsx bounds.
            value: Optional initial value, following :attr:`Cell.value`. Omitting
                this argument leaves the cell unchanged; explicitly passing
                ``None`` clears its value.

        Returns:
            A live ``Cell`` handle. Reading a handle alone does not store a cell.

        Raises:
            ValueError: A coordinate is invalid, or the value is a non-finite float.
            TypeError: The supplied value has an unsupported type.
            MergedCellError: A value is supplied for a non-anchor merged cell.
            FormatLimitError: An assigned string exceeds 32,767 characters, or an
                xls write exceeds 65,536 rows or 256 columns.
        """
        c = Cell(self, row, column_index(column))
        if value is not _MISSING:
            c.value = value
        return c

    @overload
    def __getitem__(self, key: str) -> Cell | tuple[tuple[Cell, ...], ...]: ...
    @overload
    def __getitem__(self, key: tuple[int, int]) -> Cell: ...
    def __getitem__(self, key):
        """Get a cell or rectangular tuple of cell handles.

        Args:
            key: A single A1 reference such as ``"B2"``, a 1-based ``(row, column)``
                tuple, or a range such as ``"A1:C2"``. Range endpoints are sorted.

        Returns:
            A ``Cell`` for a single reference or coordinate tuple; a tuple of row
            tuples of ``Cell`` objects for a range reference.

        Raises:
            ValueError: A coordinate or range reference is invalid.
            TypeError: A coordinate tuple has the wrong number of entries.
        """
        if isinstance(key, tuple):
            return self.cell(*_coordinate_key(key))
        if ":" in key:
            rng = CellRange.parse(key)
            return tuple(
                tuple(Cell(self, r, c) for c in range(rng.min_col, rng.max_col + 1))
                for r in range(rng.min_row, rng.max_row + 1)
            )
        return Cell(self, *parse_coordinate(key))

    def __setitem__(self, key: str | tuple[int, int], value: CellValue) -> None:
        """Assign a value to a single cell using worksheet indexing.

        Args:
            key: An A1 reference or 1-based ``(row, column)`` tuple.
            value: Cell contents, following :attr:`Cell.value`; ``None`` clears it.

        Raises:
            TypeError: The key is a range, a tuple has the wrong number of entries,
                or the value type is unsupported.
            ValueError: A coordinate is invalid or a floating-point value is
                non-finite.
            MergedCellError: The target is a non-anchor merged cell.
            FormatLimitError: A string exceeds 32,767 characters, or an xls write
                exceeds 65,536 rows or 256 columns.
        """
        if isinstance(key, str) and ":" in key:
            raise TypeError("assign to a single cell, not a range")
        cell = self.cell(*_coordinate_key(key)) if isinstance(key, tuple) else self[key]
        cell.value = value  # type: ignore[union-attr]

    def iter_rows(
        self,
        min_row: int = 1,
        max_row: int | None = None,
        min_col: int = 1,
        max_col: int | None = None,
        values_only: bool = False,
    ) -> Iterator[tuple[Any, ...]]:
        """Iterate over an inclusive rectangular area in row order.

        Args:
            min_row: First 1-based row, defaulting to 1.
            max_row: Last 1-based row. Defaults to ``self.max_row`` when ``None``.
            min_col: First 1-based integer column, defaulting to 1.
            max_col: Last 1-based integer column. Defaults to ``self.max_column``
                when ``None``.
            values_only: If ``True``, yield values instead of cell handles.
                Defaults to ``False``.

        Yields:
            A tuple of cells or values for each row. Empty cells have value
            ``None``. A reversed row interval yields no rows; a reversed column
            interval yields empty tuples. An empty sheet with default bounds
            yields no rows.

        Raises:
            ValueError: A minimum index is invalid, or a maximum index at or above
                its minimum is outside xlsx bounds. Validation occurs on iteration.
        """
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
        """Collect the used rectangle's values as a two-dimensional list.

        Returns:
            A list of rows, each a list of values starting at A1 and extending
            through ``max_row`` and ``max_column``. Empty cells contain ``None``;
            an empty sheet returns ``[]``.
        """
        return [list(row) for row in self.iter_rows(values_only=True)]

    def append(self, values: list[Any] | tuple[Any, ...]) -> None:
        """Write values into the row after the current last used row.

        ``None`` entries are skipped. Existing styled cells and merged ranges
        contribute to the last used row. Writes are sequential; an error can leave
        an earlier part of the row written.

        Args:
            values: List or tuple of cell values starting in column 1 (A).

        Raises:
            ValueError: A written coordinate exceeds xlsx bounds or a value is a
                non-finite float.
            TypeError: A value has an unsupported type.
            FormatLimitError: A string exceeds 32,767 characters, or an xls write
                exceeds 65,536 rows or 256 columns.
        """
        row = self.max_row + 1
        for i, v in enumerate(values, start=1):
            if v is not None:
                self.cell(row, i).value = v

    # ---- merged cells ------------------------------------------------
    def merged_range_at(self, row: int, col: int) -> CellRange | None:
        """Find the merged range containing a coordinate.

        Args:
            row: 1-based row index. This lookup does not validate sheet bounds.
            col: 1-based column index. This lookup does not validate sheet bounds.

        Returns:
            The containing ``CellRange``, or ``None`` when no merged range matches.
        """
        for rng in self.merged_ranges:
            if (row, col) in rng:
                return rng
        return None

    def merge_cells(self, ref: str | CellRange) -> CellRange:
        """Merge an inclusive rectangle, keeping the top-left value.

        Other cells' values and formatting are reset. The anchor can acquire
        missing right and bottom borders from the bottom-right cell; its edge
        borders are propagated along the merged boundary in both backends.

        Args:
            ref: A range reference such as ``"A1:C2"``, or a ``CellRange``.

        Returns:
            The normalized merged ``CellRange``.

        Raises:
            ValueError: The reference is invalid, covers one cell, or overlaps an
                existing merge, including an identical existing merge.
            FormatLimitError: The range exceeds 65,536 rows or 256 columns in xls.
        """
        rng = CellRange.parse(ref)
        if rng.size == (1, 1):
            raise ValueError("cannot merge a single cell")
        for existing in self.merged_ranges:
            if existing.intersects(rng):
                raise ValueError(f"{rng.coord} overlaps merged range {existing.coord}")
        self._merge(rng)
        return rng

    def unmerge_cells(self, ref: str | CellRange) -> None:
        """Unmerge an exact existing range, keeping the top-left cell.

        Values cleared during merging are not restored. Non-anchor cells and their
        formatting are removed.

        Args:
            ref: A range reference or ``CellRange`` matching a complete merge.

        Raises:
            ValueError: The reference is invalid or is not an exact merged range.
        """
        rng = CellRange.parse(ref)
        if rng not in self.merged_ranges:
            raise ValueError(f"{rng.coord} is not a merged range")
        self._unmerge(rng)


class Workbook(ABC):
    """Abstract workbook API shared by xlsx and xls implementations.

    Create instances with :func:`unifyxl.new_workbook` or
    :func:`unifyxl.load_workbook`. Iterate to visit worksheets in tab order,
    index by a case-sensitive sheet name or 0-based position, and use ``del``
    with the same keys to remove sheets. Rows and columns within sheets are
    1-based.

    Attributes:
        format (str): Backend format, either ``"xlsx"`` or ``"xls"``.
        path (str | None): Original source path when loaded from a filesystem
            path, otherwise ``None``. Saving does not update this attribute.
    """

    format: str  # "xlsx" or "xls"
    path: str | None = None

    def __repr__(self) -> str:
        return f"<{type(self).__name__} sheets={self.sheetnames!r}>"

    # ---- sheets ------------------------------------------------------
    @property
    @abstractmethod
    def worksheets(self) -> list[Worksheet]:
        """list[Worksheet]: Read-only property returning worksheets in tab order.

        The list is a snapshot. Use ``create_sheet`` and ``remove_sheet`` to change
        the workbook's sheets.
        """
        ...

    @property
    def sheetnames(self) -> list[str]:
        """list[str]: Read-only snapshot of worksheet titles in tab order."""
        return [ws.title for ws in self.worksheets]

    def __len__(self) -> int:
        """Return the number of worksheets.

        Returns:
            The current worksheet count, including zero for an empty workbook.
        """
        return len(self.worksheets)

    def __iter__(self) -> Iterator[Worksheet]:
        """Iterate over worksheets in tab order.

        Returns:
            An iterator over the current worksheet list.
        """
        return iter(self.worksheets)

    def __contains__(self, name: object) -> bool:
        """Test for an exact, case-sensitive worksheet name.

        Args:
            name: Worksheet title to search for.

        Returns:
            Whether the name is present in ``sheetnames``.
        """
        return name in self.sheetnames

    def __getitem__(self, key: str | int) -> Worksheet:
        """Get a worksheet by name or 0-based tab position.

        Args:
            key: Case-sensitive worksheet title or integer index. Negative indexes
                follow normal Python list indexing.

        Returns:
            The matching ``Worksheet``.

        Raises:
            KeyError: No worksheet has the requested name.
            IndexError: The integer index is outside the worksheet list.
        """
        if isinstance(key, int):
            return self.worksheets[key]
        for ws in self.worksheets:
            if ws.title == key:
                return ws
        raise KeyError(f"no worksheet named {key!r}")

    def __delitem__(self, key: str | int) -> None:
        """Remove a worksheet by name or 0-based tab position.

        Args:
            key: Case-sensitive worksheet title or integer index; negative indexes
                follow normal Python list indexing.

        Raises:
            KeyError: No worksheet has the requested name.
            IndexError: The integer index is outside the worksheet list.
        """
        self.remove_sheet(self[key])

    @property
    def active(self) -> Worksheet:
        """Worksheet: Sheet selected when opened in Excel; settable.

        Assign a worksheet belonging to this workbook or a nonnegative 0-based
        sheet index. Negative indexes are rejected by this setter.

        Raises:
            IndexError: The workbook is empty when read, or the assigned integer
                index is outside ``0..len(workbook)-1``.
            ValueError: An assigned worksheet does not belong to this workbook.
        """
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
        """Create a worksheet and insert it at a 0-based tab position.

        Args:
            title: Nonempty name of at most 31 characters, unique ignoring case.
                ``[]:*?/``, backslashes, and leading or trailing apostrophes are
                forbidden. ``None`` chooses an unused ``SheetN`` name (compared
                ignoring case), starting with the current sheet count plus one.
            index: 0-based insertion position, with Python list insertion semantics
                for negative and out-of-range positions. ``None`` appends the sheet.

        Returns:
            The newly created ``Worksheet``.

        Raises:
            ValueError: The supplied title is invalid or duplicates an existing name.
            TypeError: The insertion index cannot be used as a list index.
        """
        if title is None:
            n = len(self.worksheets) + 1
            taken = {name.casefold() for name in self.sheetnames}
            while f"Sheet{n}".casefold() in taken:
                n += 1
            title = f"Sheet{n}"
        self._check_title(title)
        return self._create_sheet(title, index)

    @abstractmethod
    def _create_sheet(self, title: str, index: int | None) -> Worksheet: ...

    def remove_sheet(self, ws: Worksheet) -> None:
        """Remove a worksheet and keep the active selection consistent.

        If the active sheet is removed, a neighboring sheet is selected when one
        remains. Removing the final sheet is allowed, but saving then fails until
        a sheet is added.

        Args:
            ws: Worksheet belonging to this workbook.

        Raises:
            ValueError: The worksheet does not belong to this workbook.
        """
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
        """tuple[str, ...]: Read-only 12 resolved theme RGB strings.

        The order follows the 0-based slots in ``THEME_COLOR_NAMES``. New workbooks
        and workbooks loaded from xls use the Office default theme. An in-memory
        xls workbook converted from xlsx can retain the source theme for subsequent
        conversion; saving to xls cannot store that theme.
        """
        return tuple(self._get_theme_colors())

    def theme_color(self, index: int, tint: float = 0.0) -> Color:
        """Resolve a theme color against this workbook's theme.

        Xlsx saves the resulting theme reference so it follows theme changes in
        Excel. Xls saves only its RGB palette representation.

        Args:
            index: 0-based integer theme slot in ``0..11``, following
                ``THEME_COLOR_NAMES``. Booleans are rejected.
            tint: Number in ``-1.0..1.0``, defaulting to ``0.0``. Negative values
                darken; positive values lighten. Booleans are rejected.

        Returns:
            A ``Color`` with resolved RGB, theme slot, and tint.

        Raises:
            ValueError: The theme index or tint is invalid.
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
        """Save to a path or binary stream, converting formats if needed.

        Format selection uses a truthy ``format`` argument first, then a recognized
        path extension (``.xls``, ``.xlsx``, or ``.xlsm``), then ``self.format``.
        A stream has no inferred extension. Conversion writes a separate common
        model and leaves this workbook's format and source path unchanged.

        The xls writer supports 65,536 rows, 256 columns, and 4,000 distinct cell
        formats after output normalization. Its 56-color palette approximates
        excess colors with a warning, and indentation is clipped to 15. Only the
        common model is preserved during conversion or xls load/save; charts,
        images, comments, and other unsupported features are not carried over.
        Formula results are not calculated or refreshed.

        Args:
            target: Destination filesystem path or writable binary stream. A path
                may overwrite an existing file; supplied streams remain open.
            format: Optional ``"xlsx"`` or ``"xls"`` override. ``None`` uses the
                extension or current format as described above.

        Raises:
            ValueError: The selected format is unknown, there are no worksheets,
                or xlwt cannot parse an xls formula. Backend validation errors
                also propagate.
            FormatLimitError: Conversion exceeds xls row or column limits, or the
                xls output exceeds 4,000 distinct cell formats.
            OSError: The destination cannot be opened or written.
        """
        fmt = format or _format_from_path(target) or self.format
        if fmt not in FORMATS:
            raise ValueError(f"unknown format: {fmt!r}")
        if fmt == self.format:
            self._warn_lost_shapes(converting=False)
            self._save(target)
        else:
            self._warn_lost_shapes(converting=True)
            self._convert(fmt)._save(target)

    def convert(self, format: str) -> Workbook:
        """Copy the workbook through the common model into a requested format.

        Copies values, modeled styles, merged ranges and their styles, column
        widths, row heights, freeze panes, and the active sheet. Theme information
        and palette entries are carried in memory, though xls files cannot store
        themes. Features outside the common API, such as charts and images, are
        not copied, even if the requested format matches the current format.

        Xls palette mapping, font-size rounding, indentation clipping, and the
        4,000-format limit are applied later when saving. Formula strings are
        copied where available; cached xls results cannot recover the formulas.

        Args:
            format: Destination model, either ``"xlsx"`` or ``"xls"``.

        Returns:
            A separate ``Workbook`` with no associated source path, even when
            converting to the current format. The original is unchanged.

        Raises:
            ValueError: The format is unknown, or copied sheet names or dimensions
                fail destination validation.
            FormatLimitError: A copied cell, merge, dimension, or freeze pane
                exceeds the xls limits of 65,536 rows or 256 columns.
        """
        if format in FORMATS:
            self._warn_lost_shapes(converting=True)
        return self._convert(format)

    def _convert(self, format: str) -> Workbook:
        from ._convert import convert_workbook

        return convert_workbook(self, format)

    def _warn_lost_shapes(self, converting: bool) -> None:
        lost = {ws.title: n for ws in self.worksheets if (n := ws._lost_shapes(converting))}
        if lost:
            where = ", ".join(f"{n} on {title!r}" for title, n in lost.items())
            warnings.warn(f"shapes will not be saved: {where}", ShapeLossWarning, stacklevel=3)


def _format_from_path(target: object) -> str | None:
    if isinstance(target, (str, os.PathLike)):
        ext = os.path.splitext(os.fspath(target))[1].lower()
        return {".xls": "xls", ".xlsx": "xlsx", ".xlsm": "xlsx"}.get(ext)
    return None
