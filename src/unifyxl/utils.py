"""Convert Excel coordinates and describe inclusive rectangular ranges.

Rows and columns are 1-based. Row validation uses the xlsx limit of 1,048,576;
``column_index`` validates columns up to 16,384 (XFD). ``column_letter`` and
``coordinate`` do not enforce an upper column bound. The xls backend enforces
its smaller limits separately when writing.
"""

from __future__ import annotations

import re
from collections.abc import Iterator
from dataclasses import dataclass

__all__ = [
    "MAX_COLUMN",
    "MAX_ROW",
    "CellRange",
    "column_index",
    "column_letter",
    "coordinate",
    "parse_coordinate",
]

#: Maximum 1-based row index in an xlsx worksheet (1,048,576).
MAX_ROW = 1_048_576
#: Maximum 1-based column index in an xlsx worksheet (16,384, or XFD).
MAX_COLUMN = 16_384

_COORD_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$")


def check_row(row: object) -> int:
    """Validate a 1-based row index against the xlsx row limit.

    Args:
        row: Integer row index; booleans are not accepted.

    Returns:
        The unchanged row index.

    Raises:
        ValueError: The value is not an integer in ``1..MAX_ROW``.
    """
    if not isinstance(row, int) or isinstance(row, bool) or not 1 <= row <= MAX_ROW:
        raise ValueError(f"row must be an int in 1..{MAX_ROW}, not {row!r}")
    return row


def column_letter(index: int) -> str:
    """Convert a positive, 1-based column index to uppercase letters.

    Unlike ``column_index``, this helper accepts indexes beyond the xlsx limit.

    Args:
        index: Positive integer column index; booleans are not accepted.

    Returns:
        Excel column letters, such as ``"A"`` for 1 or ``"AB"`` for 28.

    Raises:
        ValueError: ``index`` is not a positive integer.
    """
    if not isinstance(index, int) or isinstance(index, bool) or index < 1:
        raise ValueError(f"column index must be a positive int, not {index!r}")
    letters = []
    while index:
        index, rem = divmod(index - 1, 26)
        letters.append(chr(65 + rem))
    return "".join(reversed(letters))


def column_index(col: str | int) -> int:
    """Convert column letters or an index to a 1-based column index.

    Args:
        col: Case-insensitive ASCII column letters from A through XFD, or an
            integer from 1 through ``MAX_COLUMN``. Booleans are not accepted.

    Returns:
        The validated integer column index.

    Raises:
        ValueError: The column notation is invalid or outside the xlsx limits.
    """
    if isinstance(col, int) and not isinstance(col, bool):
        n = col
    elif isinstance(col, str) and col.isascii() and col.isalpha() and len(col) <= 3:
        n = 0
        for ch in col.upper():
            n = n * 26 + (ord(ch) - 64)
    else:
        raise ValueError(f"invalid column: {col!r}")
    if not 1 <= n <= MAX_COLUMN:
        raise ValueError(f"column must be in 1..{MAX_COLUMN} (A..XFD), not {col!r}")
    return n


def parse_coordinate(coord: str) -> tuple[int, int]:
    """Parse an A1 reference into 1-based row and column indexes.

    Args:
        coord: A single cell reference, such as ``"B3"`` or ``"$b$3"``.
            Surrounding whitespace is ignored; sheet names are not accepted.

    Returns:
        A ``(row, column)`` tuple, such as ``(3, 2)`` for ``"B3"``.

    Raises:
        ValueError: The reference is invalid or outside the xlsx sheet limits.
    """
    m = _COORD_RE.match(coord.strip()) if isinstance(coord, str) else None
    if not m:
        raise ValueError(f"invalid cell coordinate: {coord!r}")
    return check_row(int(m.group(2))), column_index(m.group(1))


def coordinate(row: int, col: int) -> str:
    """Build an A1 reference from 1-based row and column indexes.

    Args:
        row: Integer row index from 1 through ``MAX_ROW``.
        col: Positive integer column index. There is no upper column bound in
            this helper. Booleans are not accepted for either index.

    Returns:
        An uppercase reference without dollar signs, such as ``"B3"``.

    Raises:
        ValueError: The row is invalid or the column is not a positive integer.
    """
    return f"{column_letter(col)}{check_row(row)}"


@dataclass(frozen=True, slots=True, order=True)
class CellRange:
    """An immutable, inclusive rectangle of cells using 1-based indexes.

    All four fields are required. Use ``dataclasses.replace(range_, **changes)``
    to create a modified copy; the new bounds are validated. Instances support
    ordering by their fields and membership tests with A1 references or
    ``(row, column)`` tuples.

    Attributes:
        min_row (int): First row, in ``1..MAX_ROW``; no default.
        min_col (int): First column, in ``1..MAX_COLUMN``; no default.
        max_row (int): Last row, in ``min_row..MAX_ROW``; no default.
        max_col (int): Last column, in ``min_col..MAX_COLUMN``; no default.

    Raises:
        ValueError: A bound is outside the xlsx limits, or the minimum exceeds
            the maximum on either axis. Boolean bounds are not accepted.
    """

    min_row: int
    min_col: int
    max_row: int
    max_col: int

    def __post_init__(self) -> None:
        for r in (self.min_row, self.max_row):
            check_row(r)
        for c in (self.min_col, self.max_col):
            column_index(c)
        if self.min_row > self.max_row or self.min_col > self.max_col:
            raise ValueError(f"empty range: {self!r}")

    @classmethod
    def parse(cls, ref: str | CellRange) -> CellRange:
        """Parse a single cell or inclusive range, normalizing endpoint order.

        Args:
            ref: A reference such as ``"B2"`` or ``"C3:A1"``, or a ``CellRange``.
                Cell coordinates follow :func:`parse_coordinate`.

        Returns:
            A range with sorted bounds. An existing ``CellRange`` is returned
            unchanged; a single cell becomes a one-cell range.

        Raises:
            ValueError: The reference syntax or a coordinate is invalid.
        """
        if isinstance(ref, CellRange):
            return ref
        parts = ref.split(":")
        if len(parts) == 1:
            r, c = parse_coordinate(parts[0])
            return cls(r, c, r, c)
        if len(parts) != 2:
            raise ValueError(f"invalid range: {ref!r}")
        r1, c1 = parse_coordinate(parts[0])
        r2, c2 = parse_coordinate(parts[1])
        return cls(min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2))

    @property
    def coord(self) -> str:
        """str: Read-only A1 range reference, including both endpoints.

        A one-cell range is written as, for example, ``"B2:B2"``.
        """
        return f"{coordinate(self.min_row, self.min_col)}:{coordinate(self.max_row, self.max_col)}"

    def __str__(self) -> str:
        """Return the A1 range reference.

        Returns:
            The same string as :attr:`coord`.
        """
        return self.coord

    @property
    def start(self) -> tuple[int, int]:
        """tuple[int, int]: Read-only top-left ``(row, column)`` indexes."""
        return self.min_row, self.min_col

    @property
    def size(self) -> tuple[int, int]:
        """tuple[int, int]: Read-only size as ``(rows, columns)``."""
        return self.max_row - self.min_row + 1, self.max_col - self.min_col + 1

    def __contains__(self, item: object) -> bool:
        """Test whether a cell belongs to this inclusive range.

        Args:
            item: An A1 reference or a ``(row, column)`` tuple of 1-based indexes.

        Returns:
            Whether the cell lies within the bounds. Other object shapes return
            ``False``.

        Raises:
            ValueError: A string is not a valid cell reference.
            TypeError: Tuple entries cannot be compared with integer bounds.
        """
        if isinstance(item, str):
            item = parse_coordinate(item)
        if isinstance(item, tuple) and len(item) == 2:
            r, c = item
            return self.min_row <= r <= self.max_row and self.min_col <= c <= self.max_col
        return False

    def intersects(self, other: CellRange) -> bool:
        """Test whether two ranges share at least one cell.

        Args:
            other: The range to compare with this range.

        Returns:
            Whether the rectangles overlap, including their boundary cells.
        """
        return not (
            other.max_row < self.min_row or other.min_row > self.max_row
            or other.max_col < self.min_col or other.min_col > self.max_col
        )

    def cells(self) -> Iterator[tuple[int, int]]:
        """Iterate over every coordinate in row-major order.

        Yields:
            A ``(row, column)`` tuple of 1-based indexes for each included cell.
        """
        for r in range(self.min_row, self.max_row + 1):
            for c in range(self.min_col, self.max_col + 1):
                yield r, c
