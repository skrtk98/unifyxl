"""Coordinate helpers.  Rows and columns are 1-based everywhere."""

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

#: Excel (xlsx) sheet limits.
MAX_ROW = 1_048_576
MAX_COLUMN = 16_384

_COORD_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$")


def check_row(row: object) -> int:
    if not isinstance(row, int) or isinstance(row, bool) or not 1 <= row <= MAX_ROW:
        raise ValueError(f"row must be an int in 1..{MAX_ROW}, not {row!r}")
    return row


def column_letter(index: int) -> str:
    """1 -> "A", 28 -> "AB"."""
    if not isinstance(index, int) or isinstance(index, bool) or index < 1:
        raise ValueError(f"column index must be a positive int, not {index!r}")
    letters = []
    while index:
        index, rem = divmod(index - 1, 26)
        letters.append(chr(65 + rem))
    return "".join(reversed(letters))


def column_index(col: str | int) -> int:
    """"A" -> 1, "ab" -> 28.  Ints are validated and passed through."""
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
    """"B3" -> (row=3, col=2)."""
    m = _COORD_RE.match(coord.strip()) if isinstance(coord, str) else None
    if not m:
        raise ValueError(f"invalid cell coordinate: {coord!r}")
    return check_row(int(m.group(2))), column_index(m.group(1))


def coordinate(row: int, col: int) -> str:
    """(3, 2) -> "B3"."""
    return f"{column_letter(col)}{check_row(row)}"


@dataclass(frozen=True, slots=True, order=True)
class CellRange:
    """A rectangular, inclusive range of cells (e.g. a merged area)."""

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
        """Parse "A1:C3" (or a single "B2")."""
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
        return f"{coordinate(self.min_row, self.min_col)}:{coordinate(self.max_row, self.max_col)}"

    def __str__(self) -> str:
        return self.coord

    @property
    def start(self) -> tuple[int, int]:
        return self.min_row, self.min_col

    @property
    def size(self) -> tuple[int, int]:
        """(rows, columns)."""
        return self.max_row - self.min_row + 1, self.max_col - self.min_col + 1

    def __contains__(self, item: object) -> bool:
        if isinstance(item, str):
            item = parse_coordinate(item)
        if isinstance(item, tuple) and len(item) == 2:
            r, c = item
            return self.min_row <= r <= self.max_row and self.min_col <= c <= self.max_col
        return False

    def intersects(self, other: CellRange) -> bool:
        return not (
            other.max_row < self.min_row or other.min_row > self.max_row
            or other.max_col < self.min_col or other.min_col > self.max_col
        )

    def cells(self) -> Iterator[tuple[int, int]]:
        for r in range(self.min_row, self.max_row + 1):
            for c in range(self.min_col, self.max_col + 1):
                yield r, c
