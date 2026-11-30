"""Describe drawing shapes: their position, fill, outline, and text.

These immutable values are what a :class:`unifyxl.Shape` handle returns.
Lengths are in points (1/72 inch) and angles in degrees, unless noted.
"""

from __future__ import annotations

import dataclasses
import math
from dataclasses import dataclass, field
from enum import StrEnum
from typing import Any, Self

from .styles import Color, ColorLike, normalize_color
from .utils import MAX_COLUMN, check_row

__all__ = [
    "AbsoluteAnchor",
    "AnchorPoint",
    "FillKind",
    "LineDash",
    "OneCellAnchor",
    "Placement",
    "ShapeAnchor",
    "ShapeBounds",
    "ShapeFill",
    "ShapeKind",
    "ShapeLine",
    "TextAlignment",
    "TextParagraph",
    "TextRun",
    "TwoCellAnchor",
]


class ShapeKind(StrEnum):
    """Kind of object a :class:`unifyxl.Shape` stands for."""

    SHAPE = "shape"
    TEXT_BOX = "textBox"
    CONNECTOR = "connector"
    GROUP = "group"
    PICTURE = "picture"
    CHART = "chart"
    OTHER = "other"


class FillKind(StrEnum):
    """Kind of a :class:`ShapeFill`."""

    NONE = "none"
    SOLID = "solid"
    GRADIENT = "gradient"
    PICTURE = "picture"
    PATTERN = "pattern"


class LineDash(StrEnum):
    """Dash style of a :class:`ShapeLine` (DrawingML preset names)."""

    SOLID = "solid"
    DOT = "dot"
    DASH = "dash"
    LONG_DASH = "lgDash"
    DASH_DOT = "dashDot"
    LONG_DASH_DOT = "lgDashDot"
    LONG_DASH_DOT_DOT = "lgDashDotDot"
    SYSTEM_DASH = "sysDash"
    SYSTEM_DOT = "sysDot"
    SYSTEM_DASH_DOT = "sysDashDot"
    SYSTEM_DASH_DOT_DOT = "sysDashDotDot"


class Placement(StrEnum):
    """How a shape follows the cells under it."""

    MOVE_AND_SIZE = "twoCell"
    MOVE = "oneCell"
    FREE = "absolute"


class TextAlignment(StrEnum):
    """Horizontal alignment of a :class:`TextParagraph`."""

    LEFT = "l"
    CENTER = "ctr"
    RIGHT = "r"
    JUSTIFY = "just"
    JUSTIFY_LOW = "justLow"
    DISTRIBUTED = "dist"
    THAI_DISTRIBUTED = "thaiDist"


# ST_Coordinate is limited to -27273042329600..27273042316900 EMU
_MIN_POINTS = -2147483648.0
_MAX_POINTS = 2147483647.0


def clamp_points(value: float) -> float:
    return min(_MAX_POINTS, max(_MIN_POINTS, value))


def _number(name: str, value: object, low: float = -math.inf, high: float = math.inf) -> None:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise TypeError(f"{name} must be a number, not {value!r}")
    if not math.isfinite(value) or not low <= value <= high:
        raise ValueError(f"{name} is out of range: {value!r}")


@dataclass(frozen=True, slots=True)
class AnchorPoint:
    """A point inside a cell.

    Attributes:
        row (int): 1-based row.
        column (int): 1-based column.
        row_offset (float): Distance below the cell's top edge, in points.
        column_offset (float): Distance right of the cell's left edge, in points.
    """

    row: int
    column: int
    row_offset: float = 0.0
    column_offset: float = 0.0

    def __post_init__(self) -> None:
        check_row(self.row)
        column = self.column
        if not isinstance(column, int) or isinstance(column, bool) or not 1 <= column <= MAX_COLUMN:
            raise ValueError(f"column must be an int in 1..{MAX_COLUMN}, not {column!r}")
        _number("row_offset", self.row_offset, _MIN_POINTS, _MAX_POINTS)
        _number("column_offset", self.column_offset, _MIN_POINTS, _MAX_POINTS)


@dataclass(frozen=True, slots=True)
class TwoCellAnchor:
    """A position given by its top-left and bottom-right points.

    Attributes:
        start (AnchorPoint): Top-left point.
        end (AnchorPoint): Bottom-right point.
        placement (Placement): Whether the shape moves and resizes with cells.
    """

    start: AnchorPoint
    end: AnchorPoint
    placement: Placement = Placement.MOVE_AND_SIZE

    def __post_init__(self) -> None:
        object.__setattr__(self, "placement", Placement(self.placement))


@dataclass(frozen=True, slots=True)
class OneCellAnchor:
    """A position given by its top-left point and a fixed size.

    Attributes:
        start (AnchorPoint): Top-left point.
        width (float): Width in points.
        height (float): Height in points.
    """

    start: AnchorPoint
    width: float
    height: float

    def __post_init__(self) -> None:
        _number("width", self.width, 0, _MAX_POINTS)
        _number("height", self.height, 0, _MAX_POINTS)


@dataclass(frozen=True, slots=True)
class AbsoluteAnchor:
    """A position on the sheet, independent of cells.

    Attributes:
        left (float): Distance from the sheet's left edge, in points.
        top (float): Distance from the sheet's top edge, in points.
        width (float): Width in points.
        height (float): Height in points.
    """

    left: float
    top: float
    width: float
    height: float

    def __post_init__(self) -> None:
        _number("left", self.left, _MIN_POINTS, _MAX_POINTS)
        _number("top", self.top, _MIN_POINTS, _MAX_POINTS)
        _number("width", self.width, 0, _MAX_POINTS)
        _number("height", self.height, 0, _MAX_POINTS)


#: Any of the three ways a shape is attached to its sheet.
ShapeAnchor = TwoCellAnchor | OneCellAnchor | AbsoluteAnchor


@dataclass(frozen=True, slots=True)
class ShapeBounds:
    """A rectangle on the sheet, in points from its top-left corner.

    Attributes:
        left (float): Left edge.
        top (float): Top edge.
        width (float): Width.
        height (float): Height.
    """

    left: float
    top: float
    width: float
    height: float


@dataclass(frozen=True, slots=True)
class ShapeFill:
    """How an area or a line is painted.

    Attributes:
        kind (FillKind): Kind of fill.
        color (Color | None): Color of a solid fill; ``None`` for other kinds,
            or if the color cannot be resolved.
        transparency (float): ``0.0`` (opaque) to ``1.0``, for solid fills.
    """

    kind: FillKind = FillKind.NONE
    color: Color | None = None
    transparency: float = 0.0

    def __post_init__(self) -> None:
        object.__setattr__(self, "kind", FillKind(self.kind))
        _number("transparency", self.transparency, 0, 1)
        if self.color is not None:
            if not isinstance(self.color, Color):
                raise TypeError(f"color must be a Color, not {self.color!r}")
            if self.kind is not FillKind.SOLID:
                raise ValueError("only a solid fill has a color")

    @classmethod
    def solid(cls, color: ColorLike, transparency: float = 0.0) -> ShapeFill:
        """Make a solid fill.

        Args:
            color: A :class:`unifyxl.Color`, hex string or RGB tuple.
            transparency: ``0.0`` (opaque, the default) to ``1.0``.

        Returns:
            The fill.
        """
        return cls(FillKind.SOLID, normalize_color(color), transparency)

    @classmethod
    def none(cls) -> ShapeFill:
        """Make a fill that paints nothing.

        Returns:
            The fill.
        """
        return cls()

    def replace(self, **changes: Any) -> Self:
        """Return a copy with the given fields changed."""
        return dataclasses.replace(self, **changes)


@dataclass(frozen=True, slots=True)
class ShapeLine:
    """The outline of a shape, or the stroke of a connector.

    Attributes:
        fill (ShapeFill): Paint of the line; ``FillKind.NONE`` for no line.
        width (float): Width in points.
        dash (LineDash | None): Dash style; ``None`` for a custom pattern.
    """

    fill: ShapeFill = field(default_factory=ShapeFill)
    width: float = 0.75
    dash: LineDash | None = LineDash.SOLID

    def __post_init__(self) -> None:
        _number("width", self.width, 0, 1584)
        if self.dash is not None:
            object.__setattr__(self, "dash", LineDash(self.dash))

    def replace(self, **changes: Any) -> Self:
        """Return a copy with the given fields changed."""
        return dataclasses.replace(self, **changes)


@dataclass(frozen=True, slots=True)
class TextRun:
    """Text with uniform formatting; ``None`` means inherited or default.

    Attributes:
        text (str): Text. A line break within a paragraph is ``"\\n"``.
        font_name (str | None): Latin font name.
        size (float | None): Font size in points.
        bold (bool | None): Bold.
        italic (bool | None): Italic.
        underline (bool | None): Whether any underline is applied.
        color (Color | None): Text color.
    """

    text: str
    font_name: str | None = None
    size: float | None = None
    bold: bool | None = None
    italic: bool | None = None
    underline: bool | None = None
    color: Color | None = None

    def replace(self, **changes: Any) -> Self:
        """Return a copy with the given fields changed."""
        return dataclasses.replace(self, **changes)


@dataclass(frozen=True, slots=True)
class TextParagraph:
    """One paragraph of a shape's text.

    Attributes:
        runs (tuple[TextRun, ...]): Runs, in order.
        alignment (TextAlignment | None): Alignment; ``None`` if inherited.
    """

    runs: tuple[TextRun, ...] = ()
    alignment: TextAlignment | None = None

    def __post_init__(self) -> None:
        object.__setattr__(self, "runs", tuple(self.runs))
        if self.alignment is not None:
            object.__setattr__(self, "alignment", TextAlignment(self.alignment))

    @property
    def text(self) -> str:
        """str: The text of all runs; read-only."""
        return "".join(r.text for r in self.runs)

    def replace(self, **changes: Any) -> Self:
        """Return a copy with the given fields changed."""
        return dataclasses.replace(self, **changes)
