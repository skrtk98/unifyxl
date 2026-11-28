"""Format-independent cell style model.

All style objects are immutable (frozen dataclasses).  Use ``.replace(...)``
to derive a modified copy::

    cell.font = cell.font.replace(bold=True)

Colors are :class:`Color` objects (``color.rgb`` is the ``"RRGGBB"``
value), or ``None`` meaning "automatic" (the application default).  Style
constructors also accept ``"RRGGBB"``, ``"#RRGGBB"``, ``"AARRGGBB"`` and
``(r, g, b)`` and convert them.  A theme color (xlsx) additionally carries
``theme``/``tint`` so that saving to xlsx keeps the theme reference.
"""

from __future__ import annotations

import colorsys
import dataclasses
import re
from dataclasses import dataclass, field
from typing import Self

__all__ = [
    "BORDER_STYLES",
    "FILL_PATTERNS",
    "HORIZONTAL_ALIGNMENTS",
    "THEME_COLOR_NAMES",
    "UNDERLINE_STYLES",
    "VERTICAL_ALIGNMENTS",
    "Alignment",
    "Border",
    "CellStyle",
    "Color",
    "ColorLike",
    "Fill",
    "Font",
    "Side",
    "normalize_color",
]

# Index in these tuples == BIFF (xls) code.  Names follow OOXML / openpyxl.
FILL_PATTERNS: tuple[str | None, ...] = (
    None, "solid", "mediumGray", "darkGray", "lightGray",
    "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid",
    "darkTrellis", "lightHorizontal", "lightVertical", "lightDown", "lightUp",
    "lightGrid", "lightTrellis", "gray125", "gray0625",
)
BORDER_STYLES: tuple[str | None, ...] = (
    None, "thin", "medium", "dashed", "dotted", "thick", "double", "hair",
    "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot",
    "mediumDashDotDot", "slantDashDot",
)
HORIZONTAL_ALIGNMENTS: tuple[str, ...] = (
    "general", "left", "center", "right", "fill", "justify",
    "centerContinuous", "distributed",
)
VERTICAL_ALIGNMENTS: tuple[str, ...] = (
    "top", "center", "bottom", "justify", "distributed",
)
# BIFF codes: none=0, single=1, double=2, singleAccounting=0x21, doubleAccounting=0x22
UNDERLINE_STYLES: dict[str | None, int] = {
    None: 0, "single": 1, "double": 2,
    "singleAccounting": 0x21, "doubleAccounting": 0x22,
}
VERT_ALIGN_STYLES: tuple[str | None, ...] = (None, "superscript", "subscript")

_HEX6 = re.compile(r"[0-9A-Fa-f]{6}")
_HEX8 = re.compile(r"[0-9A-Fa-f]{8}")


#: Theme color slots in the order of the xlsx ``theme=`` index.
THEME_COLOR_NAMES: tuple[str, ...] = (
    "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3",
    "accent4", "accent5", "accent6", "hlink", "folHlink",
)
#: Office 2007-2010 default theme (also what openpyxl writes for new books).
DEFAULT_THEME_COLORS: tuple[str, ...] = (
    "FFFFFF", "000000", "EEECE1", "1F497D", "4F81BD", "C0504D",
    "9BBB59", "8064A2", "4BACC6", "F79646", "0000FF", "800080",
)


def apply_tint(rgb: str, tint: float) -> str:
    """Lighten (tint > 0) or darken (tint < 0) like Excel does (HLS)."""
    if not tint:
        return rgb
    r, g, b = (int(rgb[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    l = l * (1 + tint) if tint < 0 else l * (1 - tint) + tint
    r, g, b = colorsys.hls_to_rgb(h, l, s)
    return "{:02X}{:02X}{:02X}".format(*(round(v * 255) for v in (r, g, b)))


@dataclass(frozen=True, slots=True)
class Color:
    """A color: an ``"RRGGBB"`` value, optionally referring to a theme color.

    ``rgb`` is always the resolved value (for a theme color, the theme color
    with ``tint`` applied).  Two colors are equal only if ``rgb``, ``theme``
    and ``tint`` all match; a Color never equals a plain string, so compare
    ``color.rgb == "FF0000"`` to test the visible color.

    Create a theme color with ``wb.theme_color(4)`` (resolved against that
    workbook's theme) or ``Color.theme_color(4)`` (default Office theme).
    In xls, which has no themes, only the RGB value is stored.
    """

    rgb: str
    theme: int | None = None
    tint: float = 0.0

    def __post_init__(self) -> None:
        object.__setattr__(self, "rgb", _normalize_rgb(self.rgb))
        theme, tint = self.theme, self.tint
        if theme is not None and (
            not isinstance(theme, int) or isinstance(theme, bool)
            or not 0 <= theme < len(THEME_COLOR_NAMES)
        ):
            raise ValueError(f"theme index must be an int in 0..{len(THEME_COLOR_NAMES) - 1}, not {theme!r}")
        if isinstance(tint, bool) or not isinstance(tint, (int, float)) or not -1.0 <= tint <= 1.0:
            raise ValueError(f"tint must be a number in -1.0..1.0, not {tint!r}")
        if theme is None and tint:
            raise ValueError("tint requires a theme color")
        object.__setattr__(self, "tint", float(tint))

    @classmethod
    def theme_color(cls, index: int, tint: float = 0.0,
                    theme_colors: tuple[str, ...] | list[str] = DEFAULT_THEME_COLORS) -> Color:
        """Theme color ``index`` (see :data:`THEME_COLOR_NAMES`), lightened
        or darkened by ``tint``; the RGB value is resolved from
        ``theme_colors`` (the default Office theme unless given)."""
        if not isinstance(index, int) or isinstance(index, bool) or not 0 <= index < len(theme_colors):
            raise ValueError(f"theme index must be an int in 0..{len(theme_colors) - 1}, not {index!r}")
        if isinstance(tint, bool) or not isinstance(tint, (int, float)) or not -1.0 <= tint <= 1.0:
            raise ValueError(f"tint must be a number in -1.0..1.0, not {tint!r}")
        return cls(apply_tint(theme_colors[index], float(tint)), index, tint)

    @property
    def is_theme(self) -> bool:
        return self.theme is not None

    def without_theme(self) -> Color:
        """The same visible color as a plain RGB color."""
        return self if self.theme is None else Color(self.rgb)

    def __repr__(self) -> str:
        if self.theme is None:
            return f"Color({self.rgb!r})"
        tint = f", tint={self.tint!r}" if self.tint else ""
        return f"Color({self.rgb!r}, theme={self.theme}{tint})"


ColorLike = Color | str | tuple[int, int, int]


def normalize_color(value: ColorLike | None) -> Color | None:
    """Convert to a :class:`Color`.

    Accepts a Color (returned unchanged), ``"RRGGBB"``, ``"#RRGGBB"``,
    ``"AARRGGBB"`` (alpha is dropped) or an ``(r, g, b)`` tuple.  ``None``
    stays ``None`` (automatic).
    """
    if value is None or isinstance(value, Color):
        return value
    return Color(_normalize_rgb(value))


def _normalize_rgb(value: object) -> str:
    if isinstance(value, tuple):
        if len(value) != 3 or not all(isinstance(v, int) and 0 <= v <= 255 for v in value):
            raise ValueError(f"invalid RGB tuple: {value!r}")
        return "{:02X}{:02X}{:02X}".format(*value)
    if not isinstance(value, str):
        raise TypeError(f"color must be str, tuple or None, not {type(value).__name__}")
    s = value.removeprefix("#")
    if _HEX8.fullmatch(s):
        s = s[2:]
    if not _HEX6.fullmatch(s):
        raise ValueError(f"invalid color: {value!r} (expected 'RRGGBB')")
    return s.upper()


def _check_choice(name: str, value: object, choices) -> None:
    if value not in choices:
        allowed = ", ".join(repr(c) for c in choices)
        raise ValueError(f"invalid {name}: {value!r} (allowed: {allowed})")


class _StyleBase:
    def replace(self, **changes) -> Self:
        """Return a copy with the given fields replaced."""
        return dataclasses.replace(self, **changes)  # type: ignore[type-var]


@dataclass(frozen=True, slots=True)
class Font(_StyleBase):
    """Font settings.  ``name``/``size`` of ``None`` mean the workbook default."""

    name: str | None = None
    size: float | None = None
    bold: bool = False
    italic: bool = False
    underline: str | None = None
    strike: bool = False
    color: Color | None = None
    vert_align: str | None = None  # None, "superscript", "subscript"

    def __post_init__(self) -> None:
        object.__setattr__(self, "color", normalize_color(self.color))
        if self.size is not None:
            object.__setattr__(self, "size", float(self.size))
        _check_choice("underline", self.underline, UNDERLINE_STYLES)
        _check_choice("vert_align", self.vert_align, VERT_ALIGN_STYLES)


@dataclass(frozen=True, slots=True)
class Fill(_StyleBase):
    """Pattern fill.

    For a plain background color use ``Fill.solid("FFFF00")``; the visible
    color of a solid fill is ``fg_color`` (this mirrors Excel itself).
    """

    pattern: str | None = None
    fg_color: Color | None = None
    bg_color: Color | None = None

    def __post_init__(self) -> None:
        _check_choice("pattern", self.pattern, FILL_PATTERNS)
        object.__setattr__(self, "fg_color", normalize_color(self.fg_color))
        object.__setattr__(self, "bg_color", normalize_color(self.bg_color))

    @classmethod
    def solid(cls, color: ColorLike) -> Fill:
        return cls(pattern="solid", fg_color=normalize_color(color))

    @property
    def background_color(self) -> Color | None:
        """The cell background color for a solid fill, else ``None``."""
        return self.fg_color if self.pattern == "solid" else None


@dataclass(frozen=True, slots=True)
class Side(_StyleBase):
    """One edge of a border.  ``style=None`` means no line."""

    style: str | None = None
    color: Color | None = None

    def __post_init__(self) -> None:
        _check_choice("border style", self.style, BORDER_STYLES)
        object.__setattr__(self, "color", normalize_color(self.color))


@dataclass(frozen=True, slots=True)
class Border(_StyleBase):
    left: Side = field(default_factory=Side)
    right: Side = field(default_factory=Side)
    top: Side = field(default_factory=Side)
    bottom: Side = field(default_factory=Side)

    @classmethod
    def all(cls, style: str = "thin", color: ColorLike | None = None) -> Border:
        """A box border with the same line on all four edges."""
        s = Side(style, color)
        return cls(s, s, s, s)


@dataclass(frozen=True, slots=True)
class Alignment(_StyleBase):
    horizontal: str = "general"
    vertical: str = "bottom"
    wrap_text: bool = False
    shrink_to_fit: bool = False
    indent: int = 0
    # 0-90: counter-clockwise degrees, 91-180: 1-90 degrees clockwise,
    # 255: vertical (stacked) text.  Same encoding as Excel/openpyxl.
    text_rotation: int = 0

    def __post_init__(self) -> None:
        _check_choice("horizontal alignment", self.horizontal, HORIZONTAL_ALIGNMENTS)
        _check_choice("vertical alignment", self.vertical, VERTICAL_ALIGNMENTS)
        if not (0 <= self.text_rotation <= 180 or self.text_rotation == 255):
            raise ValueError(f"invalid text_rotation: {self.text_rotation!r}")
        if not 0 <= self.indent <= 255:
            raise ValueError(f"invalid indent: {self.indent!r} (0-255)")


@dataclass(frozen=True, slots=True)
class CellStyle(_StyleBase):
    """The complete formatting of a cell."""

    font: Font = field(default_factory=Font)
    fill: Fill = field(default_factory=Fill)
    border: Border = field(default_factory=Border)
    alignment: Alignment = field(default_factory=Alignment)
    number_format: str = "General"

    def without_theme(self) -> CellStyle:
        """The same look with theme colors replaced by plain RGB colors --
        e.g. to compare a style with one that went through xls."""
        def plain(c: Color | None) -> Color | None:
            return None if c is None else c.without_theme()

        def side(sd: Side) -> Side:
            return sd.replace(color=plain(sd.color))

        b = self.border
        return self.replace(
            font=self.font.replace(color=plain(self.font.color)),
            fill=self.fill.replace(fg_color=plain(self.fill.fg_color), bg_color=plain(self.fill.bg_color)),
            border=Border(side(b.left), side(b.right), side(b.top), side(b.bottom)),
        )

