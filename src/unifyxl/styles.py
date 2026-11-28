"""Represent cell formatting independently of the workbook format.

Style objects are immutable frozen dataclasses. Font, fill, side, border,
alignment, and cell-style objects provide ``replace(...)`` to create a modified
copy, for example::

    cell.font = cell.font.replace(bold=True)

For a ``Color`` copy, use ``dataclasses.replace(color, **changes)``.

Colors are :class:`Color` objects with a resolved ``"RRGGBB"`` value in
``color.rgb``. ``None`` means automatic color. Style constructors also accept
hex strings and RGB tuples and normalize them to ``Color`` objects. Theme
references and tints are retained in xlsx; xls stores only palette colors,
which may approximate the requested RGB values when the palette is full.
"""

from __future__ import annotations

import colorsys
import dataclasses
import re
import sys
from dataclasses import dataclass, field
from typing import Literal, get_args

if sys.version_info >= (3, 11):
    from typing import Self
else:  # pragma: no cover
    from typing_extensions import Self

__all__ = [
    "BORDER_STYLES",
    "FILL_PATTERNS",
    "HORIZONTAL_ALIGNMENTS",
    "THEME_COLOR_NAMES",
    "UNDERLINE_STYLES",
    "VERTICAL_ALIGNMENTS",
    "Alignment",
    "Border",
    "BorderStyle",
    "CellStyle",
    "Color",
    "ColorLike",
    "Fill",
    "FillPattern",
    "Font",
    "HorizontalAlignment",
    "Side",
    "UnderlineStyle",
    "VertAlign",
    "VerticalAlignment",
    "normalize_color",
]

# The allowed style names are Literal types, so type checkers and editors can
# check and complete them; the tuples below are derived from them for runtime
# validation.  Names follow OOXML / openpyxl.  The order of each Literal is
# significant: a name's index in the derived tuple is its BIFF (xls) code.

#: Fill pattern name (``None``, meaning no fill, is accepted separately).
FillPattern = Literal[
    "solid", "mediumGray", "darkGray", "lightGray",
    "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid",
    "darkTrellis", "lightHorizontal", "lightVertical", "lightDown", "lightUp",
    "lightGrid", "lightTrellis", "gray125", "gray0625",
]
#: Border line style name (``None``, meaning no line, is accepted separately).
BorderStyle = Literal[
    "thin", "medium", "dashed", "dotted", "thick", "double", "hair",
    "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot",
    "mediumDashDotDot", "slantDashDot",
]
#: Horizontal alignment name.
HorizontalAlignment = Literal[
    "general", "left", "center", "right", "fill", "justify",
    "centerContinuous", "distributed",
]
#: Vertical alignment name.
VerticalAlignment = Literal["top", "center", "bottom", "justify", "distributed"]
#: Font underline style name (``None``, meaning no underline, is accepted separately).
UnderlineStyle = Literal["single", "double", "singleAccounting", "doubleAccounting"]
#: Font vertical alignment name (``None``, meaning normal text, is accepted separately).
VertAlign = Literal["superscript", "subscript"]

#: Allowed fill patterns; tuple indexes are BIFF (xls) pattern codes.
FILL_PATTERNS: tuple[FillPattern | None, ...] = (None, *get_args(FillPattern))
#: Allowed border lines; tuple indexes are BIFF (xls) border codes.
BORDER_STYLES: tuple[BorderStyle | None, ...] = (None, *get_args(BorderStyle))
#: Allowed horizontal alignments, ordered by BIFF (xls) code.
HORIZONTAL_ALIGNMENTS: tuple[HorizontalAlignment, ...] = get_args(HorizontalAlignment)
#: Allowed vertical alignments, ordered by BIFF (xls) code.
VERTICAL_ALIGNMENTS: tuple[VerticalAlignment, ...] = get_args(VerticalAlignment)
#: Font underline styles; ``None`` means no underline.
UNDERLINE_STYLES: tuple[UnderlineStyle | None, ...] = (None, *get_args(UnderlineStyle))
#: Font vertical alignments, ordered by BIFF (xls) escapement code.
VERT_ALIGN_STYLES: tuple[VertAlign | None, ...] = (None, *get_args(VertAlign))

_HEX6 = re.compile(r"[0-9A-Fa-f]{6}")
_HEX8 = re.compile(r"[0-9A-Fa-f]{8}")


#: The 12 theme slot names in 0-based xlsx theme-index order.
THEME_COLOR_NAMES: tuple[str, ...] = (
    "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3",
    "accent4", "accent5", "accent6", "hlink", "folHlink",
)
#: Office 2007-2010 RGB defaults, in THEME_COLOR_NAMES order.
#: New workbooks use these colors; xls files have no native theme.
DEFAULT_THEME_COLORS: tuple[str, ...] = (
    "FFFFFF", "000000", "EEECE1", "1F497D", "4F81BD", "C0504D",
    "9BBB59", "8064A2", "4BACC6", "F79646", "0000FF", "800080",
)


#: Apply an HLS tint to RGB; see the function for inputs and return value.
def apply_tint(rgb: str, tint: float) -> str:
    """Lighten or darken RGB using Excel-style HLS luminance adjustment.

    Args:
        rgb: A six-digit ``"RRGGBB"`` hexadecimal string.
        tint: Amount in ``-1.0..1.0``. Negative values darken toward black;
            positive values lighten toward white. Zero returns ``rgb`` unchanged.
            The range is not validated by this helper.

    Returns:
        The tinted RGB string, in uppercase when a nonzero tint is applied.

    Raises:
        ValueError: A component cannot be parsed as hexadecimal for nonzero tint.
    """
    if not tint:
        return rgb
    r, g, b = (int(rgb[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    l = l * (1 + tint) if tint < 0 else l * (1 - tint) + tint
    r, g, b = colorsys.hls_to_rgb(h, l, s)
    return "{:02X}{:02X}{:02X}".format(*(round(v * 255) for v in (r, g, b)))


@dataclass(frozen=True, slots=True)
class Color:
    """An immutable RGB color with an optional theme reference and tint.

    ``rgb`` holds the resolved visible color. Direct construction normalizes the
    RGB input but does not resolve ``theme`` or apply ``tint``; use
    :meth:`theme_color` or :meth:`unifyxl.Workbook.theme_color` for resolution.
    Equality compares ``rgb``, ``theme``, and ``tint``. A ``Color`` is never equal
    to a string; compare ``color.rgb`` to test visible colors.

    Use ``dataclasses.replace(color, **changes)`` to create a modified copy.
    Changing theme metadata this way does not recalculate ``rgb``. An xlsx file
    can preserve the theme reference; xls stores only the RGB palette result.

    Attributes:
        rgb (str): Required visible color, normalized to uppercase ``"RRGGBB"``.
            Construction also accepts ``"#RRGGBB"``, eight-digit ARGB with
            optional ``#`` (alpha is discarded), or a three-integer RGB tuple
            with components in ``0..255``. No default.
        theme (int | None): Theme slot in ``0..11``, in ``THEME_COLOR_NAMES``
            order. Defaults to ``None`` for plain RGB. Booleans are rejected.
        tint (float): Theme tint in ``-1.0..1.0``, defaulting to ``0.0``.
            Nonzero tint requires a theme; booleans are rejected.

    Raises:
        ValueError: The RGB notation, theme index, or tint is invalid, or a
            nonzero tint is given without a theme.
        TypeError: The RGB input is neither a string nor a tuple.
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
        """Resolve a theme slot and tint into a color with theme metadata.

        Args:
            index: 0-based theme slot in ``THEME_COLOR_NAMES`` order, normally
                ``0..11``. Must also exist in ``theme_colors``; booleans are rejected.
            tint: Number in ``-1.0..1.0``; negative darkens and positive lightens.
                Defaults to ``0.0``. Booleans are rejected.
            theme_colors: RGB strings indexed by theme slot. Defaults to the
                12 Office 2007-2010 colors in ``DEFAULT_THEME_COLORS``.

        Returns:
            A ``Color`` containing the resolved RGB, slot index, and tint.

        Raises:
            ValueError: The index, tint, or selected RGB value is invalid.
            TypeError: The selected RGB input has an unsupported type.
        """
        if not isinstance(index, int) or isinstance(index, bool) or not 0 <= index < len(theme_colors):
            raise ValueError(f"theme index must be an int in 0..{len(theme_colors) - 1}, not {index!r}")
        if isinstance(tint, bool) or not isinstance(tint, (int, float)) or not -1.0 <= tint <= 1.0:
            raise ValueError(f"tint must be a number in -1.0..1.0, not {tint!r}")
        return cls(apply_tint(theme_colors[index], float(tint)), index, tint)

    @property
    def is_theme(self) -> bool:
        """bool: Read-only flag indicating whether a theme slot is present."""
        return self.theme is not None

    def without_theme(self) -> Color:
        """Remove theme metadata while keeping the resolved visible color.

        Returns:
            A plain RGB ``Color`` with zero tint, or this instance if already plain.
        """
        return self if self.theme is None else Color(self.rgb)

    def __repr__(self) -> str:
        if self.theme is None:
            return f"Color({self.rgb!r})"
        tint = f", tint={self.tint!r}" if self.tint else ""
        return f"Color({self.rgb!r}, theme={self.theme}{tint})"


#: Accepted color input: a Color, hex string, or RGB integer tuple.
ColorLike = Color | str | tuple[int, int, int]


def normalize_color(value: ColorLike | None) -> Color | None:
    """Normalize a color input while preserving existing color metadata.

    Args:
        value: A ``Color``, ``None``, a six-digit RGB or eight-digit ARGB hex
            string (optionally prefixed by ``#``), or a three-integer RGB tuple
            with components in ``0..255``. Alpha is discarded from ARGB input.

    Returns:
        The input unchanged for ``Color`` and ``None``; otherwise a ``Color``
        with uppercase RGB. ``None`` represents the automatic application color.

    Raises:
        ValueError: A string or tuple is not valid RGB or ARGB input.
        TypeError: The input has an unsupported type.

    Example:
        Normalize a hex string or RGB tuple::

            normalize_color("#ff0000").rgb  # "FF0000"
            normalize_color((0, 128, 255)).rgb  # "0080FF"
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
        """Create an immutable copy with selected fields replaced.

        Args:
            **changes: Dataclass field names and replacement values. The class's
                constructor validation and color normalization run on the new copy.

        Returns:
            A new instance of the same style class; the original is unchanged.

        Raises:
            TypeError: A field name is unknown, or a replacement has an unsupported
                type for the constructor's conversions.
            ValueError: A replacement fails the style class's validation.
        """
        return dataclasses.replace(self, **changes)  # type: ignore[type-var]


@dataclass(frozen=True, slots=True)
class Font(_StyleBase):
    """Immutable font settings, with workbook defaults for name and size.

    Use ``replace(**changes)`` to create a modified copy. Color inputs are
    normalized by :func:`normalize_color`. The xls writer rounds size to
    increments of 1/20 point.

    Attributes:
        name (str | None): Typeface name. Defaults to ``None`` to use the
            workbook's default font name.
        size (float | None): Font size in points, converted to ``float`` when
            provided. Defaults to ``None`` to use the workbook's default size.
        bold (bool): Whether to use bold text. Defaults to ``False``.
        italic (bool): Whether to use italic text. Defaults to ``False``.
        underline (UnderlineStyle | None): ``None``, ``"single"``, ``"double"``,
            ``"singleAccounting"``, or ``"doubleAccounting"``. Defaults to
            ``None`` for no underline; see ``UNDERLINE_STYLES``.
        strike (bool): Whether to strike through text. Defaults to ``False``.
        color (Color | None): Text color, accepting ``ColorLike`` inputs during
            construction. Defaults to ``None`` for automatic color.
        vert_align (VertAlign | None): ``None``, ``"superscript"``, or
            ``"subscript"``. Defaults to ``None`` for normal text.

    Raises:
        ValueError: Underline, vertical alignment, color, or size conversion is
            invalid.
        TypeError: A color type or size conversion is unsupported.
    """

    name: str | None = None
    size: float | None = None
    bold: bool = False
    italic: bool = False
    underline: UnderlineStyle | None = None
    strike: bool = False
    color: Color | None = None
    vert_align: VertAlign | None = None

    def __post_init__(self) -> None:
        object.__setattr__(self, "color", normalize_color(self.color))
        if self.size is not None:
            object.__setattr__(self, "size", float(self.size))
        _check_choice("underline", self.underline, UNDERLINE_STYLES)
        _check_choice("vert_align", self.vert_align, VERT_ALIGN_STYLES)


@dataclass(frozen=True, slots=True)
class Fill(_StyleBase):
    """An immutable pattern fill with foreground and background colors.

    Use ``replace(**changes)`` to create a modified copy. For a solid cell
    background, use ``Fill.solid("FFFF00")``; its visible color is ``fg_color``.

    Attributes:
        pattern (FillPattern | None): A value from ``FILL_PATTERNS``, including
            ``"solid"``, gray patterns, and directional patterns. Defaults to
            ``None`` for no fill.
        fg_color (Color | None): Foreground or solid-fill color, accepting
            ``ColorLike`` inputs. Defaults to ``None`` for automatic color.
        bg_color (Color | None): Background color of a pattern, accepting
            ``ColorLike`` inputs. Defaults to ``None`` for automatic color.
            For a solid fill the visible color comes from ``fg_color`` instead.

    Raises:
        ValueError: The pattern or a color value is invalid.
        TypeError: A color has an unsupported type.
    """

    pattern: FillPattern | None = None
    fg_color: Color | None = None
    bg_color: Color | None = None

    def __post_init__(self) -> None:
        _check_choice("pattern", self.pattern, FILL_PATTERNS)
        object.__setattr__(self, "fg_color", normalize_color(self.fg_color))
        object.__setattr__(self, "bg_color", normalize_color(self.bg_color))

    @classmethod
    def solid(cls, color: ColorLike) -> Fill:
        """Create a solid fill with the given visible background color.

        Args:
            color: A ``ColorLike`` input accepted by :func:`normalize_color`.

        Returns:
            A fill with ``pattern="solid"``, normalized ``fg_color``, and no
            explicit pattern background color.

        Raises:
            ValueError: The color value is invalid.
            TypeError: The color has an unsupported type.
        """
        return cls(pattern="solid", fg_color=normalize_color(color))

    @property
    def background_color(self) -> Color | None:
        """Color | None: Read-only visible color for a solid fill.

        Returns ``None`` for other patterns or a solid fill with automatic color.
        """
        return self.fg_color if self.pattern == "solid" else None


@dataclass(frozen=True, slots=True)
class Side(_StyleBase):
    """An immutable line style and color for one border edge.

    Use ``replace(**changes)`` to create a modified copy.

    Attributes:
        style (BorderStyle | None): A value from ``BORDER_STYLES``, such as ``"thin"``,
            ``"medium"``, ``"dashed"``, or ``"double"``. Defaults to ``None``
            for no line.
        color (Color | None): Line color, accepting ``ColorLike`` inputs.
            Defaults to ``None`` for automatic color.

    Raises:
        ValueError: The line style or color value is invalid.
        TypeError: The color has an unsupported type.
    """

    style: BorderStyle | None = None
    color: Color | None = None

    def __post_init__(self) -> None:
        _check_choice("border style", self.style, BORDER_STYLES)
        object.__setattr__(self, "color", normalize_color(self.color))


@dataclass(frozen=True, slots=True)
class Border(_StyleBase):
    """Immutable left, right, top, and bottom borders of a cell.

    Use ``replace(**changes)`` to create a modified copy, or :meth:`all` for
    matching edges. Diagonal and internal borders are outside this model.

    Attributes:
        left (Side): Left edge. Defaults to ``Side()`` with no line.
        right (Side): Right edge. Defaults to ``Side()`` with no line.
        top (Side): Top edge. Defaults to ``Side()`` with no line.
        bottom (Side): Bottom edge. Defaults to ``Side()`` with no line.
    """
    left: Side = field(default_factory=Side)
    right: Side = field(default_factory=Side)
    top: Side = field(default_factory=Side)
    bottom: Side = field(default_factory=Side)

    @classmethod
    def all(cls, style: BorderStyle | None = "thin", color: ColorLike | None = None) -> Border:
        """Create a box border with the same line on all four edges.

        Args:
            style: Line style from ``BORDER_STYLES``. Defaults to ``"thin"``.
                ``None`` removes the line.
            color: Color input accepted by :func:`normalize_color`. Defaults to
                ``None`` for automatic color.

        Returns:
            A ``Border`` whose four edges share the same immutable ``Side``.

        Raises:
            ValueError: The line style or color value is invalid.
            TypeError: The color has an unsupported type.
        """
        s = Side(style, color)
        return cls(s, s, s, s)


@dataclass(frozen=True, slots=True)
class Alignment(_StyleBase):
    """Immutable text alignment and layout settings.

    Use ``replace(**changes)`` to create a modified copy.

    Attributes:
        horizontal (HorizontalAlignment): A value from ``HORIZONTAL_ALIGNMENTS``: ``"general"``,
            ``"left"``, ``"center"``, ``"right"``, ``"fill"``, ``"justify"``,
            ``"centerContinuous"``, or ``"distributed"``. Defaults to
            ``"general"``.
        vertical (VerticalAlignment): A value from ``VERTICAL_ALIGNMENTS``: ``"top"``,
            ``"center"``, ``"bottom"``, ``"justify"``, or ``"distributed"``.
            Defaults to ``"bottom"``.
        wrap_text (bool): Whether text wraps within the cell. Defaults to
            ``False``.
        shrink_to_fit (bool): Whether text shrinks to fit the cell. Defaults to
            ``False``.
        indent (int): Indent level in ``0..255``, defaulting to 0. Saving to xls
            clips this to 15.
        text_rotation (int): Excel rotation code, defaulting to 0. Codes
            ``0..90`` mean counterclockwise degrees; ``91..180`` mean 1 through
            90 clockwise degrees; 255 stacks text vertically.

    Raises:
        ValueError: An alignment choice, indent, or rotation is out of range.
    """
    horizontal: HorizontalAlignment = "general"
    vertical: VerticalAlignment = "bottom"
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
    """Immutable formatting supported by both workbook backends.

    Use ``replace(**changes)`` to create a modified copy. Nested style parts are
    immutable too, so update them with their own ``replace()`` methods.

    Attributes:
        font (Font): Font settings. Defaults to ``Font()`` with the workbook's
            default name and size and otherwise unadorned text.
        fill (Fill): Pattern fill. Defaults to ``Fill()`` with no fill.
        border (Border): Four edge borders. Defaults to ``Border()`` with no
            lines.
        alignment (Alignment): Text layout. Defaults to ``Alignment()`` with
            general horizontal alignment and bottom vertical alignment.
        number_format (str): Excel number format code. Defaults to
            ``"General"``. The code affects display and date/time interpretation.
    """

    font: Font = field(default_factory=Font)
    fill: Fill = field(default_factory=Fill)
    border: Border = field(default_factory=Border)
    alignment: Alignment = field(default_factory=Alignment)
    number_format: str = "General"

    def without_theme(self) -> CellStyle:
        """Replace theme colors throughout the style with their resolved RGB.

        This is useful when comparing styles before and after saving through xls,
        which cannot retain theme metadata. Palette approximation can still change
        the visible colors in xls.

        Returns:
            A new ``CellStyle`` with plain RGB font, fill, and border colors.
            Other fields are unchanged.
        """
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

