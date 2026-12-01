"""xlsx backend: a thin wrapper around openpyxl objects.

Everything the caller does not touch is left to openpyxl, so a load/save
round trip keeps as much of the original file as openpyxl itself does.
"""

from __future__ import annotations

import bisect
import colorsys
import copy
import datetime
import io
import math
import os
import re
import warnings
import xml.etree.ElementTree as ET
import zipfile
from typing import IO, Any

import openpyxl
from openpyxl.cell.cell import Cell as OCell
from openpyxl.cell.cell import MergedCell
from openpyxl.drawing.geometry import PresetGeometry2D
from openpyxl.drawing.spreadsheet_drawing import _check_anchor
from openpyxl.styles import Alignment as OAlignment
from openpyxl.styles import Border as OBorder
from openpyxl.styles import Color as OColor
from openpyxl.styles import Font as OFont
from openpyxl.styles import PatternFill as OPatternFill
from openpyxl.styles import Side as OSide
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_to_tuple

from . import _xlsxio
from ._base import CellValue, Workbook, Worksheet
from ._dmlcolor import EMU, ThemeStyles
from ._drawing import Drawing, Package, Shape
from .shapes import (
    AbsoluteAnchor,
    AnchorPoint,
    OneCellAnchor,
    Placement,
    ShapeAnchor,
    ShapeBounds,
    ShapeFill,
    ShapeLine,
    TwoCellAnchor,
    clamp_points,
)
from .styles import (
    DEFAULT_THEME_COLORS,
    THEME_COLOR_NAMES,
    Alignment,
    Border,
    CellStyle,
    Color,
    Fill,
    Font,
    Side,
    apply_tint,
)
from .utils import MAX_COLUMN, MAX_ROW, CellRange, check_row, column_index

_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_DEFAULT_THEME = list(DEFAULT_THEME_COLORS)


def _linear_to_srgb(v: float) -> int:
    v = min(1.0, max(0.0, v))
    v = 12.92 * v if v <= 0.0031308 else 1.055 * v ** (1 / 2.4) - 0.055
    return round(v * 255)


def _percent(text: str | None) -> float:
    """A DrawingML percentage as a fraction: "50000" (1/1000 %) or "50%".
    Missing or non-finite values raise ValueError."""
    if text is None:
        raise ValueError("missing value")
    t = text.strip()
    v = float(t[:-1]) / 100 if t.endswith("%") else int(t) / 100000
    if not math.isfinite(v):
        raise ValueError(f"non-finite value: {text!r}")
    return v


def _hex_rgb(text: str | None) -> str:
    """DrawingML ST_HexColorRGB: exactly six hex digits (no alpha)."""
    if text is None or not re.fullmatch(r"[0-9A-Fa-f]{6}", text):
        raise ValueError(f"invalid RGB hex: {text!r}")
    return text.upper()


def _parse_xml(xml: bytes | str) -> ET.Element | None:
    try:
        return ET.fromstring(xml)
    except (ET.ParseError, ValueError, LookupError):  # bad XML or encoding
        return None


def _scheme_color(el: ET.Element) -> str | None:
    """RGB of one DrawingML color element of a theme color scheme, or
    ``None`` if its notation (or a color transform in it) is unsupported."""
    if len(el):  # <a:lumMod/>, <a:sat/>, ... transforms: not applied
        return None
    tag = el.tag.removeprefix(_A)
    try:
        if tag == "srgbClr":
            return _hex_rgb(el.get("val"))
        if tag == "sysClr":
            return _hex_rgb(el.get("lastClr"))
        if tag == "scrgbClr":  # linear RGB
            r, g, b = (_percent(el.get(k)) for k in ("r", "g", "b"))
            return "{:02X}{:02X}{:02X}".format(*map(_linear_to_srgb, (r, g, b)))
        if tag == "hslClr":  # hue in 1/60000 degree
            hue = el.get("hue")
            if hue is None:
                raise ValueError("missing hue")
            hue_value = int(hue)
            if not 0 <= hue_value < 21600000:  # ST_PositiveFixedAngle
                raise ValueError(f"hue out of range: {hue!r}")
            h = hue_value / 21600000
            sat, lum = (min(1.0, max(0.0, _percent(el.get(k)))) for k in ("sat", "lum"))
            rgb = colorsys.hls_to_rgb(h % 1.0, lum, sat)
            return "{:02X}{:02X}{:02X}".format(*(round(v * 255) for v in rgb))
    except (TypeError, ValueError, OverflowError):
        return None
    return None  # prstClr etc.: not supported


def _parse_theme_colors(theme_xml: bytes | str | None) -> list[str]:
    """Theme color list in the order Excel's ``theme=`` index uses
    (lt1, dk1, lt2, dk2, accent1-6, hlink, folHlink)."""
    if not theme_xml:
        return list(_DEFAULT_THEME)
    root = _parse_xml(theme_xml)
    if root is None:
        warnings.warn("unreadable theme; the default theme colors are used", stacklevel=4)
        return list(_DEFAULT_THEME)
    scheme = root.find(f".//{_A}clrScheme")
    if scheme is None:
        return list(_DEFAULT_THEME)
    found: dict[str, str] = {}
    unknown: list[str] = []
    for name in THEME_COLOR_NAMES:
        slot = scheme.find(f"{_A}{name}")
        rgb = _scheme_color(slot[0]) if slot is not None and len(slot) else None
        if rgb:
            found[name] = rgb
        else:
            unknown.append(name)
    if unknown:
        warnings.warn(
            f"theme color(s) {', '.join(unknown)} are missing or use an unsupported notation or "
            f"color transform; the default theme colors are used for them", stacklevel=4,
        )
    return [found.get(n, d) for n, d in zip(THEME_COLOR_NAMES, _DEFAULT_THEME)]


_CLR_SCHEME_RE = re.compile(r"<a:clrScheme\b.*?</a:clrScheme>", re.DOTALL)
# Element order required by the DrawingML schema (differs from theme= order).
_CLR_SCHEME_ORDER = ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3",
                     "accent4", "accent5", "accent6", "hlink", "folHlink")


def _theme_xml_with_colors(colors: tuple[str, ...]) -> str:
    """openpyxl's default theme with its color scheme replaced."""
    from openpyxl.writer.theme import theme_xml

    by_name = dict(zip(THEME_COLOR_NAMES, colors, strict=True))
    slots = "".join(
        f'<a:{name}><a:srgbClr val="{Color(by_name[name]).rgb}"/></a:{name}>'
        for name in _CLR_SCHEME_ORDER
    )
    xml, n = _CLR_SCHEME_RE.subn(f'<a:clrScheme name="Custom">{slots}</a:clrScheme>', theme_xml, count=1)
    assert n == 1
    return xml


_REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _has_part_references(xml: bytes | str) -> bool:
    """Whether a theme refers to other package parts (e.g. texture images
    through r:embed), which are not carried along with the XML."""
    root = _parse_xml(xml)
    if root is None:
        return True  # can't tell; don't copy it
    return any(k.startswith(_REL_NS) for el in root.iter() for k in el.attrib)


def _sheet_parts(data: bytes) -> dict[str, str]:
    """Part name of every sheet, by title."""
    from openpyxl.reader.excel import ExcelReader, _find_workbook_part
    from openpyxl.reader.workbook import WorkbookParser

    reader = ExcelReader(io.BytesIO(data))
    reader.read_manifest()
    parser = WorkbookParser(reader.archive, _find_workbook_part(reader.package).PartName[1:])
    parser.parse()
    return {sheet.name: rel.target for sheet, rel in parser.find_sheets()}


def _restore_merged_styles(owb: Any, data: bytes, paths: dict[str, str]) -> None:
    """Give every cell of a merged range back the style stored in the file.

    On load openpyxl resets non-anchor merged cells, copies the bottom-right
    cell's right/bottom border into the anchor and spreads the anchor's
    borders over the edge cells.  That loses e.g. fills and number formats
    and can invent borders, so re-read each merged cell's ``s`` (style index)
    from the sheet XML and restore it.
    """
    sheets = [ws for ws in owb.worksheets if ws.merged_cells.ranges]
    if not sheets:
        return
    archive = zipfile.ZipFile(io.BytesIO(data))
    styles = owb._cell_styles
    for ws in sheets:
        path = paths.get(ws.title)
        if path is None:
            continue
        targets = {rc for rng in ws.merged_cells.ranges for rc in rng.cells}
        found: dict[tuple[int, int], int] = {}
        # Like openpyxl, a <row>/<c> without "r" follows its predecessor.
        row_idx, col_idx = 0, 0
        with archive.open(path) as fh:
            for event, el in ET.iterparse(fh, events=("start", "end")):
                tag = el.tag.rpartition("}")[2]
                if event == "start":
                    if tag == "row":
                        r = el.get("r")
                        row_idx = int(r) if r else row_idx + 1
                        col_idx = 0
                    elif tag == "c":
                        ref = el.get("r")
                        if ref:
                            row_idx, col_idx = coordinate_to_tuple(ref)
                        else:
                            col_idx += 1
                        if (row_idx, col_idx) in targets:
                            found[(row_idx, col_idx)] = int(el.get("s") or 0)
                elif tag == "row":
                    el.clear()
        for rc in targets:
            sid = found.get(rc, 0)
            if not 0 <= sid < len(styles):
                continue
            cell = ws._cells.get(rc)
            if cell is None:
                if sid == 0:
                    continue
                cell = ws._cells[rc] = MergedCell(ws, *rc)
            cell._style = copy.copy(styles[sid])


class XlsxWorksheet(Worksheet):
    """A 1-based worksheet wrapper backed by an openpyxl worksheet.

    Use the inherited :class:`Worksheet` API for shared operations, or
    :attr:`openpyxl_worksheet` for features outside the common model. Changing
    one style part preserves unrelated openpyxl formatting. Cell handles use
    xlsx bounds of 1,048,576 rows and 16,384 columns.

    Args:
        workbook: Owning ``XlsxWorkbook``.
        ows: Existing openpyxl worksheet to wrap; it is retained, not copied.
    """
    def __init__(self, workbook: XlsxWorkbook, ows) -> None:
        super().__init__(workbook)
        self._ws = ows
        self._drawing: Drawing | None = None
        self._vml_controls = 0
        self._widthless: set[int] = set()  # first columns of <col>s without a width

    @property
    def openpyxl_worksheet(self):
        """openpyxl.worksheet.worksheet.Worksheet: Wrapped worksheet; read-only.

        The property cannot be reassigned, but the returned object is mutable.
        Direct changes affect the same worksheet used by unifyxl and provide access
        to features outside the common API, bypassing unifyxl validation.
        """
        return self._ws

    def _get_title(self) -> str:
        return self._ws.title

    def _set_title(self, value: str) -> None:
        self._ws.title = value

    # ---- values ------------------------------------------------------
    def _ocell(self, row: int, col: int):
        return self._ws._cells.get((row, col))

    def _get_value(self, row: int, col: int) -> CellValue:
        c = self._ocell(row, col)
        if c is None:
            return None
        v = c.value
        if c.data_type == "f" and not isinstance(v, str):
            v = getattr(v, "text", None) or str(v)  # ArrayFormula etc.
        return v

    def _set_value(self, row: int, col: int, value: CellValue, as_text: bool = False) -> None:
        c = self._ocell(row, col)
        if c is None:
            c = self._ws.cell(row=row, column=col)
        if isinstance(c, MergedCell):
            if value is None:
                return
            raise ValueError(f"cannot write into merged cell {c.coordinate}")
        c.value = value
        if as_text and isinstance(value, str):
            c.data_type = "s"  # literal text, even if it looks like "=..."/"#N/A"

    def _is_formula(self, row: int, col: int) -> bool:
        c = self._ocell(row, col)
        return c is not None and c.data_type == "f"

    def _is_error(self, row: int, col: int) -> bool:
        c = self._ocell(row, col)
        return c is not None and c.data_type == "e"

    def _stored_cells(self) -> list[tuple[int, int]]:
        return sorted(
            k for k, c in self._ws._cells.items()
            if c.value is not None or c.has_style
        )

    # ---- styles ------------------------------------------------------
    def _get_style(self, row: int, col: int) -> CellStyle:
        c = self._ocell(row, col)
        if c is None:
            c = OCell(self._ws, row=row, column=col)  # detached default cell
        wb: XlsxWorkbook = self._workbook  # type: ignore[assignment]
        return CellStyle(
            font=wb._font_from(c.font),
            fill=wb._fill_from(c.fill),
            border=wb._border_from(c.border),
            alignment=_alignment_from(c.alignment),
            number_format=c.number_format or "General",
        )

    def _set_style(self, row: int, col: int, style: CellStyle) -> None:
        wb: XlsxWorkbook = self._workbook  # type: ignore[assignment]
        c = self._ocell(row, col)
        if c is None:
            c = self._ws.cell(row=row, column=col)
        c.font = wb._font_to(style.font)
        c.fill = _fill_to(style.fill)
        c.border = _border_to(style.border)
        c.alignment = _alignment_to(style.alignment)
        if c.number_format != style.number_format:  # keep the id of built-in formats
            c.number_format = style.number_format

    def _set_style_part(self, row: int, col: int, name: str, value: Any) -> None:
        # Touch only the one openpyxl attribute, so that formatting the common
        # model cannot express (gradient fills, reading order, ...) survives.
        wb: XlsxWorkbook = self._workbook  # type: ignore[assignment]
        c = self._ocell(row, col)
        if c is None:
            c = self._ws.cell(row=row, column=col)
        if name == "font":
            c.font = wb._font_to(value)
        elif name == "fill":
            c.fill = _fill_to(value)
        elif name == "border":
            c.border = _border_to(value)
        elif name == "alignment":
            c.alignment = _alignment_to(value)
        elif name == "number_format":
            if c.number_format != value:
                c.number_format = value
        else:
            raise AssertionError(name)

    # ---- merges ------------------------------------------------------
    @property
    def merged_ranges(self) -> list[CellRange]:
        return sorted(
            CellRange(r.min_row, r.min_col, r.max_row, r.max_col)
            for r in self._ws.merged_cells.ranges
        )

    def _merge(self, rng: CellRange) -> None:
        self._ws.merge_cells(
            start_row=rng.min_row, start_column=rng.min_col,
            end_row=rng.max_row, end_column=rng.max_col,
        )

    def _unmerge(self, rng: CellRange) -> None:
        self._ws.unmerge_cells(
            start_row=rng.min_row, start_column=rng.min_col,
            end_row=rng.max_row, end_column=rng.max_col,
        )

    # ---- dimensions --------------------------------------------------
    def _find_col_dim(self, col: int):
        for dim in self._ws.column_dimensions.values():
            lo, hi = dim.min, dim.max
            if lo is None:
                lo = hi = column_index(dim.index)
            if lo <= col <= (hi or lo):
                return dim
        return None

    def get_column_width(self, col: int | str) -> float | None:
        dim = self._find_col_dim(column_index(col))
        return float(dim.width) if dim is not None and dim.width else None

    def set_column_width(self, col: int | str, width: float | None) -> None:
        col = column_index(col)
        if width is not None and not 0 < width <= 255:
            raise ValueError(f"column width must be in (0, 255], not {width!r}")
        dims = self._ws.column_dimensions
        dim = self._find_col_dim(col)
        if dim is not None and dim.min is not None and dim.max is not None and dim.min != dim.max:
            # openpyxl groups adjacent equal columns into one <col min max>;
            # split it so that changing one column does not create overlaps.
            del dims[dim.index]
            for c in range(dim.min, dim.max + 1):
                part = copy.copy(dim)
                part.index = get_column_letter(c)
                part.min = part.max = c
                dims[part.index] = part
        letter = get_column_letter(col)
        if width is None:
            if letter in dims:
                dims[letter].width = 0  # falsy width is not written
        else:
            dims[letter].width = float(width)
            dims[letter].min = dims[letter].max = col

    def _custom_column_widths(self) -> dict[int, float]:
        out: dict[int, float] = {}
        for dim in self._ws.column_dimensions.values():
            if not dim.width:
                continue
            lo = dim.min if dim.min is not None else column_index(dim.index)
            hi = dim.max if dim.max is not None else lo
            for c in range(lo, hi + 1):
                out[c] = float(dim.width)
        return out

    def _custom_row_heights(self) -> dict[int, float]:
        return {
            r: float(d.height) for r, d in self._ws.row_dimensions.items()
            if d.height is not None
        }

    def get_row_height(self, row: int) -> float | None:
        dim = self._ws.row_dimensions.get(check_row(row))
        return float(dim.height) if dim is not None and dim.height is not None else None

    def set_row_height(self, row: int, height: float | None) -> None:
        check_row(row)
        if height is not None and not 0 < height <= 409.5:
            raise ValueError(f"row height must be in (0, 409.5], not {height!r}")
        if height is None:
            if row in self._ws.row_dimensions:
                self._ws.row_dimensions[row].height = None
        else:
            self._ws.row_dimensions[row].height = float(height)

    # ---- shapes ------------------------------------------------------
    @property
    def shapes(self) -> tuple[Shape, ...]:
        return () if self._drawing is None else self._drawing.shapes()

    def add_shape(
        self, anchor: ShapeAnchor | CellRange | str, geometry: str = "rect", *, text: str = "",
        fill: ShapeFill | None = None, line: ShapeLine | None = None, name: str | None = None,
    ) -> Shape:
        return self._add("sp", "Shape", anchor, geometry, text, fill, line, name)

    def add_text_box(
        self, anchor: ShapeAnchor | CellRange | str, text: str = "", *,
        fill: ShapeFill | None = None, line: ShapeLine | None = None, name: str | None = None,
    ) -> Shape:
        return self._add("textBox", "TextBox", anchor, "rect", text, fill, line, name)

    def add_connector(
        self, anchor: ShapeAnchor | CellRange | str, geometry: str = "line", *,
        flip_horizontal: bool = False, flip_vertical: bool = False,
        line: ShapeLine | None = None, name: str | None = None,
    ) -> Shape:
        shape = self._add("cxnSp", "Connector", anchor, geometry, "", None, line, name)
        for key, value in (("flipH", flip_horizontal), ("flipV", flip_vertical)):
            if value:
                shape._own_xfrm().set(key, "1")
        return shape

    def _add(self, kind: str, label: str, anchor: ShapeAnchor | CellRange | str, geometry: str, text: str,
             fill: ShapeFill | None, line: ShapeLine | None, name: str | None) -> Shape:
        if geometry not in PresetGeometry2D.prst.values or geometry is None:
            raise ValueError(f"unknown geometry: {geometry!r}")
        drawing = self._drawing
        if drawing is None:
            drawing = Drawing()
            drawing.sheet = self
        shape = drawing.add(kind, geometry, name, label)
        drawing.root.append(shape._anchor_el)
        try:
            shape.anchor = anchor
            if text:
                shape.text = text
            if fill is not None:
                shape.fill = fill
            if line is not None:
                shape.line = line
        except BaseException:
            drawing.root.remove(shape._anchor_el)
            raise
        self._drawing = drawing
        return shape

    def remove_shape(self, shape: Shape) -> None:
        drawing = self._drawing
        if drawing is None or shape._drawing is not drawing:
            raise ValueError(f"{shape!r} is not on this sheet")
        drawing.remove(shape)
        if shape.parent is None:
            obj = drawing.objects.pop(id(shape._anchor_el), None)
            if obj is None:
                return
            for items in (self._ws._charts, self._ws._images):
                items[:] = [o for o in items if o is not obj]

    def _make_anchor(self, value: ShapeAnchor | CellRange | str) -> ShapeAnchor:
        if isinstance(value, (TwoCellAnchor, OneCellAnchor, AbsoluteAnchor)):
            return value
        if isinstance(value, str):
            value = CellRange.parse(value)
        if not isinstance(value, CellRange):
            raise TypeError(f"not a shape anchor: {value!r}")
        row, col, row_off, col_off = value.max_row + 1, value.max_col + 1, 0.0, 0.0
        if row > MAX_ROW:
            row, row_off = MAX_ROW, self._top(MAX_ROW + 1) - self._top(MAX_ROW)
        if col > MAX_COLUMN:
            col, col_off = MAX_COLUMN, self._left(MAX_COLUMN + 1) - self._left(MAX_COLUMN)
        return TwoCellAnchor(AnchorPoint(value.min_row, value.min_col), AnchorPoint(row, col, row_off, col_off))

    def _point_at(self, x: float, y: float) -> AnchorPoint:
        x, y = max(0.0, x), max(0.0, y)
        col = bisect.bisect_right(range(1, MAX_COLUMN + 1), x, key=self._left) or 1
        row = bisect.bisect_right(range(1, MAX_ROW + 1), y, key=self._top) or 1
        return AnchorPoint(row, col, y - self._top(row), x - self._left(col))

    def _anchor_at(self, b: ShapeBounds, like: ShapeAnchor) -> ShapeAnchor:
        """An anchor of the same type as ``like`` covering a rectangle."""
        if isinstance(like, AbsoluteAnchor):
            return AbsoluteAnchor(b.left, b.top, b.width, b.height)
        start = self._point_at(b.left, b.top)
        if isinstance(like, OneCellAnchor):
            return OneCellAnchor(start, b.width, b.height)
        return TwoCellAnchor(start, self._point_at(b.left + b.width, b.top + b.height), like.placement)

    def _sync_anchor(self, el: ET.Element) -> None:
        """Move openpyxl's picture or chart along with its anchor element."""
        obj = None if self._drawing is None else self._drawing.objects.get(id(el))
        if obj is not None and self._drawing is not None:
            _xlsxio.move(obj, el)
            self._drawing.positions[id(el)] = self._openpyxl_anchor(obj)

    def _openpyxl_anchor(self, obj: Any) -> ShapeAnchor:
        """Where openpyxl has a picture or chart."""
        a = _check_anchor(obj)

        def pt(emu: int) -> float:
            return clamp_points(emu / EMU)

        def point(m: Any) -> AnchorPoint:
            return AnchorPoint(min(MAX_ROW, max(0, m.row) + 1), min(MAX_COLUMN, max(0, m.col) + 1),
                               pt(m.rowOff or 0), pt(m.colOff or 0))

        if hasattr(a, "pos"):
            return AbsoluteAnchor(pt(a.pos.x), pt(a.pos.y), pt(max(0, a.ext.cx)), pt(max(0, a.ext.cy)))
        if hasattr(a, "to"):
            return TwoCellAnchor(point(a._from), point(a.to), Placement(a.editAs or "twoCell"))
        return OneCellAnchor(point(a._from), pt(max(0, a.ext.cx)), pt(max(0, a.ext.cy)))

    def _lost_shapes(self, converting: bool) -> int:
        if converting:
            ours = 0 if self._drawing is None else self._drawing.unmodeled()
            return ours + len(self._ws._charts) + len(self._ws._images)
        lost = 0 if self._drawing is None else self._drawing.lost()
        # a control drawn with VML usually has a DrawingML counterpart as well
        return max(lost, self._vml_controls)

    def _theme_styles(self) -> ThemeStyles:
        wb: XlsxWorkbook = self._workbook  # type: ignore[assignment]
        return wb._theme_styles()

    def _left(self, column: int) -> float:
        """Left edge of a column in points (approximate, see ``bounds``)."""
        fmt = self._ws.sheet_format
        if fmt.defaultColWidth is not None:
            default = _column_points(float(fmt.defaultColWidth))
        else:
            chars = fmt.baseColWidth if fmt.baseColWidth is not None else 8
            default = math.ceil((chars * 7 + 5) / 8) * 8 * 0.75
        total = (column - 1) * default
        for dim in self._ws.column_dimensions.values():
            lo = dim.min if dim.min is not None else column_index(dim.index)
            # openpyxl reads a column without a width as 13 wide
            has_width = dim.width and not (dim.width == 13 and lo in self._widthless)
            hi = min(dim.max if dim.max is not None else lo, column - 1)
            if hi < lo:
                continue
            if dim.hidden:
                total -= default * (hi - lo + 1)
            elif has_width:
                total += (_column_points(float(dim.width)) - default) * (hi - lo + 1)
        return total

    def _top(self, row: int) -> float:
        """Top edge of a row in points."""
        fmt = self._ws.sheet_format
        default = float(fmt.defaultRowHeight) if fmt.defaultRowHeight is not None else 15.0
        unlisted = 0.0 if fmt.zeroHeight else default  # height of rows without a <row>
        total = (row - 1) * unlisted
        for r, dim in self._ws.row_dimensions.items():
            if r < row:
                if dim.hidden:
                    total -= unlisted
                else:
                    total += (default if dim.height is None else float(dim.height)) - unlisted
        return total

    def _position(self, p: AnchorPoint) -> tuple[float, float]:
        # Excel keeps a point within its cell even if the offset exceeds it.
        left, top = self._left(p.column), self._top(p.row)
        return (min(left + p.column_offset, self._left(p.column + 1)),
                min(top + p.row_offset, self._top(p.row + 1)))

    def _anchor_bounds(self, anchor: ShapeAnchor) -> ShapeBounds:
        if isinstance(anchor, AbsoluteAnchor):
            return ShapeBounds(anchor.left, anchor.top, anchor.width, anchor.height)
        left, top = self._position(anchor.start)
        if isinstance(anchor, OneCellAnchor):
            return ShapeBounds(left, top, anchor.width, anchor.height)
        right, bottom = self._position(anchor.end)
        return ShapeBounds(left, top, max(0.0, right - left), max(0.0, bottom - top))

    def _get_freeze_panes(self) -> str | None:
        return self._ws.freeze_panes

    def _set_freeze_panes(self, value: str | None) -> None:
        self._ws.freeze_panes = value


class XlsxWorkbook(Workbook):
    """A workbook backed by openpyxl, including xlsm files with VBA.

    Use :func:`unifyxl.new_workbook` or :func:`unifyxl.load_workbook` for normal
    construction. Untouched features survive a load/save round trip to the
    extent supported by openpyxl. Conversion uses only the shared model.
    The common cell API uses 1-based coordinates; sheet positions are 0-based.

    Args:
        owb: Existing openpyxl workbook to wrap; it is retained, not copied.
        path: Original source path, or ``None`` for a workbook without a path.
            Defaults to ``None``; saving does not update it.

    Attributes:
        format (str): The backend identifier ``"xlsx"``, also for xlsm input.
        path (str | None): Original source path, if provided.
    """
    format = "xlsx"

    def __init__(self, owb: openpyxl.Workbook, path: str | None = None) -> None:
        self._wb = owb
        self.path = path
        self._sheets: dict[int, XlsxWorksheet] = {}
        self._builtin_formats: dict[int, int] = {}  # see _xlsxio.name_locale_formats
        self._styles_cache: tuple[Any, ThemeStyles] | None = None
        self._theme = _parse_theme_colors(getattr(owb, "loaded_theme", None))
        self._palette = list(owb._colors) if getattr(owb, "_colors", None) else list(COLOR_INDEX)
        default_font = owb._fonts[0] if owb._fonts else OFont(name="Calibri", sz=11)
        self._default_font_name = default_font.name or "Calibri"
        self._default_font_size = float(default_font.sz or 11)

    @classmethod
    def new(cls, with_sheet: bool = True) -> XlsxWorkbook:
        owb = openpyxl.Workbook()
        if not with_sheet:
            owb.remove(owb.active)
        return cls(owb)

    @classmethod
    def load(cls, source: str | os.PathLike | IO[bytes], data_only: bool = False) -> XlsxWorkbook:
        # Read the bytes ourselves: openpyxl rejects paths whose extension is
        # not .xlsx/.xlsm even if the content is fine, and the merged-cell
        # style fix-up needs a second look at the archive.
        if isinstance(source, (str, os.PathLike)):
            with open(source, "rb") as f:
                data = f.read()
        else:
            data = source.read()
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            keep_vba = "xl/vbaProject.bin" in zf.namelist()
        parts = _sheet_parts(data)
        owb, drawings, builtin_formats = _xlsxio.load(data, data_only, keep_vba, parts)
        _restore_merged_styles(owb, data, parts)
        path = os.fspath(source) if isinstance(source, (str, os.PathLike)) else None
        wb = cls(owb, path)
        wb._builtin_formats = builtin_formats
        package = Package(data)
        for ows in owb.worksheets:
            # openpyxl keeps the VML of workbooks with macros
            if not keep_vba and ows.title in parts:
                wb._wrap(ows)._vml_controls = _xlsxio.vml_controls(package, parts[ows.title])
            drawing = drawings.get(ows.title)
            if drawing is not None:
                ws = wb._wrap(ows)
                ws._drawing, drawing.sheet = drawing, ws
                drawing.positions = {k: ws._openpyxl_anchor(o) for k, o in drawing.objects.items()}
                ws._widthless = _widthless_columns(package, parts[ows.title])
        return wb

    @property
    def openpyxl_workbook(self) -> openpyxl.Workbook:
        """openpyxl.Workbook: Wrapped workbook; read-only property.

        The property cannot be reassigned, but the returned workbook is mutable.
        Direct changes affect the same workbook used by unifyxl and expose
        openpyxl features outside the common API, bypassing unifyxl validation.
        """
        return self._wb

    def _wrap(self, ows) -> XlsxWorksheet:
        ws = self._sheets.get(id(ows))
        if ws is None or ws._ws is not ows:
            ws = self._sheets[id(ows)] = XlsxWorksheet(self, ows)
        return ws

    @property
    def worksheets(self) -> list[Worksheet]:
        return [self._wrap(ows) for ows in self._wb.worksheets]

    def _get_active(self) -> int:
        idx = self._wb._active_sheet_index
        return idx if 0 <= idx < len(self._wb.worksheets) else 0

    def _set_active(self, index: int) -> None:
        self._wb.active = index
        # openpyxl leaves the old sheet's tabSelected flag set, which makes
        # Excel open the file with several sheets grouped.
        for i, ows in enumerate(self._wb.worksheets):
            ows.sheet_view.tabSelected = i == index

    def _create_sheet(self, title: str, index: int | None) -> Worksheet:
        return self._wrap(self._wb.create_sheet(title, index))

    def _remove_sheet(self, ws: Worksheet) -> None:
        assert isinstance(ws, XlsxWorksheet)
        self._sheets.pop(id(ws._ws), None)
        self._wb.remove(ws._ws)

    def _get_theme(self) -> tuple[tuple[str, ...], bytes | str | None]:
        return tuple(self._theme), getattr(self._wb, "loaded_theme", None)

    def _set_theme(self, colors: tuple[str, ...], xml: bytes | str | None) -> None:
        if xml is not None and _has_part_references(xml):
            xml = None  # its images etc. would be missing; keep just the colors
        if xml is None and tuple(colors) != DEFAULT_THEME_COLORS:
            xml = _theme_xml_with_colors(colors)
        self._wb.loaded_theme = xml
        self._theme = _parse_theme_colors(xml)

    def _theme_styles(self) -> ThemeStyles:
        xml = getattr(self._wb, "loaded_theme", None)
        if not xml:
            from openpyxl.writer.theme import theme_xml as xml
        if self._styles_cache is None or self._styles_cache[0] is not xml:
            self._styles_cache = (xml, ThemeStyles.parse(self._theme, xml))
        return self._styles_cache[1]

    def _get_palette(self) -> list[tuple[int, int, int]]:
        out = []
        for i in range(8, 64):
            v = self._palette[i] if i < len(self._palette) else COLOR_INDEX[i]
            v = v[-6:]
            out.append((int(v[0:2], 16), int(v[2:4], 16), int(v[4:6], 16)))
        return out

    def _set_palette(self, palette: list[tuple[int, int, int]]) -> None:
        colors = list(COLOR_INDEX)
        for i, rgb in enumerate(palette):
            colors[8 + i] = "00{:02X}{:02X}{:02X}".format(*rgb)
        if colors != list(COLOR_INDEX):
            self._wb._colors = colors  # written as <indexedColors>
        self._palette = colors

    def _save(self, target) -> None:
        if not self._wb.worksheets:
            raise ValueError("a workbook must contain at least one worksheet")
        owb = self._wb
        if owb.read_only or owb.write_only:
            owb.save(target)
            return
        now = datetime.datetime.now(tz=datetime.timezone.utc)
        owb.properties.modified = now.replace(tzinfo=None)
        _xlsxio.Writer(self, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED, allowZip64=True)).save()

    # ---- color / style conversion ------------------------------------
    def _color_from(self, c) -> Color | None:
        if c is None:
            return None
        t = c.type
        # tint may modify any color, not just theme colors
        tint = max(-1.0, min(1.0, float(c.tint or 0.0)))
        if t == "rgb":
            v = c.rgb
            return _safe_color(v[-6:], tint) if isinstance(v, str) and len(v) in (6, 8) else None
        if t == "indexed":
            idx = c.indexed
            if idx is None or not 0 <= idx < min(64, len(self._palette)):
                return None  # 64/65: system foreground/background
            return _safe_color(self._palette[idx][-6:], tint)
        if t == "theme":
            if c.theme is None or not 0 <= c.theme < len(self._theme):
                return None
            return Color(apply_tint(self._theme[c.theme], tint), c.theme, tint)
        return None  # "auto"

    def _font_from(self, f) -> Font:
        u = f.u
        if u not in (None, "single", "double", "singleAccounting", "doubleAccounting"):
            u = "single"
        va = f.vertAlign if f.vertAlign in ("superscript", "subscript") else None
        return Font(
            name=f.name or self._default_font_name,
            size=float(f.sz) if f.sz is not None else self._default_font_size,
            bold=bool(f.b), italic=bool(f.i), underline=u, strike=bool(f.strike),
            color=self._color_from(f.color), vert_align=va,
        )

    def _font_to(self, f: Font) -> OFont:
        return OFont(
            name=f.name or self._default_font_name,
            sz=f.size if f.size is not None else self._default_font_size,
            b=f.bold, i=f.italic, u=f.underline, strike=f.strike,
            color=_ocolor(f.color), vertAlign=f.vert_align,
        )

    def _fill_from(self, fill) -> Fill:
        # cell.fill is a StyleProxy, so check the tag instead of isinstance().
        if getattr(fill, "tagname", None) != "patternFill" or fill.patternType is None:
            return Fill()  # no fill (gradient fills are not supported)
        return Fill(
            pattern=fill.patternType,
            fg_color=self._color_from(fill.fgColor),
            bg_color=self._color_from(fill.bgColor),
        )

    def _border_from(self, b) -> Border:
        def side(s) -> Side:
            if s is None:
                return Side()
            return Side(s.style, self._color_from(s.color))
        return Border(side(b.left), side(b.right), side(b.top), side(b.bottom))


def _widthless_columns(package: Package, part: str) -> set[int]:
    out: set[int] = set()
    for _, el in ET.iterparse(io.BytesIO(package.read(part)), events=("start",)):
        tag = el.tag.rpartition("}")[2]
        if tag == "sheetData":
            break
        if tag == "col" and el.get("width") is None and (el.get("min") or "").isdecimal():
            first = int(el.get("min") or 0)
            # openpyxl may split or merge runs; remember every column of it
            out.update(range(first, int(el.get("max") or first) + 1))
    return out


def _column_points(width: float) -> float:
    """Column width (characters of the 7-pixel default font) in points."""
    return math.floor((256 * width + math.floor(128 / 7)) / 256 * 7) * 0.75


def _safe_color(rgb: str, tint: float = 0.0) -> Color | None:
    """A plain RGB color with ``tint`` already applied (the common model
    has tints only for theme colors)."""
    try:
        return Color(apply_tint(Color(rgb).rgb, tint))
    except ValueError:
        return None  # not a hex value: treat as automatic


def _ocolor(color: Color | None, auto_index: int | None = None) -> OColor | None:
    if color is None:
        return OColor(indexed=auto_index) if auto_index is not None else None
    if color.theme is not None:
        return OColor(theme=color.theme, tint=color.tint)
    return OColor(rgb="FF" + color.rgb)


def _fill_to(fill: Fill) -> OPatternFill:
    if fill.pattern is None:
        return OPatternFill()
    return OPatternFill(
        patternType=fill.pattern,
        fgColor=_ocolor(fill.fg_color, 64),
        bgColor=_ocolor(fill.bg_color, 64),
    )


def _border_to(b: Border) -> OBorder:
    def side(s: Side) -> OSide:
        return OSide(style=s.style, color=_ocolor(s.color))
    return OBorder(left=side(b.left), right=side(b.right), top=side(b.top), bottom=side(b.bottom))


def _alignment_from(a) -> Alignment:
    return Alignment(
        horizontal=a.horizontal or "general",
        vertical=a.vertical or "bottom",
        wrap_text=bool(a.wrap_text),
        shrink_to_fit=bool(a.shrink_to_fit),
        indent=int(a.indent or 0),
        text_rotation=int(a.textRotation or 0),
    )


def _alignment_to(a: Alignment) -> OAlignment:
    return OAlignment(
        horizontal=None if a.horizontal == "general" else a.horizontal,
        vertical=None if a.vertical == "bottom" else a.vertical,
        wrap_text=a.wrap_text or None,
        shrink_to_fit=a.shrink_to_fit or None,
        indent=a.indent,
        text_rotation=a.text_rotation,
    )
