"""xls backend: xlrd for reading, an in-memory model, xlwt for writing.

xlrd can only read and xlwt can only write, so an xls workbook is loaded
completely into memory and written out from scratch on save.  Anything that
the model does not cover (charts, images, comments, data validation, ...)
is therefore *not* preserved.
"""

from __future__ import annotations

import datetime as _dt
import os
import re
import warnings
from collections import Counter
from typing import IO

import xlrd
import xlwt
from openpyxl.styles.numbers import is_date_format, is_timedelta_format
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, from_excel, to_excel
from xlrd.formatting import excel_default_palette_b8

from ._base import ERROR_CODES, CellValue, Workbook, Worksheet
from ._numfmt import LOCALE_DATE_FORMATS
from .exceptions import FormatLimitError
from .styles import (
    DEFAULT_THEME_COLORS,
    Alignment,
    Border,
    BorderStyle,
    CellStyle,
    Color,
    Fill,
    FillPattern,
    Font,
    HorizontalAlignment,
    Side,
    UnderlineStyle,
    VertAlign,
    VerticalAlignment,
)
from .utils import CellRange, check_row, column_index, coordinate, parse_coordinate

MAX_ROWS = 65536
MAX_COLS = 256
# BIFF codes of the style enums (MS-XLS FONT and XF records).
_UNDERLINE_CODES: dict[UnderlineStyle | None, int] = {
    None: 0x00,
    UnderlineStyle.SINGLE: 0x01,
    UnderlineStyle.DOUBLE: 0x02,
    UnderlineStyle.SINGLE_ACCOUNTING: 0x21,
    UnderlineStyle.DOUBLE_ACCOUNTING: 0x22,
}
_VERT_ALIGN_CODES: dict[VertAlign | None, int] = {
    None: 0,
    VertAlign.SUPERSCRIPT: 1,
    VertAlign.SUBSCRIPT: 2,
}
_FILL_PATTERN_CODES: dict[FillPattern | None, int] = {
    None: 0,
    FillPattern.SOLID: 1,
    FillPattern.MEDIUM_GRAY: 2,
    FillPattern.DARK_GRAY: 3,
    FillPattern.LIGHT_GRAY: 4,
    FillPattern.DARK_HORIZONTAL: 5,
    FillPattern.DARK_VERTICAL: 6,
    FillPattern.DARK_DOWN: 7,
    FillPattern.DARK_UP: 8,
    FillPattern.DARK_GRID: 9,
    FillPattern.DARK_TRELLIS: 10,
    FillPattern.LIGHT_HORIZONTAL: 11,
    FillPattern.LIGHT_VERTICAL: 12,
    FillPattern.LIGHT_DOWN: 13,
    FillPattern.LIGHT_UP: 14,
    FillPattern.LIGHT_GRID: 15,
    FillPattern.LIGHT_TRELLIS: 16,
    FillPattern.GRAY125: 17,
    FillPattern.GRAY0625: 18,
}
_BORDER_STYLE_CODES: dict[BorderStyle | None, int] = {
    None: 0,
    BorderStyle.THIN: 1,
    BorderStyle.MEDIUM: 2,
    BorderStyle.DASHED: 3,
    BorderStyle.DOTTED: 4,
    BorderStyle.THICK: 5,
    BorderStyle.DOUBLE: 6,
    BorderStyle.HAIR: 7,
    BorderStyle.MEDIUM_DASHED: 8,
    BorderStyle.DASH_DOT: 9,
    BorderStyle.MEDIUM_DASH_DOT: 10,
    BorderStyle.DASH_DOT_DOT: 11,
    BorderStyle.MEDIUM_DASH_DOT_DOT: 12,
    BorderStyle.SLANT_DASH_DOT: 13,
}
_HORIZONTAL_CODES: dict[HorizontalAlignment, int] = {
    HorizontalAlignment.GENERAL: 0,
    HorizontalAlignment.LEFT: 1,
    HorizontalAlignment.CENTER: 2,
    HorizontalAlignment.RIGHT: 3,
    HorizontalAlignment.FILL: 4,
    HorizontalAlignment.JUSTIFY: 5,
    HorizontalAlignment.CENTER_CONTINUOUS: 6,
    HorizontalAlignment.DISTRIBUTED: 7,
}
_VERTICAL_CODES: dict[VerticalAlignment, int] = {
    VerticalAlignment.TOP: 0,
    VerticalAlignment.CENTER: 1,
    VerticalAlignment.BOTTOM: 2,
    VerticalAlignment.JUSTIFY: 3,
    VerticalAlignment.DISTRIBUTED: 4,
}
_UNDERLINE_FROM_CODE = {v: k for k, v in _UNDERLINE_CODES.items()}
_VERT_ALIGN_FROM_CODE = {v: k for k, v in _VERT_ALIGN_CODES.items()}
_FILL_PATTERN_FROM_CODE = {v: k for k, v in _FILL_PATTERN_CODES.items()}
_BORDER_STYLE_FROM_CODE = {v: k for k, v in _BORDER_STYLE_CODES.items()}
_HORIZONTAL_FROM_CODE = {v: k for k, v in _HORIZONTAL_CODES.items()}
_VERTICAL_FROM_CODE = {v: k for k, v in _VERTICAL_CODES.items()}
# Formats openpyxl applies when a date/time is assigned to a non-date cell.
_TIME_FORMATS = {
    _dt.datetime: "yyyy-mm-dd h:mm:ss",
    _dt.date: "yyyy-mm-dd",
    _dt.time: "h:mm:ss",
    _dt.timedelta: "[hh]:mm:ss",
}
#: Excel's limit of distinct cell formats in an xls file.
MAX_CELL_FORMATS = 4000
_NUMFMT_COLOR_RE = re.compile(r"\[colou?r\s*(\d+)\]", re.IGNORECASE)


# xlwt's own table of names is wrong for #VALUE! and #N/A.
_ERROR_TO_CODE = {text: code for code, text in xlrd.error_text_from_code.items()}


class _Formula(str):
    """Internal marker: a formula ("=...") as opposed to literal text."""


class _Error(str):
    """Internal marker: an error value such as "#DIV/0!"."""


def _rgb_hex(rgb: tuple[int, int, int] | None) -> str | None:
    return None if rgb is None else "{:02X}{:02X}{:02X}".format(*rgb)


def _check_bounds(row: int, col: int) -> None:
    if row > MAX_ROWS or col > MAX_COLS:
        raise FormatLimitError(
            f"cell {coordinate(row, col)} is outside the xls limit "
            f"({MAX_ROWS} rows x {MAX_COLS} columns)"
        )


class XlsWorksheet(Worksheet):
    """An in-memory xls worksheet with 1-based cell coordinates.

    Writes, merges, dimensions, and freeze panes enforce xls bounds of 65,536
    rows and 256 columns. Reads within the broader xlsx bounds may return empty
    values beyond those limits. Formatting uses the shared immutable model.

    Args:
        workbook: Owning ``XlsWorkbook``.
        title: Worksheet name. Normal public creation through
            ``Workbook.create_sheet`` validates the title before construction.
    """
    def __init__(self, workbook: XlsWorkbook, title: str) -> None:
        super().__init__(workbook)
        self._title = title
        # (row, col) -> (value, style); style None == workbook default style
        self._cells: dict[tuple[int, int], tuple[CellValue, CellStyle | None]] = {}
        self._merged: list[CellRange] = []
        self._col_widths: dict[int, float] = {}
        self._row_heights: dict[int, float] = {}
        self._freeze: str | None = None

    def _get_title(self) -> str:
        return self._title

    def _set_title(self, value: str) -> None:
        self._title = value

    @property
    def _default_style(self) -> CellStyle:
        return self._workbook._default_style  # type: ignore[attr-defined]

    def _store(self, row: int, col: int, value: CellValue, style: CellStyle | None) -> None:
        if style == self._default_style:
            style = None
        if value is None and style is None:
            self._cells.pop((row, col), None)
        else:
            self._cells[(row, col)] = (value, style)

    # ---- values ------------------------------------------------------
    def _raw_value(self, row: int, col: int) -> CellValue:
        entry = self._cells.get((row, col))
        return None if entry is None else entry[0]

    def _get_value(self, row: int, col: int) -> CellValue:
        v = self._raw_value(row, col)
        return str(v) if isinstance(v, (_Formula, _Error)) else v

    def _is_formula(self, row: int, col: int) -> bool:
        return isinstance(self._raw_value(row, col), _Formula)

    def _is_error(self, row: int, col: int) -> bool:
        return isinstance(self._raw_value(row, col), _Error)

    def _set_value(self, row: int, col: int, value: CellValue, as_text: bool = False) -> None:
        _check_bounds(row, col)
        if isinstance(value, str):
            value = str(value)
            if not as_text:
                if value.startswith("=") and len(value) > 1:
                    value = _Formula(value)
                elif value in ERROR_CODES:
                    value = _Error(value)
        _, style = self._cells.get((row, col), (None, None))
        if isinstance(value, (_dt.date, _dt.time, _dt.timedelta)):
            # Same behaviour as openpyxl: give dates a date format.
            cur = (style or self._default_style).number_format
            if not is_date_format(cur):
                base = style or self._default_style
                kind = next(t for t in _TIME_FORMATS if isinstance(value, t))
                style = base.replace(number_format=_TIME_FORMATS[kind])
        self._store(row, col, value, style)

    def _stored_cells(self) -> list[tuple[int, int]]:
        return sorted(self._cells)

    # ---- styles ------------------------------------------------------
    def _get_style(self, row: int, col: int) -> CellStyle:
        entry = self._cells.get((row, col))
        style = entry[1] if entry is not None else None
        return style if style is not None else self._default_style

    def _set_style(self, row: int, col: int, style: CellStyle) -> None:
        _check_bounds(row, col)
        d = self._default_style.font
        if style.font.name is None or style.font.size is None:
            style = style.replace(font=style.font.replace(
                name=style.font.name or d.name, size=style.font.size or d.size))
        self._store(row, col, self._raw_value(row, col), style)

    # ---- merges ------------------------------------------------------
    @property
    def merged_ranges(self) -> list[CellRange]:
        return sorted(self._merged)

    def _merge(self, rng: CellRange) -> None:
        _check_bounds(rng.max_row, rng.max_col)
        # Mirror openpyxl exactly: (1) the anchor takes the right/bottom
        # border of the bottom-right cell where it has none of its own,
        # (2) non-anchor cells are reset, (3) the edge cells take over the
        # matching border sides of the anchor.
        anchor_style = self._get_style(*rng.start)
        anchor = anchor_style.border
        end = self._cells.get((rng.max_row, rng.max_col))
        if end is not None:
            end_border = (end[1] or self._default_style).border
            changes = {
                n: getattr(end_border, n) for n in ("right", "bottom")
                if getattr(anchor, n).style is None
            }
            if changes:
                anchor = anchor.replace(**changes)
                self._store(*rng.start, self._raw_value(*rng.start),
                            anchor_style.replace(border=anchor))
        for r, c in rng.cells():
            if (r, c) != rng.start:
                self._cells.pop((r, c), None)
        for name in ("top", "left", "right", "bottom"):
            side = getattr(anchor, name)
            if side.style is None:
                continue
            for r, c in rng.cells():
                if (r, c) == rng.start:
                    continue
                on_edge = {
                    "top": r == rng.min_row, "bottom": r == rng.max_row,
                    "left": c == rng.min_col, "right": c == rng.max_col,
                }[name]
                if on_edge:
                    st = self._get_style(r, c)
                    self._store(r, c, None, st.replace(border=st.border.replace(**{name: side})))
        self._merged.append(rng)

    def _unmerge(self, rng: CellRange) -> None:
        self._merged.remove(rng)
        for r, c in rng.cells():
            if (r, c) != rng.start:
                self._cells.pop((r, c), None)

    # ---- dimensions --------------------------------------------------
    def get_column_width(self, col: int | str) -> float | None:
        return self._col_widths.get(column_index(col))

    def _custom_column_widths(self) -> dict[int, float]:
        return dict(self._col_widths)

    def _custom_row_heights(self) -> dict[int, float]:
        return dict(self._row_heights)

    def set_column_width(self, col: int | str, width: float | None) -> None:
        col = column_index(col)
        if col > MAX_COLS:
            raise FormatLimitError(f"xls has at most {MAX_COLS} columns")
        if width is None:
            self._col_widths.pop(col, None)
        elif not 0 < width <= 255:
            raise ValueError(f"column width must be in (0, 255], not {width!r}")
        else:
            self._col_widths[col] = float(width)

    def get_row_height(self, row: int) -> float | None:
        return self._row_heights.get(check_row(row))

    def set_row_height(self, row: int, height: float | None) -> None:
        if check_row(row) > MAX_ROWS:
            raise FormatLimitError(f"xls has at most {MAX_ROWS} rows")
        if height is None:
            self._row_heights.pop(row, None)
        elif not 0 < height <= 409.5:
            raise ValueError(f"row height must be in (0, 409.5], not {height!r}")
        else:
            self._row_heights[row] = float(height)

    def _get_freeze_panes(self) -> str | None:
        return self._freeze

    def _set_freeze_panes(self, value: str | None) -> None:
        if value is not None:
            _check_bounds(*parse_coordinate(value))
        self._freeze = value


class XlsWorkbook(Workbook):
    """An xls workbook read by xlrd and written from memory by xlwt.

    Loading retains cached formula results, not formula expressions. Saving
    rebuilds the file from the common model, losing unsupported features such
    as charts, images, comments, and data validation. Newly assigned formulas
    are parsed by xlwt when saved; their results are not calculated.

    Xls supports 65,536 rows, 256 columns, 4,000 distinct output cell formats,
    and 56 palette colors. Palette overflow warns and uses nearest colors.
    Themes can be retained in memory for conversion, but xls stores only RGB
    palette values. Sheet positions are 0-based and cell coordinates 1-based.

    Args:
        default_style: Style used for cells without explicit formatting.
            ``None`` defaults to an otherwise unformatted style with Arial
            10-point text.

    Attributes:
        format (str): The backend identifier ``"xls"``.
        path (str | None): Source path when loaded from a path, otherwise
            ``None``. Saving does not update it.
    """
    format = "xls"

    def __init__(self, default_style: CellStyle | None = None) -> None:
        self._sheets: list[XlsWorksheet] = []
        self._active = 0
        self._default_style = default_style or CellStyle(font=Font(name="Arial", size=10))
        # palette entries 8..63; kept from a loaded file so that colors
        # referenced by index (e.g. "[Color10]" in number formats) survive.
        self._palette: list[tuple[int, int, int]] = list(excel_default_palette_b8)
        # xls has no themes; this is only carried for conversion back to xlsx
        self._theme: tuple[tuple[str, ...], bytes | str | None] = (DEFAULT_THEME_COLORS, None)
        self.path = None

    @classmethod
    def new(cls, with_sheet: bool = True) -> XlsWorkbook:
        wb = cls()
        if with_sheet:
            wb.create_sheet("Sheet")
        return wb

    # ---- sheets ------------------------------------------------------
    @property
    def worksheets(self) -> list[Worksheet]:
        return list(self._sheets)

    def _get_active(self) -> int:
        return self._active if self._active < len(self._sheets) else 0

    def _set_active(self, index: int) -> None:
        self._active = index

    def _create_sheet(self, title: str, index: int | None) -> Worksheet:
        ws = XlsWorksheet(self, title)
        if index is None:
            self._sheets.append(ws)
        else:
            self._sheets.insert(index, ws)
        return ws

    def _remove_sheet(self, ws: Worksheet) -> None:
        self._sheets.remove(ws)  # type: ignore[arg-type]

    def _get_theme(self) -> tuple[tuple[str, ...], bytes | str | None]:
        return self._theme

    def _set_theme(self, colors: tuple[str, ...], xml: bytes | str | None) -> None:
        self._theme = (tuple(colors), xml)

    def _get_palette(self) -> list[tuple[int, int, int]]:
        return list(self._palette)

    def _set_palette(self, palette: list[tuple[int, int, int]]) -> None:
        self._palette = list(palette)

    # ---- loading -----------------------------------------------------
    @classmethod
    def load(cls, source: str | os.PathLike | IO[bytes]) -> XlsWorkbook:
        if isinstance(source, (str, os.PathLike)):
            book = xlrd.open_workbook(os.fspath(source), formatting_info=True)
            path: str | None = os.fspath(source)
        else:
            book = xlrd.open_workbook(file_contents=source.read(), formatting_info=True)
            path = None
        reader = _XlrdReader(book)
        wb = cls(reader.default_style)
        wb.path = path
        for i in range(56):
            rgb = book.colour_map.get(8 + i)
            if rgb is not None:
                wb._palette[i] = tuple(rgb)  # type: ignore[assignment]
        for sh in book.sheets():
            reader.read_sheet(sh, wb._create_sheet(sh.name, None))  # type: ignore[arg-type]
        # xlrd does not expose WINDOW1.itabCur; the active sheet is the one
        # flagged "paged" (Excel) or, failing that, the first selected one.
        sheets = book.sheets()
        for flag in ("sheet_visible", "sheet_selected"):
            hits = [i for i, sh in enumerate(sheets) if getattr(sh, flag, 0)]
            if hits:
                wb._active = hits[0]
                break
        return wb

    # ---- saving ------------------------------------------------------
    def _save(self, target) -> None:
        if not self._sheets:
            raise ValueError("a workbook must contain at least one worksheet")
        _XlwtWriter(self).write(target)


class _XlrdReader:
    def __init__(self, book: xlrd.Book) -> None:
        self.book = book
        self._cache: dict[int, CellStyle] = {}
        f0 = book.font_list[0] if book.font_list else None
        self.default_style = CellStyle(
            font=self._font(f0) if f0 is not None else Font(name="Arial", size=10)
        )

    def color(self, index: int) -> Color | None:
        rgb = _rgb_hex(self.book.colour_map.get(index))
        return None if rgb is None else Color(rgb)

    def _font(self, f) -> Font:
        return Font(
            name=f.name,
            size=f.height / 20,
            bold=f.weight >= 700 or bool(f.bold),
            italic=bool(f.italic),
            underline=_UNDERLINE_FROM_CODE.get(
                f.underline_type, UnderlineStyle.SINGLE if f.underline_type else None),
            strike=bool(f.struck_out),
            color=self.color(f.colour_index),
            vert_align=_VERT_ALIGN_FROM_CODE.get(f.escapement),
        )

    def style(self, xf_index: int) -> CellStyle:
        st = self._cache.get(xf_index)
        if st is not None:
            return st
        xf = self.book.xf_list[xf_index]
        bk, br, al = xf.background, xf.border, xf.alignment
        pattern = _FILL_PATTERN_FROM_CODE.get(bk.fill_pattern, FillPattern.SOLID)
        fill = Fill() if pattern is None else Fill(
            pattern, self.color(bk.pattern_colour_index), self.color(bk.background_colour_index))

        def side(name: str) -> Side:
            code = getattr(br, f"{name}_line_style")
            s = _BORDER_STYLE_FROM_CODE.get(code, BorderStyle.THIN)
            return Side(s, self.color(getattr(br, f"{name}_colour_index")) if s else None)

        fmt = self.book.format_map.get(xf.format_key)
        st = CellStyle(
            font=self._font(self.book.font_list[xf.font_index]),
            fill=fill,
            border=Border(side("left"), side("right"), side("top"), side("bottom")),
            alignment=Alignment(
                horizontal=_HORIZONTAL_FROM_CODE.get(al.hor_align, HorizontalAlignment.GENERAL),
                vertical=_VERTICAL_FROM_CODE.get(al.vert_align, VerticalAlignment.BOTTOM),
                wrap_text=bool(al.text_wrapped),
                shrink_to_fit=bool(al.shrink_to_fit),
                indent=al.indent_level,
                text_rotation=al.rotation if (al.rotation <= 180 or al.rotation == 255) else 0,
            ),
            number_format=((fmt.format_str if fmt else None)
                           or LOCALE_DATE_FORMATS.get(xf.format_key, "General")),
        )
        self._cache[xf_index] = st
        return st

    def value(self, cell, number_format: str) -> CellValue:
        t, v = cell.ctype, cell.value
        if t in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
            return None
        if t == xlrd.XL_CELL_TEXT:
            return v
        if t == xlrd.XL_CELL_NUMBER and not is_date_format(number_format):
            return int(v) if float(v).is_integer() and abs(v) < 2**53 else v
        if t == xlrd.XL_CELL_BOOLEAN:
            return bool(v)
        if t == xlrd.XL_CELL_ERROR:
            return _Error(xlrd.error_text_from_code.get(v, "#N/A"))
        if t in (xlrd.XL_CELL_DATE, xlrd.XL_CELL_NUMBER):
            # xlrd and openpyxl disagree on some date formats (e.g. "[h]");
            # follow openpyxl so that both formats return the same types.
            epoch = MAC_EPOCH if self.book.datemode else WINDOWS_EPOCH
            try:
                return from_excel(v, epoch, timedelta=is_timedelta_format(number_format))
            except (ValueError, OverflowError):
                return v
        return v

    def read_sheet(self, sh, ws: XlsWorksheet) -> None:
        default = self.default_style
        for r in range(sh.nrows):
            for c in range(sh.row_len(r)):
                cell = sh.cell(r, c)
                if cell.ctype == xlrd.XL_CELL_EMPTY:
                    continue
                style = self.style(cell.xf_index)
                value = self.value(cell, style.number_format)
                if value is None and style == default:
                    continue
                ws._cells[(r + 1, c + 1)] = (value, None if style == default else style)
        for rlo, rhi, clo, chi in sh.merged_cells:
            if rhi > rlo and chi > clo:
                ws._merged.append(CellRange(rlo + 1, clo + 1, rhi, chi))
        for c, info in sh.colinfo_map.items():
            if info.width:
                ws._col_widths[c + 1] = info.width / 256
        default_h = getattr(sh, "default_row_height", None)
        for r, info in sh.rowinfo_map.items():
            if info.height_mismatch or (default_h is not None and info.height != default_h):
                ws._row_heights[r + 1] = info.height / 20
        if sh.panes_are_frozen and (sh.horz_split_pos or sh.vert_split_pos):
            ws._freeze = coordinate((sh.horz_split_pos or 0) + 1, (sh.vert_split_pos or 0) + 1)


class _Palette:
    """Maps "RRGGBB" colors to xls palette indexes (8-63).

    Colors already present in the base palette keep their index; other
    colors are written into palette slots that are neither used by a style
    nor referenced by a number format ("[Color10]").  When that is not
    enough, the remaining colors are mapped to the nearest palette color.
    """

    def __init__(
        self,
        colors: dict[str, int],
        base: list[tuple[int, int, int]],
        pinned_slots: set[int] = frozenset(),  # type: ignore[assignment]
    ) -> None:
        self.rgb: list[tuple[int, int, int]] = list(base)
        self.index: dict[str, int] = {}
        for i, rgb in enumerate(self.rgb):
            h = _rgb_hex(rgb)
            if h in colors and h not in self.index:
                self.index[h] = 8 + i  # type: ignore[index]
        reserved = set(self.index.values()) | {8 + i for i in pinned_slots}
        free = [i for i in range(56) if 8 + i not in reserved]
        # most used colors get the free slots first
        rest = sorted(colors.keys() - self.index.keys(), key=lambda c: (-colors[c], c))
        for color, slot in zip(rest, free):
            self.rgb[slot] = (int(color[0:2], 16), int(color[2:4], 16), int(color[4:6], 16))
            self.index[color] = 8 + slot
        overflow = rest[len(free):]
        if overflow:
            warnings.warn(
                f"xls supports at most 56 custom colors; {len(overflow)} color(s) "
                f"were replaced by the nearest palette color",
                stacklevel=4,
            )
            for color in overflow:
                self.index[color] = self._nearest(color)

    def _nearest(self, color: str) -> int:
        r, g, b = (int(color[i:i + 2], 16) for i in (0, 2, 4))
        best = min(range(56), key=lambda i: (self.rgb[i][0] - r) ** 2
                   + (self.rgb[i][1] - g) ** 2 + (self.rgb[i][2] - b) ** 2)
        return 8 + best

    def get(self, color: Color | None, auto: int) -> int:
        return auto if color is None else self.index[color.rgb]


def _style_colors(st: CellStyle) -> set[str]:
    """The RGB values ("RRGGBB") a style uses."""
    b = st.border
    cs = (st.font.color, st.fill.fg_color, st.fill.bg_color,
          b.left.color, b.right.color, b.top.color, b.bottom.color)
    return {c.rgb for c in cs if c is not None}


def _parse_formula(text: str, positions: dict[str, int]) -> xlwt.Formula:
    """Parse a formula and resolve its sheet names.

    xlwt would take a name that consists of digits for a sheet position.
    """
    formula = xlwt.Formula(text)
    refs, _ = formula.get_references()
    for i, (first, last, offset) in enumerate(refs):
        for name in (first, last):
            if name.lower() not in positions:
                raise ValueError(f"unknown sheet {name!r}")
        a, b = positions[first.lower()], positions[last.lower()]
        if b < a:
            raise ValueError(f"sheets {first!r} and {last!r} are out of order")
        refs[i] = (str(a), str(b), offset)
    return formula


class _XlwtWriter:
    def __init__(self, wb: XlsWorkbook) -> None:
        self.wb = wb
        usage: Counter[CellStyle] = Counter(
            st for ws in wb._sheets for _, st in ws._cells.values() if st is not None
        )
        styles = set(usage) | {wb._default_style}
        colors: Counter[str] = Counter()
        pinned: set[int] = set()
        for st in styles:
            for color in _style_colors(st):
                colors[color] = colors.get(color, 0) + usage.get(st, 0)
            for m in _NUMFMT_COLOR_RE.finditer(st.number_format):
                n = int(m.group(1))
                if 1 <= n <= 56:
                    pinned.add(n - 1)
        self.palette = _Palette(colors, wb._palette, pinned)
        # Count what is actually written: no theme references, colors as
        # mapped to the palette, indent clipped -- styles that differ only
        # in those become the same XF record.
        self._xf_cache: dict[CellStyle, xlwt.XFStyle] = {}
        written = {self._written(st) for st in styles}
        if len(written) > MAX_CELL_FORMATS:
            raise FormatLimitError(
                f"{len(written)} distinct cell formats; xls allows at most {MAX_CELL_FORMATS}"
            )

    def _written(self, st: CellStyle) -> CellStyle:
        """``st`` as it will look in the file."""
        p = self.palette

        def col(c: Color | None) -> Color | None:
            if c is None:
                return None
            return Color(_rgb_hex(p.rgb[p.index[c.rgb] - 8]) or c.rgb)

        def side(sd: Side) -> Side:
            return sd.replace(color=col(sd.color))

        b, d = st.border, self.wb._default_style.font
        # same name/size resolution and 1/20 pt rounding as xf()
        size = round((st.font.size or d.size or 10) * 20) / 20
        return st.replace(
            font=st.font.replace(color=col(st.font.color), name=st.font.name or d.name, size=size),
            fill=st.fill.replace(fg_color=col(st.fill.fg_color), bg_color=col(st.fill.bg_color)),
            border=Border(side(b.left), side(b.right), side(b.top), side(b.bottom)),
            alignment=st.alignment.replace(indent=min(st.alignment.indent, 15)),
        )

    def xf(self, st: CellStyle) -> xlwt.XFStyle:
        key = self._written(st)
        x = self._xf_cache.get(key)
        if x is not None:
            return x
        p, d = self.palette, self.wb._default_style.font
        x = xlwt.XFStyle()
        f = xlwt.Font()
        f.name = st.font.name or d.name
        f.height = round((st.font.size or d.size or 10) * 20)
        f.bold = st.font.bold
        f.italic = st.font.italic
        f.underline = _UNDERLINE_CODES[st.font.underline]
        f.struck_out = st.font.strike
        f.colour_index = p.get(st.font.color, 0x7FFF)
        f.escapement = _VERT_ALIGN_CODES[st.font.vert_align]
        x.font = f

        pat = xlwt.Pattern()
        pat.pattern = _FILL_PATTERN_CODES[st.fill.pattern]
        pat.pattern_fore_colour = p.get(st.fill.fg_color, 0x40)
        pat.pattern_back_colour = p.get(st.fill.bg_color, 0x41)
        x.pattern = pat

        bd = xlwt.Borders()
        for name in ("left", "right", "top", "bottom"):
            s: Side = getattr(st.border, name)
            setattr(bd, name, _BORDER_STYLE_CODES[s.style])
            setattr(bd, f"{name}_colour", p.get(s.color, 0x40))
        x.borders = bd

        al = xlwt.Alignment()
        a = st.alignment
        al.horz = _HORIZONTAL_CODES[a.horizontal]
        al.vert = _VERTICAL_CODES[a.vertical]
        al.wrap = int(a.wrap_text)
        al.shri = int(a.shrink_to_fit)
        al.inde = min(a.indent, 15)
        al.rota = a.text_rotation
        x.alignment = al

        x.num_format_str = st.number_format
        self._xf_cache[key] = x
        return x

    def write(self, target) -> None:
        book = xlwt.Workbook(encoding="utf-8", style_compression=2)
        for i, rgb in enumerate(self.palette.rgb):
            if rgb != excel_default_palette_b8[i]:
                book.set_colour_RGB(8 + i, *rgb)
        default_xf = self.xf(self.wb._default_style)
        # all sheets first: formulas may refer to later ones
        sheets = [(ws, book.add_sheet(ws.title, cell_overwrite_ok=True)) for ws in self.wb._sheets]
        positions = {ws.title.lower(): i for i, ws in enumerate(self.wb._sheets)}
        for ws, xs in sheets:
            for (r, c), (value, st) in sorted(ws._cells.items()):
                x = default_xf if st is None else self.xf(st)
                if isinstance(value, _Error):
                    xs.row(r - 1).set_cell_error(c - 1, _ERROR_TO_CODE[str(value)], x)
                    continue
                if isinstance(value, _Formula):
                    try:
                        value = _parse_formula(value[1:], positions)
                    except MemoryError:
                        raise
                    except Exception as e:  # xlwt raises its own parser errors
                        raise ValueError(
                            f"{ws.title}!{coordinate(r, c)}: xlwt cannot parse formula "
                            f"{value!r}: {e}"
                        ) from e
                elif isinstance(value, (_dt.date, _dt.time, _dt.timedelta)):
                    # xlwt drops microseconds and cannot write timedelta.
                    value = to_excel(value, WINDOWS_EPOCH)
                xs.write(r - 1, c - 1, value, x)
            for rng in ws._merged:
                xs._Worksheet__merged_ranges.append(
                    (rng.min_row - 1, rng.max_row - 1, rng.min_col - 1, rng.max_col - 1))
            for c, w in ws._col_widths.items():
                xs.col(c - 1).width = min(round(w * 256), 65535)
            for r, h in ws._row_heights.items():
                row = xs.row(r - 1)
                row.height = round(h * 20)
                row.height_mismatch = True
            if ws._freeze:
                fr, fc = parse_coordinate(ws._freeze)
                xs.panes_frozen = True
                xs.remove_splits = True
                xs.horz_split_pos = fr - 1
                xs.vert_split_pos = fc - 1
                xs.horz_split_first_visible = fr - 1
                xs.vert_split_first_visible = fc - 1
        active = self.wb._get_active()
        book.active_sheet = active
        for i in range(len(self.wb._sheets)):
            book.get_sheet(i).selected = i == active
        book.save(target)
