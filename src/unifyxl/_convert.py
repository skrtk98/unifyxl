"""Cross-format conversion (xlsx <-> xls) through the common API."""

from __future__ import annotations

from ._base import Workbook
from ._xls import MAX_COLS, MAX_ROWS
from .utils import MAX_COLUMN, MAX_ROW


def convert_workbook(src: Workbook, fmt: str) -> Workbook:
    from . import new_workbook

    dst = new_workbook(fmt, _empty=True)
    max_row, max_col = (MAX_ROWS, MAX_COLS) if fmt == "xls" else (MAX_ROW, MAX_COLUMN)
    # number formats such as "[Color10]0" refer to palette entries
    dst._set_palette(src._get_palette())
    # theme colors (xlsx "theme=" references) must keep pointing at the same colors
    dst._set_theme(*src._get_theme())
    for sws in src.worksheets:
        dws = dst.create_sheet(sws.title)
        for r, c in sws._stored_cells():
            style = sws._get_style(r, c)
            value = sws._get_value(r, c)
            if value is not None:
                # Keep the cell type: text that merely looks like a formula
                # or an error code must stay text.
                as_text = (
                    isinstance(value, str)
                    and not sws._is_formula(r, c)
                    and not sws._is_error(r, c)
                )
                dws._set_value(r, c, value, as_text=as_text)
            # Style last: assigning a date may have changed the number format.
            dws._set_style(r, c, style)
        for rng in sws.merged_ranges:
            styles = {(r, c): sws._get_style(r, c) for r, c in rng.cells()}
            dws._merge(rng)
            # _merge resets/changes cells of the range; restore source styles.
            for (r, c), st in styles.items():
                if dws._get_style(r, c) != st:
                    dws._set_style(r, c, st)
        # Width definitions often extend to the last column of xlsx; what lies
        # beyond the limits of the target has no cells (they were stored above).
        for col, w in sws._custom_column_widths().items():
            if col <= max_col:
                dws.set_column_width(col, w)
        for row, h in sws._custom_row_heights().items():
            if row <= max_row:
                dws.set_row_height(row, h)
        if sws.freeze_panes:
            dws.freeze_panes = sws.freeze_panes
    if src.worksheets:
        dst.active = src.worksheets.index(src.active)
    return dst
