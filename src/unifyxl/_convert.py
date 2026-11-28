"""Cross-format conversion (xlsx <-> xls) through the common API."""

from __future__ import annotations

from ._base import Workbook


def convert_workbook(src: Workbook, fmt: str) -> Workbook:
    from . import new_workbook

    dst = new_workbook(fmt, _empty=True)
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
        for col, w in sws._custom_column_widths().items():
            dws.set_column_width(col, w)
        for row, h in sws._custom_row_heights().items():
            dws.set_row_height(row, h)
        if sws.freeze_panes:
            dws.freeze_panes = sws.freeze_panes
    if src.worksheets:
        dst.active = src.worksheets.index(src.active)
    return dst
