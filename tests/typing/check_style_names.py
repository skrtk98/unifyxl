"""Static typing checks for the style-name enums.

Run with ``mypy --strict --warn-unused-ignores tests/typing``.  Lines marked
``type: ignore[...]`` must stay errors; if the typing ever loosens, the
ignore becomes unused and mypy fails.
"""

from __future__ import annotations

from typing import assert_type

from unifyxl import (
    Alignment,
    Border,
    BorderStyle,
    Fill,
    FillPattern,
    Font,
    HorizontalAlignment,
    Side,
    ThemeColor,
    UnderlineStyle,
    VertAlign,
    VerticalAlignment,
    new_workbook,
)

# Enum members are accepted.
Font(underline=UnderlineStyle.SINGLE, vert_align=VertAlign.SUPERSCRIPT)
Alignment(horizontal=HorizontalAlignment.CENTER, vertical=VerticalAlignment.TOP)
Border.all(BorderStyle.THIN)
Fill(pattern=FillPattern.SOLID)
Side(None)
new_workbook("xlsx").theme_color(ThemeColor.ACCENT1, tint=0.4)

# Stored values are typed as the enums.
assert_type(Side(BorderStyle.THIN).style, BorderStyle | None)
assert_type(Alignment().horizontal, HorizontalAlignment)

# Plain strings work at runtime but are rejected statically, typos included.
Border.all("thin")  # type: ignore[arg-type]
Font(underline="sigle")  # type: ignore[arg-type]

# Members of the wrong enum are rejected.
Alignment(horizontal=VerticalAlignment.CENTER)  # type: ignore[arg-type]
