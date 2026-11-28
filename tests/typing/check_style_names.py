"""Static typing checks for the style-name Literal aliases.

Run with ``mypy --strict --warn-unused-ignores tests/typing``.  Lines marked
``type: ignore[arg-type]`` must stay errors; if the typing ever loosens, the
ignore becomes unused and mypy fails.
"""

from __future__ import annotations

from unifyxl import Alignment, Border, BorderStyle, Fill, Font, Side
from unifyxl.styles import BORDER_STYLES

# Valid names are accepted.
Font(underline="single", vert_align="superscript")
Alignment(horizontal="center", vertical="top")
Border.all("thin")
Fill(pattern="solid")
Side(None)

# Typos are rejected.
Font(underline="sigle")  # type: ignore[arg-type]
Font(vert_align="super")  # type: ignore[arg-type]
Alignment(horizontal="centre")  # type: ignore[arg-type]
Alignment(vertical="middle")  # type: ignore[arg-type]
Border.all("thinn")  # type: ignore[arg-type]
Fill(pattern="solidd")  # type: ignore[arg-type]
Side("bold")  # type: ignore[arg-type]


def annotated(style: BorderStyle) -> Border:
    return Border.all(style)


def unannotated(style: str) -> Border:
    return Border.all(style)  # type: ignore[arg-type]


def narrowed(style: str) -> Border:
    if style in BORDER_STYLES:
        return Border.all(style)
    raise ValueError(style)
