"""Read the shapes of a sheet from its drawing part (DrawingML)."""

from __future__ import annotations

import io
import math
import posixpath
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Iterator
from dataclasses import dataclass
from typing import TYPE_CHECKING

from ._dmlcolor import (
    EMU,
    A,
    ThemeStyles,
    color_child,
    find_fill,
    read_fill,
    resolve_color,
)
from .shapes import (
    AbsoluteAnchor,
    AnchorPoint,
    OneCellAnchor,
    Placement,
    ShapeAnchor,
    ShapeBounds,
    ShapeFill,
    ShapeKind,
    ShapeLine,
    TextAlignment,
    TextParagraph,
    TextRun,
    TwoCellAnchor,
)
from .styles import Color
from .utils import MAX_COLUMN, MAX_ROW

if TYPE_CHECKING:
    from ._xlsx import XlsxWorksheet

XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
C_URI = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CX_URI = "http://schemas.microsoft.com/office/drawing/2014/chartex"
DRAWING_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
_RELS = "{http://schemas.openxmlformats.org/package/2006/relationships}"

ANCHOR_TAGS = (f"{XDR}twoCellAnchor", f"{XDR}oneCellAnchor", f"{XDR}absoluteAnchor")
_SHAPE_TAGS = tuple(XDR + n for n in ("sp", "cxnSp", "grpSp", "pic", "graphicFrame", "contentPart"))
Transform = tuple[float, float, float, float]  # x scale, y scale, x shift, y shift


@dataclass(frozen=True)
class Relation:
    id: str
    type: str
    target: str  # part name without a leading slash, or verbatim if external
    external: bool


class Package:
    """Read access to the parts of the file a workbook was loaded from."""

    def __init__(self, data: bytes) -> None:
        self._zip = zipfile.ZipFile(io.BytesIO(data))
        self.names = set(self._zip.namelist())

    def read(self, name: str) -> bytes:
        return self._zip.read(name)

    def relations(self, part: str) -> list[Relation]:
        folder, name = posixpath.split(part)
        path = posixpath.join(folder, "_rels", name + ".rels")
        if path not in self.names:
            return []
        out = []
        for el in ET.fromstring(self.read(path)).iter(f"{_RELS}Relationship"):
            target = el.get("Target", "")
            external = el.get("TargetMode") == "External" or target.startswith("#")
            if not external:
                target = posixpath.normpath(posixpath.join("/", folder, target)).lstrip("/")
            out.append(Relation(el.get("Id", ""), el.get("Type", ""), target, external))
        return out


def drawing_part(package: Package, sheet_part: str) -> str | None:
    for rel in package.relations(sheet_part):
        if rel.type == DRAWING_REL and not rel.external and rel.target in package.names:
            return rel.target
    return None


def branch(el: ET.Element) -> ET.Element | None:
    """The alternative of an ``mc:AlternateContent`` to read: the first one
    made of elements we know, else the fallback."""
    options = [*el.findall(f"{MC}Choice"), *el.findall(f"{MC}Fallback")]
    for option in options:
        if len(option) and all(c.tag.startswith((XDR, A, MC)) for c in option):
            return option
    return options[-1] if options else None


def children(el: ET.Element) -> Iterator[ET.Element]:
    """Child elements, looking through ``mc:AlternateContent``."""
    for child in el:
        if child.tag == f"{MC}AlternateContent":
            option = branch(child)
            if option is not None:
                yield from children(option)
        else:
            yield child


def drawable(anchor: ET.Element) -> ET.Element | None:
    return next((c for c in children(anchor) if c.tag in _SHAPE_TAGS), None)


class Drawing:
    """The parsed drawing part of one sheet."""

    def __init__(self, sheet: XlsxWorksheet, xml: bytes) -> None:
        self.sheet = sheet
        self.root = ET.fromstring(xml)

    def anchors(self) -> list[ET.Element]:
        return [a for a in children(self.root) if a.tag in ANCHOR_TAGS]

    def shapes(self) -> tuple[Shape, ...]:
        out = []
        for anchor in self.anchors():
            el = drawable(anchor)
            if el is not None:
                out.append(Shape(self, anchor, el))
        return tuple(out)


def kind_of(el: ET.Element) -> ShapeKind:
    tag = el.tag.removeprefix(XDR)
    if tag == "sp":
        pr = el.find(f"{XDR}nvSpPr/{XDR}cNvSpPr")
        is_box = pr is not None and pr.get("txBox") in ("1", "true")
        return ShapeKind.TEXT_BOX if is_box else ShapeKind.SHAPE
    if tag == "graphicFrame":
        data = el.find(f"{A}graphic/{A}graphicData")
        uri = None if data is None else data.get("uri")
        return ShapeKind.CHART if uri in (C_URI, CX_URI) else ShapeKind.OTHER
    return {
        "cxnSp": ShapeKind.CONNECTOR, "grpSp": ShapeKind.GROUP, "pic": ShapeKind.PICTURE,
    }.get(tag, ShapeKind.OTHER)


def _int(text: str | None, default: int = 0) -> int:
    try:
        return int(text) if text is not None else default
    except ValueError:
        return default


def _points(el: ET.Element | None, name: str) -> float:
    return _int(None if el is None else el.get(name)) / EMU


def _size(el: ET.Element | None, name: str) -> float:
    return max(0.0, _points(el, name))


def _bool(text: str | None) -> bool | None:
    return None if text is None else text in ("1", "true", "on")


class Shape:
    """A handle to a shape, picture, chart, connector or group on a sheet.

    Obtain handles from :attr:`Worksheet.shapes`, or from :attr:`shapes` of a
    group. Handles compare equal when they refer to the same object. Lengths
    are in points (1/72 inch).

    Properties that an object does not have are empty: a chart has no text, and
    a picture reports no fill unless one is set behind it.
    """

    __slots__ = ("_anchor_el", "_drawing", "_el", "_parent")

    def __init__(self, drawing: Drawing, anchor: ET.Element, el: ET.Element,
                 parent: Shape | None = None) -> None:
        self._drawing = drawing
        self._anchor_el = anchor
        self._el = el
        self._parent = parent

    def __repr__(self) -> str:
        return f"<Shape {self.kind.value} {self.name!r}>"

    def __eq__(self, other: object) -> bool:
        return isinstance(other, Shape) and self._el is other._el

    def __hash__(self) -> int:
        return hash(id(self._el))

    # ---- identity ----------------------------------------------------
    @property
    def worksheet(self) -> XlsxWorksheet:
        """Worksheet: Sheet the shape is on; read-only."""
        return self._drawing.sheet

    @property
    def parent(self) -> Shape | None:
        """Shape | None: Group containing the shape; read-only."""
        return self._parent

    @property
    def element(self) -> ET.Element:
        """xml.etree.ElementTree.Element: The shape's XML; read-only.

        Gives access to properties this class does not model.
        """
        return self._el

    @property
    def kind(self) -> ShapeKind:
        """ShapeKind: What the handle stands for; read-only."""
        return kind_of(self._el)

    def _nv_props(self) -> ET.Element | None:
        first = next(iter(self._el), None)
        return None if first is None else first.find(f"{XDR}cNvPr")

    def _nv(self, name: str) -> str | None:
        pr = self._nv_props()
        return None if pr is None else pr.get(name)

    @property
    def id(self) -> int | None:
        """int | None: Identifier within the drawing; read-only."""
        text = self._nv("id")
        return int(text) if text is not None and text.isdecimal() else None

    @property
    def name(self) -> str:
        """str: Name shown in Excel's selection pane."""
        return self._nv("name") or ""

    @property
    def description(self) -> str:
        """str: Alternative text."""
        return self._nv("descr") or ""

    @property
    def hidden(self) -> bool:
        """bool: Whether the shape itself is hidden."""
        return bool(_bool(self._nv("hidden")))

    @property
    def shapes(self) -> tuple[Shape, ...]:
        """tuple[Shape, ...]: Members of a group, back to front; read-only.

        Empty for anything but a group.
        """
        if self._el.tag != f"{XDR}grpSp":
            return ()
        return tuple(
            Shape(self._drawing, self._anchor_el, c, self)
            for c in children(self._el) if c.tag in _SHAPE_TAGS
        )

    # ---- geometry ----------------------------------------------------
    def _sp_pr(self) -> ET.Element | None:
        name = "grpSpPr" if self._el.tag == f"{XDR}grpSp" else "spPr"
        return self._el.find(f"{XDR}{name}")

    def _xfrm(self) -> ET.Element | None:
        if self._el.tag in (f"{XDR}graphicFrame", f"{XDR}contentPart"):
            return self._el.find(f"{XDR}xfrm")
        pr = self._sp_pr()
        return None if pr is None else pr.find(f"{A}xfrm")

    @property
    def geometry(self) -> str | None:
        """str | None: DrawingML preset name such as ``"rect"``; read-only.

        ``None`` for a custom outline or an object without one.
        """
        pr = self._sp_pr()
        geom = None if pr is None else pr.find(f"{A}prstGeom")
        return None if geom is None else geom.get("prst")

    @property
    def rotation(self) -> float:
        """float: Clockwise rotation in degrees."""
        xfrm = self._xfrm()
        return 0.0 if xfrm is None else _int(xfrm.get("rot")) / 60000

    @property
    def flip_horizontal(self) -> bool:
        """bool: Whether the shape is mirrored left to right."""
        xfrm = self._xfrm()
        return xfrm is not None and bool(_bool(xfrm.get("flipH")))

    @property
    def flip_vertical(self) -> bool:
        """bool: Whether the shape is mirrored top to bottom."""
        xfrm = self._xfrm()
        return xfrm is not None and bool(_bool(xfrm.get("flipV")))

    @property
    def anchor(self) -> ShapeAnchor:
        """ShapeAnchor: How the shape is attached to the sheet.

        Members of a group report the anchor of the outermost group.
        """
        el = self._anchor_el
        ext = el.find(f"{XDR}ext")
        if el.tag == f"{XDR}absoluteAnchor":
            pos = el.find(f"{XDR}pos")
            return AbsoluteAnchor(_points(pos, "x"), _points(pos, "y"), _size(ext, "cx"), _size(ext, "cy"))
        start = _read_point(el.find(f"{XDR}from"))
        if el.tag == f"{XDR}oneCellAnchor":
            return OneCellAnchor(start, _size(ext, "cx"), _size(ext, "cy"))
        try:
            placement = Placement(el.get("editAs", "twoCell"))
        except ValueError:
            placement = Placement.MOVE_AND_SIZE
        return TwoCellAnchor(start, _read_point(el.find(f"{XDR}to")), placement)

    def _own_rect(self) -> ShapeBounds | None:
        xfrm = self._xfrm()
        if xfrm is None:
            return None
        off, ext = xfrm.find(f"{A}off"), xfrm.find(f"{A}ext")
        if off is None or ext is None:
            return None
        return ShapeBounds(_points(off, "x"), _points(off, "y"), _size(ext, "cx"), _size(ext, "cy"))

    def _group_scale(self) -> Transform:
        """Maps child coordinates to the group's own rectangle."""
        outer = self._own_rect()
        if outer is None:
            return (1.0, 1.0, 0.0, 0.0)
        xfrm = self._xfrm()
        off = None if xfrm is None else xfrm.find(f"{A}chOff")
        ext = None if xfrm is None else xfrm.find(f"{A}chExt")
        if off is None or ext is None:
            return (1.0, 1.0, 0.0, 0.0)
        w, h = _size(ext, "cx"), _size(ext, "cy")
        sx = outer.width / w if w else 1.0
        sy = outer.height / h if h else 1.0
        return (sx, sy, outer.left - sx * _points(off, "x"), outer.top - sy * _points(off, "y"))

    def _map(self, x: float, y: float, width: float, height: float) -> tuple[float, float, float, float]:
        """Map the center and size of a member to the space around the group."""
        sx, sy, dx, dy = self._group_scale()
        x, y = x * sx + dx, y * sy + dy
        own = self._own_rect()
        if own is not None:
            cx, cy = own.left + own.width / 2, own.top + own.height / 2
            x, y = x - cx, y - cy
            if self.flip_horizontal:
                x = -x
            if self.flip_vertical:
                y = -y
            if self.rotation:
                angle = math.radians(self.rotation)
                x, y = (x * math.cos(angle) - y * math.sin(angle), x * math.sin(angle) + y * math.cos(angle))
            x, y = x + cx, y + cy
        return x, y, width * sx, height * sy

    @property
    def bounds(self) -> ShapeBounds:
        """ShapeBounds: Rectangle before rotation, on the sheet; read-only.

        For a member of a group, the rectangle is centered where the member is
        drawn, with scaling, mirroring and rotation of the groups applied to its
        center; the size is the one before any rotation.

        This is the rectangle stored in the file, which Excel updates when it
        saves. If none is stored, and for charts, it is worked out from :attr:`anchor`, where
        column widths are approximate because they depend on the default font.
        """
        own = self._own_rect()
        if self._parent is not None:
            if own is None:
                return self._parent.bounds
            x, y = own.left + own.width / 2, own.top + own.height / 2
            width, height = own.width, own.height
            group: Shape | None = self._parent
            while group is not None:
                x, y, width, height = group._map(x, y, width, height)
                group = group._parent
            return ShapeBounds(x - width / 2, y - height / 2, width, height)
        # openpyxl and others write an all-zero rectangle; frames of charts too
        if own is not None and own != ShapeBounds(0, 0, 0, 0) and self._el.tag != f"{XDR}graphicFrame":
            return own
        return self._drawing.sheet._anchor_bounds(self.anchor)

    # ---- appearance --------------------------------------------------
    @property
    def fill(self) -> ShapeFill:
        """ShapeFill: Background, including one set by the shape's style.

        A solid fill has a ``color``. Gradient, picture and pattern fills only
        report their kind.
        """
        pr = self._sp_pr()
        el = find_fill(pr)
        theme = self._theme()
        if el is None:
            return theme.style_fill(self._el.find(f"{XDR}style"))
        if el.tag == f"{A}grpFill":
            return ShapeFill() if self._parent is None else self._parent.fill
        return read_fill(el, theme.colors)

    @property
    def line(self) -> ShapeLine:
        """ShapeLine: Outline, or the stroke of a connector."""
        pr = self._sp_pr()
        ln = None if pr is None else pr.find(f"{A}ln")
        return self._theme().line(ln, self._el.find(f"{XDR}style"))

    def _theme(self) -> ThemeStyles:
        return self._drawing.sheet._theme_styles()

    # ---- text --------------------------------------------------------
    def _tx_body(self) -> ET.Element | None:
        return self._el.find(f"{XDR}txBody")

    @property
    def text(self) -> str:
        """str: The shape's text; paragraphs are separated by ``"\\n"``."""
        return "\n".join(p.text for p in self.paragraphs)

    @property
    def paragraphs(self) -> tuple[TextParagraph, ...]:
        """tuple[TextParagraph, ...]: The text with its formatting."""
        body = self._tx_body()
        if body is None:
            return ()
        colors = self._theme().colors
        return tuple(_read_paragraph(p, colors) for p in body.findall(f"{A}p"))

    @property
    def text_link(self) -> str | None:
        """str | None: Formula of the cell the text comes from; read-only."""
        return self._el.get("textlink") or None


def _read_point(el: ET.Element | None) -> AnchorPoint:
    def get(name: str) -> int:
        child = None if el is None else el.find(f"{XDR}{name}")
        return _int(None if child is None else (child.text or "").strip())

    return AnchorPoint(
        min(MAX_ROW, max(0, get("row")) + 1), min(MAX_COLUMN, max(0, get("col")) + 1),
        get("rowOff") / EMU, get("colOff") / EMU,
    )


def _read_run(text: str, pr: ET.Element | None, colors: list[str]) -> TextRun:
    if pr is None:
        return TextRun(text)
    color: Color | None = None
    fill = pr.find(f"{A}solidFill")
    clr = color_child(fill)
    if clr is not None:
        color, _ = resolve_color(clr, colors)
    latin = pr.find(f"{A}latin")
    size = pr.get("sz")
    underline = pr.get("u")
    return TextRun(
        text,
        font_name=None if latin is None else latin.get("typeface"),
        size=None if size is None or not size.isdecimal() else int(size) / 100,
        bold=_bool(pr.get("b")), italic=_bool(pr.get("i")),
        underline=None if underline is None else underline != "none",
        color=color,
    )


def _read_paragraph(p: ET.Element, colors: list[str]) -> TextParagraph:
    runs = []
    for el in children(p):
        tag = el.tag.removeprefix(A)
        if tag in ("r", "fld"):
            runs.append(_read_run(el.findtext(f"{A}t") or "", el.find(f"{A}rPr"), colors))
        elif tag == "br":
            runs.append(_read_run("\n", el.find(f"{A}rPr"), colors))
    pr = p.find(f"{A}pPr")
    algn = None if pr is None else pr.get("algn")
    try:
        alignment = None if algn is None else TextAlignment(algn)
    except ValueError:
        alignment = None
    return TextParagraph(tuple(runs), alignment)
