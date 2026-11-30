"""Read the shapes of a sheet from its drawing part (DrawingML)."""

from __future__ import annotations

import io
import math
import posixpath
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Iterable
from dataclasses import dataclass
from typing import TYPE_CHECKING, Any

from . import _xmlio
from ._dmlcolor import (
    EMU,
    A,
    ThemeStyles,
    color_child,
    fill_element,
    find_fill,
    read_fill,
    resolve_color,
    set_fill,
    set_line,
)
from ._shapexml import (
    check_text,
    emu,
    free_id,
    new_object,
    paragraph,
    plain_paragraphs,
    write_anchor,
)
from ._xmlio import branch, child_of, children, flatten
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
    clamp_points,
)
from .styles import Color
from .utils import MAX_COLUMN, MAX_ROW, CellRange

if TYPE_CHECKING:
    from ._xlsx import XlsxWorksheet

XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
C_URI = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CX_URI = "http://schemas.microsoft.com/office/drawing/2014/chartex"
DRAWING_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
A14 = "{http://schemas.microsoft.com/office/drawing/2010/main}"
_KEPT_GRAPHICS = (C_URI, CX_URI, "http://schemas.openxmlformats.org/drawingml/2006/diagram")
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
        self.zip = zipfile.ZipFile(io.BytesIO(data))
        self.names = set(self.zip.namelist())
        self._types: dict[str, str] | None = None

    def read(self, name: str) -> bytes:
        return self.zip.read(name)

    def content_type(self, part: str) -> str:
        if self._types is None:
            self._types = {}
            for el in ET.fromstring(self.read("[Content_Types].xml")):
                key = el.get("PartName") or "." + el.get("Extension", "").lower()
                self._types[key] = el.get("ContentType", "")
        ext = posixpath.splitext(part)[1].lower()
        return self._types.get("/" + part) or self._types.get(ext) or "application/octet-stream"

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


    def drawing_of(self, sheet_part: str) -> str | None:
        for rel in self.relations(sheet_part):
            if rel.type == DRAWING_REL and not rel.external and rel.target in self.names:
                return rel.target
        return None


def _remove(holder: ET.Element, el: ET.Element) -> bool:
    """Remove ``el``, also from the alternative that is read; an alternative
    left without objects is removed as a whole."""
    for child in list(holder):
        if child is el:
            holder.remove(child)
            return True
        option = branch(child) if child.tag == f"{MC}AlternateContent" else None
        if option is not None and _remove(option, el):
            if not any(c.tag in (*ANCHOR_TAGS, *_SHAPE_TAGS) for c in children(option)):
                holder.remove(child)
            return True
    return False


def drawable(anchor: ET.Element) -> ET.Element | None:
    return next((c for c in children(anchor) if c.tag in _SHAPE_TAGS), None)


def _writable(el: ET.Element) -> bool:
    """Whether an object can be written back.

    Form controls, OLE objects, slicers and timelines need parts that openpyxl
    drops, and Excel rejects files where those are missing.
    """
    return not any(
        e.tag == f"{A14}compatExt" or (e.tag == f"{A}graphicData" and e.get("uri") not in _KEPT_GRAPHICS)
        for e in el.iter()
    )


def prune(el: ET.Element) -> tuple[ET.Element | None, int]:
    """What can be written back of an anchor, group or other object, and how
    many objects are left out."""
    if _writable(el):
        return el, 0
    if el.tag == f"{MC}AlternateContent":
        option = branch(el)
        return None, 1 if option is None else max(1, prune(option)[1])
    if el.tag not in (*ANCHOR_TAGS, f"{XDR}grpSp", f"{MC}Choice", f"{MC}Fallback"):
        return None, 1
    copied = ET.Element(el.tag, el.attrib)
    copied.text, copied.tail = el.text, el.tail
    lost = 0
    has_object = False
    for child in el:
        kept, n = prune(child)
        lost += n
        if kept is not None:
            copied.append(kept)
            has_object = has_object or kept.tag in _SHAPE_TAGS or kept.tag == f"{MC}AlternateContent"
    return (copied if has_object else None), lost


def _anchors(items: list[ET.Element]) -> list[ET.Element]:
    holder = ET.Element("x")
    holder.extend(items)
    return [a for a in children(holder) if a.tag in ANCHOR_TAGS]


class Drawing:
    """The parsed drawing part of one sheet."""

    sheet: XlsxWorksheet

    def __init__(self, package: Package | None = None, part: str = "") -> None:
        self.package = package
        self.part = part
        self.prefixes: dict[str, str] = {}
        if package is None:  # a sheet without a drawing so far
            self.prefixes = {XDR[1:-1]: "xdr", A[1:-1]: "a"}
            self.root = ET.Element(f"{XDR}wsDr")
        else:
            self.root = _xmlio.parse(package.read(part), self.prefixes)
        #: openpyxl's chart or image for an anchor, by id() of the anchor
        self.objects: dict[int, Any] = {}
        #: what openpyxl held for a picture after loading
        self.snapshots: dict[int, ET.Element | None] = {}
        #: the position openpyxl had for it when we last looked
        self.positions: dict[int, ShapeAnchor] = {}


    def _present(self, child: ET.Element, ows: Any) -> bool:
        obj = self.objects.get(id(child))
        return obj is None or any(o is obj for o in (*ows._charts, *ows._images))

    def add(self, kind: str, geometry: str, name: str | None, label: str) -> Shape:
        ident = free_id({int(v) for el in self.root.iter(f"{XDR}cNvPr") if (v := el.get("id", "")).isdecimal()})
        el = new_object(kind, geometry, f"{label} {ident - 1}" if name is None else check_text("name", name), ident)
        anchor = ET.Element(f"{XDR}twoCellAnchor")
        anchor.append(el)
        ET.SubElement(anchor, f"{XDR}clientData")
        return Shape(self, anchor, el)

    def remove(self, shape: Shape) -> None:
        if shape._parent is not None:
            if len(shape._parent.shapes) == 1:
                raise ValueError("the last member of a group cannot be removed; remove the group")
            holder, el = shape._parent._el, shape._el
        else:
            holder, el = self.root, shape._anchor_el
        if not shape._is_present() or not _remove(holder, el):
            raise ValueError(f"{shape!r} is not on this sheet")

    def has_content(self, ows: Any) -> bool:
        return any(self._present(c, ows) and (id(c) in self.objects or prune(c)[0] is not None) for c in self.root)

    def lost(self) -> int:
        """Number of objects that cannot be written back."""
        return sum(prune(c)[1] for c in self.root if id(c) not in self.objects)

    def anchors(self) -> list[ET.Element]:
        return _anchors([c for c in self.root if self._present(c, self.sheet._ws)])

    def unmodeled(self) -> int:
        """Number of anchors openpyxl does not have an object for."""
        return len([a for a in self.anchors() if id(a) not in self.objects])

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


def _emu_points(value: int) -> float:
    return clamp_points(value / EMU)


def _points(el: ET.Element | None, name: str) -> float:
    return _emu_points(_int(None if el is None else el.get(name)))


def _size(el: ET.Element | None, name: str) -> float:
    return max(0.0, _points(el, name))


def _bool(text: str | None) -> bool | None:
    return None if text is None else text in ("1", "true", "on")


class Shape:
    """A handle to a shape, picture, chart, connector or group on a sheet.

    Assigning to a property changes the shape in the workbook; it is written by
    the next save. Assigning to a removed shape raises ``ValueError``. Obtain handles from :attr:`Worksheet.shapes`, or from :attr:`shapes` of a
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

    def _is_present(self) -> bool:
        if self._parent is not None:
            return any(s._el is self._el for s in self._parent.shapes) and self._parent._is_present()
        return any(a is self._anchor_el for a in self._drawing.anchors())

    def _check_present(self) -> None:
        if not self._is_present():
            raise ValueError(f"{self!r} is no longer on the sheet")

    def _set_nv(self, name: str, value: str | None) -> None:
        self._check_present()
        pr = self._nv_props()
        if pr is None:
            raise ValueError(f"a {self.kind.value} without properties cannot be changed")
        if value is None:
            pr.attrib.pop(name, None)
        else:
            pr.set(name, value)

    @property
    def id(self) -> int | None:
        """int | None: Identifier within the drawing; read-only."""
        text = self._nv("id")
        return int(text) if text is not None and text.isdecimal() else None

    @property
    def name(self) -> str:
        """str: Name shown in Excel's selection pane."""
        return self._nv("name") or ""

    @name.setter
    def name(self, value: str) -> None:
        self._set_nv("name", check_text("name", value))

    @property
    def description(self) -> str:
        """str: Alternative text. Assign ``""`` to remove it."""
        return self._nv("descr") or ""

    @description.setter
    def description(self, value: str) -> None:
        self._set_nv("descr", check_text("description", value) or None)

    @property
    def hidden(self) -> bool:
        """bool: Whether the shape itself is hidden."""
        return bool(_bool(self._nv("hidden")))

    @hidden.setter
    def hidden(self, value: bool) -> None:
        self._set_nv("hidden", "1" if value else None)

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
        return child_of(self._el, f"{XDR}{name}")

    def _xfrm(self) -> ET.Element | None:
        if self._el.tag in (f"{XDR}graphicFrame", f"{XDR}contentPart"):
            return child_of(self._el, f"{XDR}xfrm")
        return child_of(self._sp_pr(), f"{A}xfrm")

    @property
    def geometry(self) -> str | None:
        """str | None: DrawingML preset name such as ``"rect"``; read-only.

        ``None`` for a custom outline or an object without one.
        """
        pr = self._sp_pr()
        geom = child_of(pr, f"{A}prstGeom")
        return None if geom is None else geom.get("prst")

    @property
    def rotation(self) -> float:
        """float: Clockwise rotation in degrees.

        Charts and other graphic frames cannot be rotated (``ValueError``). A
        shape turned on its side near the top or left edge of the sheet is moved
        so that it stays on the sheet.
        """
        xfrm = self._xfrm()
        return 0.0 if xfrm is None else _int(xfrm.get("rot")) / 60000

    @rotation.setter
    def rotation(self, value: float) -> None:
        if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
            raise ValueError(f"rotation must be a finite number, not {value!r}")
        self._check_present()
        pr = self._sp_pr()
        if pr is None:
            raise ValueError(f"a {self.kind.value} cannot be rotated")
        rot = round(value % 360 * 60000) % 21600000
        before = self._sideways()
        after = 45 <= rot / 60000 % 180 < 135
        xfrm = self._own_xfrm()
        if self._parent is None and after != before:
            # Excel anchors a shape that lies on its side by the rectangle it
            # covers.  Start from the anchor: the stored one may be outdated.
            sheet = self._drawing.sheet
            rect = _turned(sheet._anchor_bounds(self.anchor))
            rect = ShapeBounds(max(0.0, rect.left), max(0.0, rect.top), rect.width, rect.height)
            self._write_rect(xfrm, _turned(rect) if after else rect)
            self._write_anchor(sheet._anchor_at(rect, self.anchor))
        if rot:
            xfrm.set("rot", str(rot))
        else:
            xfrm.attrib.pop("rot", None)

    def _sideways(self) -> bool:
        return 45 <= self.rotation % 180 < 135

    def _own_xfrm(self) -> ET.Element:
        """The shape's own ``xfrm``, created from the anchor if need be."""
        pr = self._sp_pr()
        assert pr is not None
        flatten(pr)
        bounds = self.bounds  # may follow openpyxl and write the rectangle
        xfrm = self._xfrm()
        if xfrm is not None:
            flatten(xfrm)
        own = self._own_rect()
        if xfrm is None:
            xfrm = ET.Element(f"{A}xfrm")
            pr.insert(0, xfrm)
        if self._parent is None and (own is None or own == ShapeBounds(0, 0, 0, 0)):
            self._write_rect(xfrm, bounds)
        return xfrm

    def _write_rect(self, xfrm: ET.Element, b: ShapeBounds) -> None:
        old = self._own_rect() or b
        b = ShapeBounds(*(clamp_points(v) for v in (b.left, b.top, b.width, b.height)))
        for name, attrs in (("off", {"x": emu(b.left), "y": emu(b.top)}),
                            ("ext", {"cx": emu(b.width), "cy": emu(b.height)})):
            el = xfrm.find(f"{A}{name}")
            if el is None:
                el = ET.Element(f"{A}{name}")
                xfrm.insert(0 if name == "off" else 1, el)
            el.attrib.update(attrs)
        if self._el.tag == f"{XDR}grpSp":
            # without these, members use the group's own coordinates
            for i, (name, attrs) in enumerate((("chOff", {"x": emu(old.left), "y": emu(old.top)}),
                                               ("chExt", {"cx": emu(old.width), "cy": emu(old.height)}))):
                if xfrm.find(f"{A}{name}") is None:
                    xfrm.insert(2 + i, ET.Element(f"{A}{name}", attrs))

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

        Members of a group report the anchor of the outermost group, and cannot
        be assigned one. A range such as ``"B2:D5"`` or a
        :class:`CellRange` may also be assigned.
        """
        self._sync()
        el = self._anchor_el
        ext = child_of(el, f"{XDR}ext")
        if el.tag == f"{XDR}absoluteAnchor":
            pos = child_of(el, f"{XDR}pos")
            return AbsoluteAnchor(_points(pos, "x"), _points(pos, "y"), _size(ext, "cx"), _size(ext, "cy"))
        start = _read_point(child_of(el, f"{XDR}from"))
        if el.tag == f"{XDR}oneCellAnchor":
            return OneCellAnchor(start, _size(ext, "cx"), _size(ext, "cy"))
        try:
            placement = Placement(el.get("editAs", "twoCell"))
        except ValueError:
            placement = Placement.MOVE_AND_SIZE
        return TwoCellAnchor(start, _read_point(child_of(el, f"{XDR}to")), placement)

    @anchor.setter
    def anchor(self, value: ShapeAnchor | CellRange | str) -> None:
        if self._parent is not None:
            raise ValueError("a member of a group has no anchor of its own")
        self._check_present()
        sheet = self._drawing.sheet
        anchor = sheet._make_anchor(value)
        if self._sp_pr() is not None:
            rect = sheet._anchor_bounds(anchor)
            rect = _turned(rect) if self._sideways() else rect
            if any(clamp_points(v) != v for v in (rect.left, rect.top, rect.width, rect.height)):
                raise ValueError(f"the rectangle of {anchor!r} is out of range")
            self._write_rect(self._own_xfrm(), rect)
        self._write_anchor(anchor)

    def _sync(self) -> None:
        """Follow a picture or chart that was moved through openpyxl."""
        obj = self._drawing.objects.get(id(self._anchor_el))
        if obj is None or not self._drawing._present(self._anchor_el, self._drawing.sheet._ws):
            return
        moved = self._drawing.sheet._openpyxl_anchor(obj)
        known = self._drawing.positions.get(id(self._anchor_el))
        if moved == known:
            return
        self._drawing.positions[id(self._anchor_el)] = moved
        write_anchor(self._anchor_el, moved)
        if self._sp_pr() is not None:
            rect = self._drawing.sheet._anchor_bounds(moved)
            self._write_rect(self._own_xfrm(), _turned(rect) if self._sideways() else rect)

    def _write_anchor(self, anchor: ShapeAnchor) -> None:
        write_anchor(self._anchor_el, anchor)
        self._drawing.sheet._sync_anchor(self._anchor_el)

    def _own_rect(self) -> ShapeBounds | None:
        xfrm = self._xfrm()
        if xfrm is None:
            return None
        off, ext = child_of(xfrm, f"{A}off"), child_of(xfrm, f"{A}ext")
        if off is None or ext is None:
            return None
        return ShapeBounds(_points(off, "x"), _points(off, "y"), _size(ext, "cx"), _size(ext, "cy"))

    def _group_scale(self) -> Transform:
        """Maps child coordinates to the group's own rectangle."""
        outer = self._own_rect()
        if outer is None:
            return (1.0, 1.0, 0.0, 0.0)
        xfrm = self._xfrm()
        off = child_of(xfrm, f"{A}chOff")
        ext = child_of(xfrm, f"{A}chExt")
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
        self._sync()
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
        report their kind, and cannot be assigned. The fill of a group only
        shows in members that take their fill from the group.
        """
        pr = self._sp_pr()
        el = find_fill(pr)
        theme = self._theme()
        if el is None:
            return theme.style_fill(self._el.find(f"{XDR}style"))
        if el.tag == f"{A}grpFill":
            return ShapeFill() if self._parent is None else self._parent.fill
        return read_fill(el, theme.colors)

    @fill.setter
    def fill(self, value: ShapeFill) -> None:
        el = fill_element(value)
        set_fill(self._changeable_props("fill"), el, ("xfrm", "custGeom", "prstGeom"))

    def _changeable_props(self, what: str) -> ET.Element:
        self._check_present()
        pr = self._sp_pr()
        if pr is None:
            raise ValueError(f"the {what} of a {self.kind.value} cannot be changed")
        flatten(pr)
        return pr

    @property
    def line(self) -> ShapeLine:
        """ShapeLine: Outline, or the stroke of a connector.

        Assigning keeps settings this class does not model, such as arrow heads.
        """
        pr = self._sp_pr()
        ln = child_of(pr, f"{A}ln")
        return self._theme().line(ln, self._el.find(f"{XDR}style"))

    @line.setter
    def line(self, value: ShapeLine) -> None:
        if self.kind is ShapeKind.GROUP:
            raise ValueError("a group has no line")
        set_line(self._changeable_props("line"), value)

    def _theme(self) -> ThemeStyles:
        return self._drawing.sheet._theme_styles()

    # ---- text --------------------------------------------------------
    def _tx_body(self) -> ET.Element | None:
        return child_of(self._el, f"{XDR}txBody")

    @property
    def text(self) -> str:
        """str: The shape's text; paragraphs are separated by ``"\\n"``.

        Assigning keeps the formatting of the first run and paragraph, and
        removes :attr:`text_link`. Only shapes and text boxes have text.
        """
        return "\n".join(p.text for p in self.paragraphs)

    @text.setter
    def text(self, value: str) -> None:
        body = self._tx_body()
        like = child_of(body, f"{A}p")
        self._set_paragraphs(plain_paragraphs(value, like))

    def _set_paragraphs(self, items: list[ET.Element]) -> None:
        if self._el.tag != f"{XDR}sp":
            raise ValueError(f"a {self.kind.value} has no text")
        self._check_present()
        flatten(self._el)
        body = self._tx_body()
        if body is None:
            body = ET.SubElement(self._el, f"{XDR}txBody")
            ET.SubElement(body, f"{A}bodyPr")
            ET.SubElement(body, f"{A}lstStyle")
        flatten(body)
        for el in list(body):
            if el.tag not in (f"{A}bodyPr", f"{A}lstStyle"):
                body.remove(el)
        body.extend(items or [ET.Element(f"{A}p")])
        if self._el.get("textlink"):
            self._el.set("textlink", "")  # or Excel would put the cell's text back

    @property
    def paragraphs(self) -> tuple[TextParagraph, ...]:
        """tuple[TextParagraph, ...]: The text with its formatting.

        Assigning replaces the formatting of all runs and paragraphs, and
        removes :attr:`text_link`.
        """
        body = self._tx_body()
        if body is None:
            return ()
        colors = self._theme().colors
        return tuple(_read_paragraph(p, colors) for p in children(body) if p.tag == f"{A}p")

    @paragraphs.setter
    def paragraphs(self, value: Iterable[TextParagraph]) -> None:
        self._set_paragraphs([paragraph(p) for p in value])

    @property
    def text_link(self) -> str | None:
        """str | None: Formula of the cell the text comes from; read-only."""
        return self._el.get("textlink") or None


def _turned(b: ShapeBounds) -> ShapeBounds:
    """The rectangle turned by a right angle around its center."""
    return ShapeBounds(b.left + (b.width - b.height) / 2, b.top + (b.height - b.width) / 2, b.height, b.width)


def _read_point(el: ET.Element | None) -> AnchorPoint:
    def get(name: str) -> int:
        child = child_of(el, f"{XDR}{name}")
        return _int(None if child is None else (child.text or "").strip())

    return AnchorPoint(
        min(MAX_ROW, max(0, get("row")) + 1), min(MAX_COLUMN, max(0, get("col")) + 1),
        _emu_points(get("rowOff")), _emu_points(get("colOff")),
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
