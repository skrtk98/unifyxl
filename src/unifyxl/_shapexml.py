"""Build the DrawingML of new shapes, texts and anchors."""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET

from ._dmlcolor import EMU, A, color_element
from ._xmlio import children
from .shapes import (
    AbsoluteAnchor,
    AnchorPoint,
    OneCellAnchor,
    ShapeAnchor,
    TextParagraph,
    TextRun,
    TwoCellAnchor,
)
from .styles import Color

XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
_INVALID = re.compile("[^\t\n\r\x20-\ud7ff\ue000-\ufffd\U00010000-\U0010ffff]")


def check_text(name: str, text: object) -> str:
    if not isinstance(text, str):
        raise TypeError(f"{name} must be a str, not {text!r}")
    if _INVALID.search(text):
        raise ValueError(f"{name} contains a character that XML cannot store: {text!r}")
    return text


def emu(points: float) -> str:
    return str(round(points * EMU))


def free_id(used: set[int]) -> int:
    """An unused id for a drawing object (an unsigned 32-bit number)."""
    new = max(used, default=1) + 1
    if new > 0xFFFFFFFF:
        new = 2
        while new in used:
            new += 1
    return new


# ---- anchors -------------------------------------------------------------
def _point(tag: str, p: AnchorPoint) -> ET.Element:
    el = ET.Element(XDR + tag)
    for name, value in (("col", str(p.column - 1)), ("colOff", emu(p.column_offset)),
                        ("row", str(p.row - 1)), ("rowOff", emu(p.row_offset))):
        ET.SubElement(el, XDR + name).text = value
    return el


def write_anchor(el: ET.Element, anchor: ShapeAnchor) -> None:
    """Make ``el`` an anchor at the given position, keeping its content."""
    attrs = {k: v for k, v in el.attrib.items() if k != "editAs"}
    if isinstance(anchor, TwoCellAnchor):
        tag = "twoCellAnchor"
        attrs["editAs"] = anchor.placement.value
        parts = [_point("from", anchor.start), _point("to", anchor.end)]
    elif isinstance(anchor, OneCellAnchor):
        tag = "oneCellAnchor"
        parts = [_point("from", anchor.start),
                 ET.Element(XDR + "ext", cx=emu(anchor.width), cy=emu(anchor.height))]
    elif isinstance(anchor, AbsoluteAnchor):
        tag = "absoluteAnchor"
        parts = [ET.Element(XDR + "pos", x=emu(anchor.left), y=emu(anchor.top)),
                 ET.Element(XDR + "ext", cx=emu(anchor.width), cy=emu(anchor.height))]
    else:
        raise TypeError(f"not a shape anchor: {anchor!r}")
    # everything was valid: only now touch the element
    position = (XDR + "from", XDR + "to", XDR + "pos", XDR + "ext")
    rest: list[ET.Element] = []
    for child in el:
        inner = list(children([child]))
        # alternatives of the object itself are kept, those of a position are not
        items = inner if any(c.tag in position for c in inner) else [child]
        rest += [c for c in items if c.tag not in position]
    el.tag, el[:] = XDR + tag, [*parts, *rest]
    el.attrib.clear()
    el.attrib.update(attrs)


# ---- text ----------------------------------------------------------------
def _run_properties(tag: str, run: TextRun) -> ET.Element | None:
    el = ET.Element(A + tag)
    if run.size is not None:
        if isinstance(run.size, bool) or not isinstance(run.size, (int, float)) or not 1 <= run.size <= 4000:
            raise ValueError(f"font size must be in 1..4000, not {run.size!r}")
        el.set("sz", str(round(run.size * 100)))
    for key, value in (("b", run.bold), ("i", run.italic)):
        if value is not None:
            el.set(key, "1" if value else "0")
    if run.underline is not None:
        el.set("u", "sng" if run.underline else "none")
    if run.color is not None:
        if not isinstance(run.color, Color):
            raise TypeError(f"color must be a Color, not {run.color!r}")
        ET.SubElement(el, A + "solidFill").append(color_element(run.color))
    if run.font_name is not None:
        name = check_text("font name", run.font_name)
        for script in ("latin", "ea"):
            ET.SubElement(el, A + script, typeface=name)
    return el if len(el) or el.attrib else None


def _copy(el: ET.Element | None) -> ET.Element | None:
    return None if el is None else ET.fromstring(ET.tostring(el))


def _append_text(p: ET.Element, text: str, rpr: ET.Element | None) -> None:
    for i, piece in enumerate(text.split("\n")):
        for tag, wanted in (("br", i > 0), ("r", bool(piece))):
            if wanted:
                el = ET.SubElement(p, A + tag)
                props = _copy(rpr)
                if props is not None:
                    el.append(props)
                if tag == "r":
                    ET.SubElement(el, A + "t").text = piece


def paragraph(value: TextParagraph) -> ET.Element:
    if not isinstance(value, TextParagraph):
        raise TypeError(f"expected a TextParagraph, not {value!r}")
    p = ET.Element(A + "p")
    if value.alignment is not None:
        ET.SubElement(p, A + "pPr", algn=value.alignment.value)
    for run in value.runs:
        if not isinstance(run, TextRun):
            raise TypeError(f"expected a TextRun, not {run!r}")
        _append_text(p, check_text("text", run.text), _run_properties("rPr", run))
    return p


def plain_paragraphs(text: str, like: ET.Element | None) -> list[ET.Element]:
    """Paragraphs of plain text, formatted like the paragraph ``like``."""
    ppr = None if like is None else like.find(f"{A}pPr")
    runs = [] if like is None else [el for el in like if el.tag in (f"{A}r", f"{A}br", f"{A}fld")]
    rpr = runs[0].find(f"{A}rPr") if runs else None
    if not runs and like is not None and (end := like.find(f"{A}endParaRPr")) is not None:
        rpr = _copy(end)
        assert rpr is not None
        rpr.tag = f"{A}rPr"
    out = []
    for line in check_text("text", text).replace("\r\n", "\n").split("\n"):
        p = ET.Element(A + "p")
        props = _copy(ppr)
        if props is not None:
            p.append(props)
        if line:
            _append_text(p, line, rpr)
        elif rpr is not None:  # keeps the formatting of an empty paragraph
            end = ET.fromstring(ET.tostring(rpr))
            end.tag = f"{A}endParaRPr"
            p.append(end)
        out.append(p)
    return out


# ---- new objects -----------------------------------------------------------
def _style(line: tuple[str, str], fill: tuple[str, str], font: str) -> ET.Element:
    el = ET.Element(XDR + "style")
    for tag, (idx, color) in (("lnRef", line), ("fillRef", fill), ("effectRef", ("0", "accent1")),
                              ("fontRef", ("minor", font))):
        ref = ET.SubElement(el, A + tag, idx=idx)
        ET.SubElement(ref, A + "schemeClr", val=color)
    return el


def new_object(kind: str, geometry: str, name: str, ident: int) -> ET.Element:
    """An ``sp`` (kind "sp" or "textBox") or ``cxnSp`` that looks like Excel's."""
    tag = "cxnSp" if kind == "cxnSp" else "sp"
    nv = {"sp": ("nvSpPr", "cNvSpPr"), "cxnSp": ("nvCxnSpPr", "cNvCxnSpPr")}[tag]
    el = ET.Element(XDR + tag, macro="")
    if tag == "sp":
        el.set("textlink", "")
    props = ET.SubElement(el, XDR + nv[0])
    ET.SubElement(props, XDR + "cNvPr", id=str(ident), name=name)
    own = ET.SubElement(props, XDR + nv[1])
    pr = ET.SubElement(el, XDR + "spPr")
    geom = ET.SubElement(pr, A + "prstGeom", prst=geometry)
    ET.SubElement(geom, A + "avLst")
    if kind == "textBox":
        own.set("txBox", "1")
        ET.SubElement(ET.SubElement(pr, A + "solidFill"), A + "schemeClr", val="lt1")
        ln = ET.SubElement(pr, A + "ln", w="9525")
        clr = ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "schemeClr", val="lt1")
        ET.SubElement(clr, A + "shade", val="50000")
        el.append(_style(("0", "accent1"), ("0", "accent1"), "dk1"))
    elif kind == "cxnSp":
        el.append(_style(("1", "accent1"), ("0", "accent1"), "tx1"))
    else:
        el.append(_style(("2", "accent1"), ("1", "accent1"), "lt1"))
        ref = el.find(f"{XDR}style/{A}lnRef/{A}schemeClr")
        assert ref is not None
        ET.SubElement(ref, A + "shade", val="50000")
    if tag == "sp":
        body = ET.SubElement(el, XDR + "txBody")
        attrs = {"vertOverflow": "clip", "horzOverflow": "clip", "wrap": "square", "rtlCol": "0"}
        ET.SubElement(body, A + "bodyPr", attrs | {"anchor": "t" if kind == "textBox" else "ctr"})
        ET.SubElement(body, A + "lstStyle")
        p = ET.SubElement(body, A + "p")
        if kind == "sp":
            ET.SubElement(p, A + "pPr", algn="ctr")
    return el
