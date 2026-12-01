"""Load and save through openpyxl while keeping what it cannot model.

openpyxl only knows charts and pictures.  On load it is shown drawings with
just the anchors it can read, and on save the others are put back.
"""

from __future__ import annotations

import copy
import io
import os
import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile
from typing import TYPE_CHECKING, Any

from openpyxl.cell.cell import MergedCell
from openpyxl.chart.chartspace import ChartSpace
from openpyxl.chart.reader import read_chart
from openpyxl.drawing.image import Image, PILImage
from openpyxl.drawing.spreadsheet_drawing import SpreadsheetDrawing
from openpyxl.packaging.relationship import (
    Relationship,
    RelationshipList,
    get_rel,
    get_rels_path,
)
from openpyxl.reader.excel import ExcelReader
from openpyxl.styles.numbers import BUILTIN_FORMATS_MAX_SIZE
from openpyxl.utils.datetime import from_excel, to_excel
from openpyxl.utils.indexed_list import IndexedList
from openpyxl.worksheet._writer import WorksheetWriter
from openpyxl.worksheet.drawing import Drawing as DrawingRef
from openpyxl.writer.excel import ExcelWriter
from openpyxl.xml.constants import CONTYPES_NS, IMAGE_NS
from openpyxl.xml.functions import fromstring, tostring

from . import _xmlio
from ._drawing import ANCHOR_TAGS, C_URI, XDR, A, Drawing, Package, R, prune
from ._numfmt import LOCALE_DATE_FORMATS
from ._shapexml import free_id

if TYPE_CHECKING:
    from ._xlsx import XlsxWorkbook

_C = "{" + C_URI + "}"
_DIAGRAM_DRAWING = "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing"


# ---------------------------------------------------------------- load
def _loadable(archive: zipfile.ZipFile, package: Package, part: str, anchor: ET.Element) -> bool:
    """Whether openpyxl can load the picture or chart in an anchor."""
    el = next((c for c in anchor if c.tag in (f"{XDR}pic", f"{XDR}graphicFrame")), None)
    if el is None:
        return False
    try:
        root = ET.Element(f"{XDR}wsDr")
        root.append(anchor)
        drawing = SpreadsheetDrawing.from_tree(fromstring(ET.tostring(root)))
        deps = RelationshipList()
        for rel in package.relations(part):
            if not rel.external:
                deps.append(Relationship(Id=rel.id, Type=rel.type, Target=rel.target))
        charts, blips = drawing._chart_rels, drawing._blip_rels
        if len(charts) + len(blips) != 1:
            return False
        if charts:
            read_chart(get_rel(archive, deps, charts[0].id, ChartSpace))
            return True
        dep = deps.get(blips[0].embed)
        if not PILImage or dep.Type != IMAGE_NS:
            return False
        return Image(io.BytesIO(archive.read(dep.target))).format.upper() != "WMF"
    except Exception:  # whatever openpyxl cannot read, we keep ourselves
        return False


def load(data: bytes, data_only: bool, keep_vba: bool, sheets: dict[str, str]) -> tuple[Any, dict[str, Drawing], dict[int, int]]:
    """The openpyxl workbook, the drawing of each sheet title, and the result
    of name_locale_formats."""
    package = Package(data)
    drawings: dict[str, Drawing] = {}
    replaced: dict[str, bytes] = {}
    order: dict[str, list[ET.Element]] = {}
    for title, part in sheets.items():
        path = package.drawing_of(part)
        if path is None or path in replaced:
            continue
        drawing = drawings[title] = Drawing(package, path)
        loadable = [a for a in drawing.root if a.tag in ANCHOR_TAGS
                    and _loadable(package.zip, package, path, a)]
        # in the order openpyxl loads them
        order[title] = [a for tag in reversed(ANCHOR_TAGS) for a in loadable if a.tag == tag]
        stripped = ET.Element(drawing.root.tag)
        stripped.extend(loadable)
        replaced[path] = ET.tostring(stripped)

    reader = ExcelReader(io.BytesIO(data), keep_vba=keep_vba, data_only=data_only)
    original_read = reader.archive.read

    def read(name: Any, pwd: bytes | None = None) -> bytes:
        return replaced[name] if name in replaced else original_read(name, pwd)

    reader.archive.read = read  # type: ignore[method-assign]
    read_worksheets = reader.read_worksheets
    builtin_formats: dict[int, int] = {}

    def name_formats_first() -> None:
        # cells take copies of the styles when they are read
        builtin_formats.update(name_locale_formats(reader.wb))
        read_worksheets()

    reader.read_worksheets = name_formats_first  # type: ignore[method-assign]
    reader.read()
    owb = reader.wb
    _convert_dates(owb, builtin_formats)
    for ows in owb.worksheets:
        found = drawings.get(ows.title)
        if found is None:
            continue
        is_chart = {id(a): a.find(f"{XDR}graphicFrame") is not None for a in order[ows.title]}
        for objects, wanted in ((ows._charts, True), (ows._images, False)):
            anchors = [a for a in order[ows.title] if is_chart[id(a)] is wanted]
            for anchor, obj in zip(anchors, objects, strict=False):
                found.objects[id(anchor)] = obj
                found.snapshots[id(anchor)] = _snapshot(obj)
    return owb, drawings, builtin_formats


def _snapshot(obj: Any) -> ET.Element | None:
    """The picture properties openpyxl holds, but for the relationship id."""
    pic = getattr(getattr(obj, "anchor", None), "pic", None)
    if pic is None:
        return None
    root = SpreadsheetDrawing().to_tree()
    root.set("xmlns", XDR[1:-1])
    root.append(pic.to_tree())
    tree = ET.fromstring(tostring(root))[0]
    for el in tree.iter(f"{A}blip"):
        el.attrib.pop(f"{R}embed", None)
    _fix_namespaces(tree)
    return tree


def _fix_namespaces(root: ET.Element) -> None:
    """openpyxl writes some DrawingML elements in the spreadsheet namespace."""
    for parent in root.iter():
        if parent.tag in [XDR + n for n in ("spPr", "blipFill", "cNvPr", "cNvPicPr")]:
            for el in parent.iter():
                if el is not parent and el.tag.startswith(XDR):
                    el.tag = A + el.tag.removeprefix(XDR)


def _same(a: ET.Element, b: ET.Element) -> bool:
    return ET.tostring(a) == ET.tostring(b)


# Elements of a picture whose content is merged; others are replaced as a whole.
_MERGED = {XDR + n for n in ("pic", "nvPicPr", "cNvPr", "cNvPicPr", "blipFill", "spPr")} | {A + "blip", A + "xfrm"}
# Elements that cannot stand next to each other.
_EXCLUSIVE = [
    {A + n for n in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")},
    {A + n for n in ("prstGeom", "custGeom")},
    {A + n for n in ("effectLst", "effectDag")},
    {A + n for n in ("tile", "stretch")},
]


# The order the schema requires of the children of merged elements.
_ORDER = {
    XDR + "pic": "nvPicPr blipFill spPr style",
    XDR + "nvPicPr": "cNvPr cNvPicPr",
    XDR + "cNvPr": "hlinkClick hlinkHover extLst",
    XDR + "cNvPicPr": "picLocks extLst",
    XDR + "blipFill": "blip srcRect tile stretch",
    XDR + "spPr": "xfrm custGeom prstGeom noFill solidFill gradFill blipFill pattFill grpFill ln "
                  "effectLst effectDag scene3d sp3d extLst",
    A + "xfrm": "off ext chOff chExt",
}


def _position(parent: ET.Element, tag: str) -> int:
    """Where to insert a child so that the order stays valid."""
    order = _ORDER.get(parent.tag, "").split()

    def rank(t: str) -> int:
        name = t.rpartition("}")[2]
        # the children of a blip are effects in any order, then extLst
        return order.index(name) if name in order else 1000 if name == "extLst" else 0

    return max((i + 1 for i, c in enumerate(parent) if rank(c.tag) <= rank(tag)), default=0)


def _apply_changes(base: ET.Element, new: ET.Element, target: ET.Element) -> None:
    """Make the changes between ``base`` and ``new`` to ``target``."""
    for key in base.attrib.keys() | new.attrib.keys():
        if base.get(key) != new.get(key):
            if key in new.attrib:
                target.set(key, new.attrib[key])
            else:
                target.attrib.pop(key, None)
    _xmlio.flatten(target)
    tags = list(dict.fromkeys(c.tag for c in (*base, *new)))
    for tag in tags:
        was, now, mine = (e.findall(tag) for e in (base, new, target))
        if len(was) == len(now) and all(_same(a, b) for a, b in zip(was, now, strict=True)):
            continue
        if tag in _MERGED and len(was) == len(now) == len(mine) == 1:
            _apply_changes(was[0], now[0], mine[0])
            continue
        rivals = {tag}.union(*(group for group in _EXCLUSIVE if tag in group))
        old = [c for c in target if c.tag in rivals]
        if old:
            index = list(target).index(old[0])
        else:
            index = _position(target, tag)
        for c in old:
            target.remove(c)
        target[index:index] = [copy.deepcopy(c) for c in now]


def vml_controls(package: Package, sheet_part: str) -> int:
    """Number of form controls and OLE objects drawn with VML."""
    n = 0
    for rel in package.relations(sheet_part):
        if rel.type.endswith("/vmlDrawing") and rel.target in package.names:
            types = re.findall(rb"<[\w]*:?ClientData\b[^>]*\bObjectType\s*=\s*[\"']([^\"']+)", package.read(rel.target))
            n += sum(t != b"Note" for t in types)
    return n


def move(obj: Any, el: ET.Element) -> None:
    """Give openpyxl's chart or image the position of an anchor element."""
    bare = ET.Element(el.tag, el.attrib)
    bare.extend(c for c in el if c.tag in [XDR + n for n in ("from", "to", "pos", "ext", "clientData")])
    root = ET.Element(f"{XDR}wsDr")
    root.append(bare)
    drawing = SpreadsheetDrawing.from_tree(fromstring(ET.tostring(root)))
    (anchor,) = [*drawing.absoluteAnchor, *drawing.oneCellAnchor, *drawing.twoCellAnchor]
    anchor.pic = getattr(obj.anchor, "pic", None)
    obj.anchor = anchor


# ---------------------------------------------------------------- save
class _MergedDrawing(SpreadsheetDrawing):
    tagname = "wsDr"
    # subclasses of openpyxl's Serialisable do not inherit these
    __elements__ = SpreadsheetDrawing.__elements__
    __attrs__ = SpreadsheetDrawing.__attrs__
    __nested__ = SpreadsheetDrawing.__nested__
    source: Drawing

    def __bool__(self) -> bool:
        return True


class _SheetWriter(WorksheetWriter):
    def write_drawings(self) -> None:
        if isinstance(self.ws._drawing, _MergedDrawing):
            rel = Relationship(type="drawing", Target="")
            self._rels.append(rel)
            self.xf.send(DrawingRef(id=rel.id).to_tree())
        else:
            super().write_drawings()


class _Part:
    def __init__(self, path: str, mime_type: str) -> None:
        self.path, self.mime_type = "/" + path, mime_type


def name_locale_formats(owb: Any) -> dict[int, int]:
    """Give the styles with a locale-dependent built-in format its code.

    openpyxl takes these formats for "General".  Each gets a number of its own,
    even if the workbook has a custom format with the same code, so that the
    writer can put the built-in id back.  Returns number -> built-in id.
    """
    numbers: dict[int, int] = {}
    styles = []
    for style in owb._cell_styles:
        style = copy.copy(style)
        fmt = style.numFmtId
        if fmt in LOCALE_DATE_FORMATS:
            if fmt not in numbers:
                numbers[fmt] = BUILTIN_FORMATS_MAX_SIZE + len(owb._number_formats)
                # unlike IndexedList.append, never shared with another format
                list.append(owb._number_formats, LOCALE_DATE_FORMATS[fmt])
            style.numFmtId = numbers[fmt]
        styles.append(style)
    if numbers:
        owb._cell_styles = IndexedList(styles)
    return {number: fmt for fmt, number in numbers.items()}


def _convert_dates(owb: Any, formats: dict[int, int]) -> None:
    """Turn the numbers with one of the formats into dates.

    Unlike with the date formats openpyxl knows, numbers that are no valid
    date stay numbers (openpyxl makes them errors).
    """
    if not formats:
        return
    for ows in owb.worksheets:
        for c in ows._cells.values():
            if (isinstance(c, MergedCell) or c.data_type != "n" or c.value is None
                    or not c.has_style or c._style.numFmtId not in formats):
                continue
            try:
                value = from_excel(c.value, owb.epoch)
                exact = abs(to_excel(value, owb.epoch) - c.value) < 1e-7
            except (ValueError, OverflowError):
                continue
            if exact:  # not e.g. serial 60, 1900-02-29
                c._value, c.data_type = value, "d"


class Writer(ExcelWriter):
    """An openpyxl writer that puts back the shapes openpyxl did not load."""

    def __init__(self, wb: XlsxWorkbook, archive: zipfile.ZipFile) -> None:
        super().__init__(wb._wb, archive)
        self._sources = {id(ws._ws): ws._drawing for ws in wb._sheets.values() if ws._drawing is not None}
        self._builtin_formats = wb._builtin_formats
        self._copied: dict[tuple[int, str], str] = {}
        self._taken_over: list[tuple[Drawing, ET.Element, ET.Element, ET.Element]] = []
        self.manifest._write = self._write_manifest

    def _write_external_links(self) -> None:
        super()._write_external_links()
        # The styles are written next, and all sheets have been.
        styles = [copy.copy(style) for style in self.workbook._cell_styles]
        for style in styles:
            style.numFmtId = self._builtin_formats.get(style.numFmtId, style.numFmtId)
        self.workbook._cell_styles = IndexedList(styles)

    def save(self) -> None:
        styles = self.workbook._cell_styles
        try:
            super().save()
        finally:
            self.workbook._cell_styles = styles
        # Take over what was changed through openpyxl, so that only later
        # changes count at the next save.  Not before this one has succeeded.
        for source, anchor, base, now in self._taken_over:
            pic = anchor.find(f"{XDR}pic")
            if pic is not None:
                _apply_changes(base, now, pic)
                source.snapshots[id(anchor)] = now

    def write_worksheet(self, ws: Any) -> None:
        source = self._sources.get(id(ws))
        if source is None or self.workbook.write_only or not source.has_content(ws):
            super().write_worksheet(ws)
            return
        drawing = ws._drawing = _MergedDrawing()
        drawing.source = source
        drawing.charts, drawing.images = ws._charts, ws._images
        writer = _SheetWriter(ws)
        writer.write()
        ws._rels = writer._rels
        self._archive.write(writer.out, ws.path[1:])
        self.manifest.append(ws)
        writer.cleanup()

    def _write_drawing(self, drawing: Any) -> None:
        if not isinstance(drawing, _MergedDrawing):
            super()._write_drawing(drawing)
            return
        self._drawings.append(drawing)
        drawing._id = len(self._drawings)
        for chart in drawing.charts:
            self._charts.append(chart)
            chart._id = len(self._charts)
        for img in drawing.images:
            self._images.append(img)
            img._id = len(self._images)
        self._merge(drawing)
        self.manifest.append(drawing)

    def _write_images(self) -> None:
        # openpyxl closes the stream of an image when writing it, so that a
        # workbook with pictures could only be saved once.
        streams = [(img, img.ref.getvalue()) for img in self._images if isinstance(img.ref, io.BytesIO)]
        try:
            super()._write_images()
        finally:
            for img, data in streams:
                img.ref = io.BytesIO(data)

    def _merge(self, drawing: _MergedDrawing) -> None:
        source = drawing.source
        # openpyxl's anchors get a picture as they are written: look before that
        current = {id(o): _snapshot(o) for o in (*drawing.charts, *drawing.images)}
        anchors = [(a, a.pic, a.graphicFrame) for o in (*drawing.charts, *drawing.images)
                   if hasattr(a := o.anchor, "pic")]
        try:
            emitted = ET.fromstring(tostring(drawing._write()))
        finally:
            # what it added must not look like an edit at the next save
            for anchor, picture, frame in anchors:
                anchor.pic, anchor.graphicFrame = picture, frame
        _fix_namespaces(emitted)
        objects = [*drawing.charts, *drawing.images]
        package = source.package
        relations = [] if package is None else package.relations(source.part)
        used_ids = {r.id for r in relations}
        rids: dict[int, str] = {}
        rels: list[tuple[str, str, str, bool]] = []
        for i, rel in enumerate(drawing._rels):
            n = i + 1
            while f"uxl{n}" in used_ids:
                n += 1
            used_ids.add(f"uxl{n}")
            rids[i] = f"uxl{n}"
            rels.append((rids[i], rel.Type, rel.Target, False))
        written: dict[int, tuple[ET.Element, int]] = {}  # id(object) -> anchor, index
        for anchor in emitted:
            ref = _reference(anchor)
            if ref is not None:
                i = int(ref[0].get(ref[1], "")[3:]) - 1
                ref[0].set(ref[1], rids[i])
                written[id(objects[i])] = (anchor, i)

        root = ET.Element(source.root.tag, source.root.attrib)
        for child in source.root:
            obj = source.objects.get(id(child))
            if obj is not None:
                found = written.pop(id(obj), None)
                if found is not None:
                    base, now = source.snapshots.get(id(child)), current[id(obj)]
                    copied = copy.deepcopy(child)
                    pic = copied.find(f"{XDR}pic")
                    if pic is not None and base is not None and now is not None and not _same(base, now):
                        _apply_changes(base, now, pic)
                        self._taken_over.append((source, child, base, now))
                    root.append(_restore(copied, found[0]))
            else:
                kept, _ = prune(child)
                if kept is not None:
                    root.append(kept)
        ids = {int(v) for el in root.iter(f"{XDR}cNvPr") if (v := el.get("id", "")).isdecimal()}
        for anchor, _ in sorted(written.values(), key=lambda item: item[1]):
            for el in anchor.iter(f"{XDR}cNvPr"):
                new = free_id(ids)
                ids.add(new)
                el.set("id", str(new))
            root.append(anchor)

        refs = {v for el in root.iter() for k, v in el.attrib.items() if k.startswith(R)}
        diagrams = any(el.tag.endswith("/diagram}relIds") for el in root.iter())
        for rel in relations:
            if rel.id in refs or (diagrams and rel.type == _DIAGRAM_DRAWING):
                assert package is not None
                target = rel.target if rel.external else self._copy(package, rel.target)
                rels.append((rel.id, rel.type, target, rel.external))
        self._archive.writestr(drawing.path[1:], _xmlio.serialize(root, source.prefixes))
        if rels:
            self._archive.writestr(get_rels_path(drawing.path)[1:], _rels_xml(rels))

    def _copy(self, package: Package, part: str) -> str:
        """Copy a part and everything it refers to; returns its new target."""
        if part not in package.names or part.startswith("xl/worksheets/") or part == "xl/workbook.xml":
            return "/" + part
        key = (id(package), part)
        if key in self._copied:
            return self._copied[key]
        folder, name = posixpath.split(part)
        base = re.sub(r"^ux[0-9]+_", "", name)
        vba = self.workbook.vba_archive
        if vba is not None and base != name:
            self.vba_modified.add(part)  # our own copy of an earlier save
        taken = {*self._archive.namelist(), *(() if vba is None else vba.namelist())}
        n = 1
        while f"{folder}/ux{n}_{base}" in taken:
            n += 1
        new = f"{folder}/ux{n}_{base}"
        self._copied[key] = "/" + new
        self._archive.writestr(new, package.read(part))
        self.manifest.append(_Part(new, package.content_type(part)))
        rels = [(r.id, r.type, r.target if r.external else self._copy(package, r.target), r.external)
                for r in package.relations(part)]
        if rels:
            self._archive.writestr(get_rels_path("/" + new)[1:], _rels_xml(rels))
        return "/" + new

    def _write_manifest(self, archive: zipfile.ZipFile, workbook: Any) -> None:
        # Like Manifest._write, but an extension unknown to openpyxl is fine:
        # the parts we copy all have an override.
        from openpyxl.descriptors.serialisable import Serialisable
        from openpyxl.packaging.manifest import FileExtension, mimetypes

        manifest = self.manifest
        manifest.append(workbook)
        manifest._write_vba(workbook)
        known = {d.Extension for d in manifest.Default}
        names = [*archive.namelist(), *(o.PartName for o in manifest.Override)]
        for ext in sorted({os.path.splitext(n)[1] for n in names} - {""}):
            mime = mimetypes.types_map[True].get(ext)
            if mime is not None and ext[1:] not in known:
                manifest.Default.append(FileExtension(ext[1:], mime))
        tree = Serialisable.to_tree(manifest)
        tree.set("xmlns", CONTYPES_NS)
        archive.writestr(manifest.path, tostring(tree))


def _reference(anchor: ET.Element) -> tuple[ET.Element, str] | None:
    """The element and attribute naming an anchor's chart or picture."""
    for path, attr in ((f"{XDR}graphicFrame/{A}graphic/{A}graphicData/{_C}chart", f"{R}id"),
                       (f"{XDR}pic/{XDR}blipFill/{A}blip", f"{R}embed")):
        el = anchor.find(path)
        if el is not None and el.get(attr):
            return el, attr
    return None


def _restore(original: ET.Element, emitted: ET.Element) -> ET.Element:
    """openpyxl's anchor around the original picture or chart frame."""
    for tag in (f"{XDR}graphicFrame", f"{XDR}pic"):
        old, new = original.find(tag), emitted.find(tag)
        if old is not None and new is not None:
            ref = _reference(emitted)
            emitted[list(emitted).index(new)] = old
            target = _reference(emitted)
            if ref is not None and target is not None:
                target[0].set(target[1], ref[0].get(ref[1], ""))
    return emitted


def _rels_xml(rels: list[tuple[str, str, str, bool]]) -> bytes:
    uri = "http://schemas.openxmlformats.org/package/2006/relationships"
    root = ET.Element("Relationships", xmlns=uri)
    for rid, rtype, target, external in rels:
        el = ET.SubElement(root, "Relationship", Id=rid, Type=rtype, Target=target)
        if external and not target.startswith("#"):
            el.set("TargetMode", "External")
    return _xmlio.serialize(root, {})
