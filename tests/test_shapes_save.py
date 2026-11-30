import io
import posixpath
import re
import warnings
import xml.etree.ElementTree as ET
import zipfile

import openpyxl
import pytest
import xlsxwriter
from openpyxl.chart import BarChart, Reference
from openpyxl.drawing.fill import RelativeRect
from openpyxl.drawing.image import Image
from PIL import Image as PILImage
from shapes_util import REL, STYLE, book, solid, sp, two_cell

import unifyxl
from unifyxl import ShapeKind

XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
R = "{" + REL + "}"


def png(color="red"):
    out = io.BytesIO()
    PILImage.new("RGB", (8, 8), color).save(out, "png")
    return out.getvalue()


def pic(id=9, name="Pic", rid="rId1", extra=""):
    return (f'<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{id}" name="{name}">{extra}</xdr:cNvPr><xdr:cNvPicPr/></xdr:nvPicPr>'
            f'<xdr:blipFill><a:blip r:embed="{rid}"/><a:srcRect l="10000"/><a:stretch><a:fillRect/></a:stretch>'
            '</xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>')


IMAGE = dict(rels=[("rId1", "image", "../media/image1.png", False)], parts={"xl/media/image1.png": png()})


def check_package(stream):
    """Every relationship resolves, every r: attribute has one, and parts are unique and typed."""
    with zipfile.ZipFile(stream) as z:
        assert z.testzip() is None
        names = z.namelist()
        assert len(names) == len(set(names))
        types = ET.fromstring(z.read("[Content_Types].xml"))
        overrides = [t.get("PartName") for t in types if t.get("PartName")]
        defaults = [t.get("Extension") for t in types if t.get("Extension")]
        assert len(overrides) == len(set(overrides)) and len(defaults) == len(set(defaults))
        for o in overrides:
            assert o[1:] in names, o
        for n in names:
            assert "/" + n in overrides or n.rpartition(".")[2] in defaults or n == "[Content_Types].xml", n
            if n.endswith(".rels"):
                folder = posixpath.dirname(posixpath.dirname(n))
                rels = list(ET.fromstring(z.read(n)))
                assert len({r.get("Id") for r in rels}) == len(rels)
                for r in rels:
                    if r.get("TargetMode") != "External" and not r.get("Target").startswith("#"):
                        target = posixpath.normpath(posixpath.join("/", folder, r.get("Target")))[1:]
                        assert target in names, (n, target)
            elif n.startswith("xl/drawings/drawing"):
                root = ET.fromstring(z.read(n))
                used = {v for el in root.iter() for k, v in el.attrib.items() if k.startswith(R)}
                rels_name = f"xl/drawings/_rels/{posixpath.basename(n)}.rels"
                ids = {r.get("Id") for r in ET.fromstring(z.read(rels_name))} if rels_name in names else set()
                assert used == ids or used <= ids and "diagram" in z.read(n).decode()
                cnv = [el.get("id") for el in root.iter(f"{XDR}cNvPr")]
                assert len(cnv) == len(set(cnv))
    stream.seek(0)
    return stream


def save(wb):
    out = io.BytesIO()
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        wb.save(out)
    out.seek(0)
    return check_package(out)


def load(stream):
    stream.seek(0)
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        return unifyxl.load_workbook(stream)


def again(wb):
    return load(save(wb))


def drawing(stream, n=1):
    return zipfile.ZipFile(stream).read(f"xl/drawings/drawing{n}.xml").decode()


def describe(s):
    return (s.kind, s.id, s.name, s.description, s.anchor, s.bounds, s.fill, s.line, s.paragraphs,
            s.rotation, s.geometry, tuple(describe(c) for c in s.shapes))


def test_shapes_survive():
    body = "<a:p><a:r><a:t> a &lt;b&gt; &amp; 日本 </a:t></a:r></a:p>"
    wb = load(book(two_cell(sp(2, "A", body=body, style=STYLE)),
                   two_cell(sp(3, "B", fill=solid('<a:srgbClr val="FF0000"/>')), a=(5, 5), b=(6, 6))))
    before = [describe(s) for s in wb.active.shapes]
    assert len(before) == 2
    wb.active["A1"] = "x"
    first = again(wb)
    assert [describe(s) for s in first.active.shapes] == before
    assert [describe(s) for s in again(first).active.shapes] == before
    assert first.active["A1"].value == "x"


def test_saving_twice_gives_the_same_drawing():
    wb = load(book(two_cell(sp()), two_cell(pic()), **IMAGE))
    assert drawing(save(wb)) == drawing(save(wb))


def test_sheets_can_be_removed_reordered_and_renamed():
    wb = load(book(two_cell(sp(2, "A")), sheets=2))
    wb.active.title = "renamed"
    del wb["Sheet1"]
    wb.create_sheet("first", 0)
    got = again(wb)
    assert got["first"].shapes == () and got["renamed"].shapes[0].name == "A"


def test_prefixes_used_by_markup_compatibility():
    xml = ('<mc:AlternateContent><mc:Choice xmlns:q="http://schemas.microsoft.com/office/drawing/2010/main" Requires="q">'
           + two_cell(sp(2, "A")) + "</mc:Choice><mc:Fallback/></mc:AlternateContent>")
    out = save(load(book(xml, root_attrs='xmlns:x9="urn:x9" mc:Ignorable="x9 a14"')))
    text = drawing(out)
    root = re.search(r"<xdr:wsDr[^>]*>", text).group()
    for p in [*re.search(r'mc:Ignorable="([^"]*)"', root).group(1).split(),
              re.search(r'Requires="([^"]*)"', text).group(1)]:
        assert f"xmlns:{p}=" in root
    assert load(out).active.shapes[0].name == "A"


def test_prefix_bound_to_two_namespaces():
    one = '<mc:AlternateContent><mc:Choice xmlns:p="urn:1" Requires="p"><p:a/></mc:Choice></mc:AlternateContent>'
    text = drawing(save(load(book(two_cell(sp()), one, one.replace("urn:1", "urn:2")))))
    requires = re.findall(r'Requires="([^"]*)"', text)
    uris = [re.search(f'xmlns:{p}="([^"]*)"', text).group(1) for p in requires]
    assert uris == ["urn:1", "urn:2"]


def test_pictures_keep_crop_name_order_and_hyperlink():
    link = '<a:hlinkClick r:id="rId2"/>'
    wb = load(book(two_cell(sp(2, "back")), two_cell(pic(extra=link)), two_cell(sp(3, "front")),
                   rels=[*IMAGE["rels"], ("rId2", "hyperlink", "https://example.com/?a=1&amp;b=2", True)],
                   parts=IMAGE["parts"]))
    assert len(wb.active.openpyxl_worksheet._images) == 1
    got = again(wb)
    assert [s.name for s in got.active.shapes] == ["back", "Pic", "front"]
    text = drawing(save(got))
    assert 'l="10000"' in text and text.count("<xdr:pic>") == 1
    assert "https://example.com/?a=1&amp;b=2" in zipfile.ZipFile(save(got)).read(
        "xl/drawings/_rels/drawing1.xml.rels").decode()


def test_edits_made_through_openpyxl_are_kept():
    wb = load(book(two_cell(sp(2, "A")), two_cell(pic()), **IMAGE))
    ows = wb.active.openpyxl_worksheet
    ows._images[0].anchor = "H10"
    ows.add_image(Image(io.BytesIO(png("blue"))), "B20")
    ows.add_chart(BarChart(), "D20")
    got = again(wb)
    assert [s.kind for s in got.active.shapes] == [
        ShapeKind.SHAPE, ShapeKind.PICTURE, ShapeKind.CHART, ShapeKind.PICTURE]
    start = got.active.shapes[1].anchor.start
    assert (start.row, start.column) == (10, 8)
    ows._images.clear()
    ows._charts.clear()
    assert [s.kind for s in wb.active.shapes] == [ShapeKind.SHAPE]
    assert [s.kind for s in again(wb).active.shapes] == [ShapeKind.SHAPE]


def test_picture_in_a_group():
    grp = ('<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="4" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>'
           + sp(5, "in") + pic() + "</xdr:grpSp>")
    got = again(again(load(book(two_cell(grp), **IMAGE))))
    (g,) = got.active.shapes
    assert [s.kind for s in g.shapes] == [ShapeKind.SHAPE, ShapeKind.PICTURE]
    z = zipfile.ZipFile(save(got))
    assert [z.read(n) for n in z.namelist() if n.startswith("xl/media/")] == [png()]


def test_pictures_openpyxl_cannot_read(monkeypatch):
    wmf = dict(rels=[("rId1", "image", "../media/image1.wdp", False)], parts={"xl/media/image1.wdp": b"not an image"},
               types={"/xl/media/image1.wdp": "image/vnd.ms-photo"})
    got = again(load(book(two_cell(pic()), **wmf)))
    assert [s.kind for s in got.active.shapes] == [ShapeKind.PICTURE]
    z = zipfile.ZipFile(save(got))
    assert b"not an image" in [z.read(n) for n in z.namelist() if n.startswith("xl/media/")]
    monkeypatch.setattr("unifyxl._xlsxio.PILImage", False)
    monkeypatch.setattr("openpyxl.reader.drawings.PILImage", False)
    assert again(load(book(two_cell(pic()), **IMAGE))).active.shapes[0].name == "Pic"


def test_files_openpyxl_cannot_load():
    hsl = solid('<a:hslClr hue="0" sat="100000" lum="50000"/>')
    got = again(load(book(two_cell(sp(fill=hsl)))))
    assert got.active.shapes[0].fill.color.rgb == "FF0000"


def test_smartart_parts_are_copied():
    dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
    frame = ('<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="4" name="D"/><xdr:cNvGraphicFramePr/>'
             f'</xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="{dgm}">'
             f'<dgm:relIds xmlns:dgm="{dgm}" r:dm="rId1" r:lo="rId2"/></a:graphicData></a:graphic></xdr:graphicFrame>')
    data = b'<dgm:dataModel xmlns:dgm="urn:d"><ext relId="rId3"/></dgm:dataModel>'
    got = again(load(book(
        two_cell(frame),
        rels=[("rId1", "diagramData", "../diagrams/data1.xml", False), ("rId2", "diagramLayout", "../diagrams/layout1.xml", False),
              ("rId3", "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing", "../diagrams/drawing1.xml", False)],
        parts={"xl/diagrams/data1.xml": data, "xl/diagrams/layout1.xml": b"<l/>", "xl/diagrams/drawing1.xml": b"<d/>",
               "xl/diagrams/_rels/data1.xml.rels":
               f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
               f'<Relationship Id="rId1" Type="{REL}/image" Target="../media/image7.png"/></Relationships>'.encode(),
               "xl/media/image7.png": png()},
        types={f"/xl/diagrams/{n}1.xml": f"application/x-{n}" for n in ("data", "layout", "drawing")})))
    z = zipfile.ZipFile(save(got))
    rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/drawings/_rels/drawing1.xml.rels"))}
    assert z.read(rels["rId1"][1:]) == data and z.read(rels["rId3"][1:]) == b"<d/>"
    assert sum(n.startswith("xl/media/") for n in z.namelist()) == 1
    assert 'ContentType="application/x-data"' in z.read("[Content_Types].xml").decode()


@pytest.mark.parametrize("content", [
    '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="4" name="S"/><xdr:cNvGraphicFramePr/>'
    '</xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData '
    'uri="http://schemas.microsoft.com/office/drawing/2010/slicer"/></a:graphic></xdr:graphicFrame>',
    sp(4, "S").replace("/><xdr:cNvSpPr", '><a:extLst><a:ext uri="x"><a14:compatExt spid="_x0000_s1"/></a:ext></a:extLst>'
                       "</xdr:cNvPr><xdr:cNvSpPr"),
])
def test_objects_that_would_break_the_file_are_dropped_with_a_warning(content):
    wb = load(book(two_cell(sp(2, "A")), two_cell(content)))
    assert len(wb.active.shapes) == 2
    out = io.BytesIO()
    with pytest.warns(unifyxl.ShapeLossWarning, match="1 on 'Sheet'"):
        wb.save(out)
    out.seek(0)
    assert [s.name for s in load(check_package(out)).active.shapes] == ["A"]


def test_reserved_xml_prefix():
    wb = load(book(two_cell(sp(2, "A")), root_attrs='xmlns:xml="http://www.w3.org/XML/1998/namespace"'))
    assert again(wb).active.shapes[0].name == "A"


def test_emf_in_macro_workbooks_is_not_duplicated():
    stream = book(two_cell(sp(2, "A", fill='<a:blipFill><a:blip r:embed="rId1"/></a:blipFill>')),
                  rels=[("rId1", "image", "../media/image1.emf", False)],
                  parts={"xl/media/image1.emf": b"emf", "xl/vbaProject.bin": b"vba"},
                  types={"/xl/media/image1.emf": "image/x-emf"})
    counts = []
    for _ in range(4):
        stream = save(load(stream))
        with zipfile.ZipFile(stream) as z:
            counts.append(sum(n.startswith("xl/media/ux") for n in z.namelist()))
    assert counts == [1] * 4


def test_members_next_to_a_control_are_kept():
    control = sp(6, "Button").replace("/><xdr:cNvSpPr", '><a:extLst><a:ext uri="x"><a14:compatExt spid="s"/></a:ext>'
                                      "</a:extLst></xdr:cNvPr><xdr:cNvSpPr")
    head = '<xdr:nvGrpSpPr><xdr:cNvPr id="{}" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>'
    inner = f"<xdr:grpSp>{head.format(8)}{control}</xdr:grpSp>"
    wb = load(book(two_cell(f'<xdr:grpSp>{head.format(4)}{sp(5, "Keep me")}{control}{inner}</xdr:grpSp>')))
    out = io.BytesIO()
    with pytest.warns(unifyxl.ShapeLossWarning, match="2 on 'Sheet'"):
        wb.save(out)
    (g,) = load(check_package(out)).active.shapes
    assert [s.name for s in g.shapes] == ["Keep me"]
    assert len(wb.active.shapes[0].shapes) == 3  # the workbook itself is unchanged


def test_picture_properties_edited_through_openpyxl():
    wb = load(book(two_cell(pic()), **IMAGE))
    img = wb.active.openpyxl_worksheet._images[0]
    img.anchor.pic.blipFill.srcRect = RelativeRect(l=40000)
    assert 'l="40000"' in drawing(save(wb)) and 'l="40000"' in drawing(save(wb))


def test_vml_controls_warn():
    out = io.BytesIO()
    wbk = xlsxwriter.Workbook(out)
    ws = wbk.add_worksheet("S")
    ws.insert_button("B2", {"caption": "x"})
    ws.write_comment("A1", "note")
    wbk.close()
    with pytest.warns(unifyxl.ShapeLossWarning, match="1 on 'S'"):
        load(out).save(io.BytesIO())


def test_sheet_xml_order_with_tables_and_comments():
    wb = load(book(two_cell(sp(2, "A"))))
    ows = wb.active.openpyxl_worksheet
    ows.append(["h"])
    ows.append([1])
    ows.add_table(openpyxl.worksheet.table.Table(displayName="T", ref="A1:A2"))
    ows["A2"].comment = openpyxl.comments.Comment("c", "a")
    out = save(wb)
    xml = zipfile.ZipFile(out).read("xl/worksheets/sheet1.xml").decode()
    assert xml.index("<drawing") < xml.index("<legacyDrawing") < xml.index("<tableParts")
    got = load(out)
    assert got.active.shapes[0].name == "A"
    assert got.active.openpyxl_worksheet["A2"].comment.text == "c"


def test_xlsxwriter_charts_and_textboxes():
    out = io.BytesIO()
    book_ = xlsxwriter.Workbook(out)
    for name in ("one", "two"):
        ws = book_.add_worksheet(name)
        ws.write_column("A1", [1, 2, 3])
        chart = book_.add_chart({"type": "column"})
        chart.add_series({"values": f"={name}!$A$1:$A$3"})
        ws.insert_textbox("B2", "below " + name)
        ws.insert_chart("D2", chart, {"object_position": 2, "description": "alt " + name})
        ws.insert_textbox("F2", "above " + name)
        ws.insert_image("H2", "p.png", {"image_data": io.BytesIO(png())})
    book_.close()
    out.seek(0)
    wb = load(out)
    before = {ws.title: [(s.kind, s.name, s.text, s.description, s.anchor) for s in ws.shapes] for ws in wb}
    assert sorted(k for k, *_ in before["one"]) == ["chart", "picture", "textBox", "textBox"]
    got = again(wb)
    assert {ws.title: [(s.kind, s.name, s.text, s.description, s.anchor) for s in ws.shapes] for ws in got} == before
    assert len(got["two"].openpyxl_worksheet._charts) == 1


def test_openpyxl_only_files_still_work():
    owb = openpyxl.Workbook()
    ws = owb.active
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=1, min_row=1, max_row=3))
    ws.add_chart(chart, "C3")
    ws.add_image(Image(io.BytesIO(png())), "A9")
    out = io.BytesIO()
    owb.save(out)
    out.seek(0)
    got = again(load(out))
    assert [s.kind for s in got.active.shapes] == [ShapeKind.CHART, ShapeKind.PICTURE]
