import io
import re
import typing
import warnings
import xml.etree.ElementTree as ET
import zipfile

import pytest
import xlsxwriter
from openpyxl.chart import BarChart
from shapes_util import STYLE, book, point, solid, sp, two_cell

import unifyxl
from unifyxl import (
    AbsoluteAnchor,
    AnchorPoint,
    FillKind,
    LineDash,
    OneCellAnchor,
    Placement,
    ShapeBounds,
    ShapeFill,
    ShapeKind,
    TextAlignment,
    ThemeColor,
    TwoCellAnchor,
)
from unifyxl._dmlcolor import A, resolve_color
from unifyxl.styles import DEFAULT_THEME_COLORS


def shapes(*anchors, **kw):
    return unifyxl.load_workbook(book(*anchors, **kw)).active.shapes


def shape(content, **kw):
    (s,) = shapes(two_cell(content, **kw))
    return s


def resolve(xml):
    el = ET.fromstring(f'<x xmlns:a="{A[1:-1]}">{xml}</x>')[0]
    return resolve_color(el, list(DEFAULT_THEME_COLORS))


def test_no_shapes():
    assert unifyxl.new_workbook().active.shapes == ()


def test_xls_shapes_raise():
    with pytest.raises(unifyxl.UnsupportedFeatureError):
        unifyxl.new_workbook("xls").active.shapes


def test_identity_and_flags():
    s = shape(sp(7, "Box 1", nv='descr="alt" hidden="1"', attrs='textlink="Sheet!$A$1"'))
    assert (s.id, s.name, s.description, s.hidden) == (7, "Box 1", "alt", True)
    assert s.text_link == "Sheet!$A$1"
    assert s.kind is ShapeKind.SHAPE and s.geometry == "rect"
    assert s.worksheet.shapes[0] == s and hash(s.worksheet.shapes[0]) == hash(s)
    assert s.parent is None and s.shapes == ()


def test_kinds():
    cxn = ('<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="3" name="C"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>'
           '<xdr:spPr><a:prstGeom prst="line"/></xdr:spPr></xdr:cxnSp>')
    frame = ('<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="4" name="D"/><xdr:cNvGraphicFramePr/>'
             '</xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="urn:x"/></a:graphic></xdr:graphicFrame>')
    found = shapes(two_cell(sp(tx='txBox="1"')), two_cell(cxn), two_cell(frame))
    assert [s.kind for s in found] == [ShapeKind.TEXT_BOX, ShapeKind.CONNECTOR, ShapeKind.OTHER]
    assert found[1].geometry == "line"
    assert found[2].fill == ShapeFill() and found[2].text == ""


def test_anchors():
    s = shape(sp(), a=(1, 2, 12700, 25400), b=(3, 4), attrs='editAs="oneCell"')
    assert s.anchor == TwoCellAnchor(AnchorPoint(3, 2, 2.0, 1.0), AnchorPoint(5, 4), Placement.MOVE)
    one, absolute = shapes(
        f'<xdr:oneCellAnchor>{point("from", 0, 0)}<xdr:ext cx="127000" cy="254000"/>{sp()}<xdr:clientData/></xdr:oneCellAnchor>',
        f'<xdr:absoluteAnchor><xdr:pos x="12700" y="25400"/><xdr:ext cx="127000" cy="254000"/>{sp()}<xdr:clientData/></xdr:absoluteAnchor>',
    )
    assert one.anchor == OneCellAnchor(AnchorPoint(1, 1), 10, 20)
    assert absolute.anchor == AbsoluteAnchor(1, 2, 10, 20)


def test_bounds_prefer_stored_rectangle():
    assert shape(sp()).bounds == ShapeBounds(10, 20, 100, 50)


def test_bounds_from_anchor():
    # default cells: 64 x 20 pixels = 48 x 15 pt
    assert shape(sp(xfrm=""), a=(1, 1), b=(3, 4)).bounds == ShapeBounds(48, 15, 96, 45)
    wb = unifyxl.load_workbook(book(two_cell(sp(xfrm=""), a=(1, 1), b=(2, 2))))
    wb.active.set_row_height(1, 30)
    wb.active.set_column_width("A", 10.7109375)  # 75 pixels
    assert wb.active.shapes[0].bounds == ShapeBounds(56.25, 30, 48, 15)


def test_group_children_are_mapped_to_the_sheet():
    child = sp(5, "in", xfrm='<a:xfrm><a:off x="100" y="100"/><a:ext cx="50" cy="50"/></a:xfrm>', fill="<a:grpFill/>")
    grp = ('<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="4" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr>'
           '<a:xfrm><a:off x="1270000" y="1270000"/><a:ext cx="2540000" cy="1270000"/>'
           '<a:chOff x="0" y="0"/><a:chExt cx="200" cy="200"/></a:xfrm>'
           + solid('<a:srgbClr val="00FF00"/>') + f"</xdr:grpSpPr>{child}</xdr:grpSp>")
    g = shape(grp)
    (c,) = g.shapes
    assert g.kind is ShapeKind.GROUP and c.parent == g and c.name == "in"
    assert c.bounds == ShapeBounds(200, 150, 50, 25)
    assert c.fill.color.rgb == "00FF00"


@pytest.mark.parametrize("attrs, left, top", [
    ('flipH="1"', 250, 100), ('flipV="1"', 100, 250), ('rot="10800000"', 250, 250),
])
def test_group_flip_and_rotation_move_members(attrs, left, top):
    child = sp(5, "in", xfrm='<a:xfrm><a:off x="0" y="0"/><a:ext cx="635000" cy="635000"/></a:xfrm>')
    g = shape('<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="4" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr>'
              f'<a:xfrm {attrs}><a:off x="1270000" y="1270000"/><a:ext cx="2540000" cy="2540000"/>'
              '<a:chOff x="0" y="0"/><a:chExt cx="2540000" cy="2540000"/></a:xfrm></xdr:grpSpPr>' + child + "</xdr:grpSp>")
    b = g.shapes[0].bounds
    assert (b.left, b.top, b.width, b.height) == pytest.approx((left, top, 50, 50))


def test_stored_zero_size_is_kept():
    xfrm = '<a:xfrm><a:off x="127000" y="254000"/><a:ext cx="0" cy="0"/></a:xfrm>'
    assert shape(sp(xfrm=xfrm)).bounds == ShapeBounds(10, 20, 0, 0)


def _edit_sheet(stream, old, new):
    out = io.BytesIO()
    with zipfile.ZipFile(stream) as src, zipfile.ZipFile(out, "w") as dst:
        for n in src.namelist():
            data = src.read(n)
            if n == "xl/worksheets/sheet1.xml":
                assert re.search(old, data)
                data = re.sub(old, new, data, count=1)
            dst.writestr(n, data)
    out.seek(0)
    return unifyxl.load_workbook(out).active


def test_columns_without_a_width_use_the_default():
    ws = _edit_sheet(book(two_cell(sp(xfrm=""), a=(1, 0))), rb"<sheetFormatPr[^>]*/>",
                     b'<sheetFormatPr defaultColWidth="10" defaultRowHeight="15"/>'
                     b'<cols><col min="1" max="1" outlineLevel="1"/></cols>')
    assert ws.shapes[0].bounds.left == 52.5


def test_zero_height_default_with_a_visible_row():
    ws = _edit_sheet(book(two_cell(sp(xfrm=""), a=(0, 1))), rb"<sheetFormatPr[^>]*/><sheetData ?(/>|></sheetData>)",
                     b'<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/><sheetData><row r="1" hidden="0"/></sheetData>')
    assert ws.shapes[0].bounds.top == 15


def test_alternate_content_falls_back():
    alt = ('<mc:AlternateContent><mc:Choice xmlns:z="urn:z" Requires="z"><z:new/></mc:Choice>'
           f'<mc:Fallback>{sp(2, "old")}</mc:Fallback></mc:AlternateContent>')
    assert shape(alt).name == "old"


def test_transparency_of_an_unknown_color():
    assert resolve('<a:srgbClr val="FF0000"><a:alpha val="25000"/><a:redMod val="50000"/></a:srgbClr>') == (None, 0.75)


def test_converting_warns_about_added_charts():
    wb = unifyxl.new_workbook()
    wb.active.openpyxl_worksheet.add_chart(BarChart(), "B2")
    with pytest.warns(unifyxl.ShapeLossWarning):
        wb.convert("xlsx")


def test_rotation_and_flip():
    s = shape(sp(xfrm='<a:xfrm rot="2700000" flipH="1"><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm>'))
    assert (s.rotation, s.flip_horizontal, s.flip_vertical) == (45, True, False)


@pytest.mark.parametrize("clr, expected", [
    ('<a:srgbClr val="ff8000"/>', ("FF8000", None, 0.0)),
    ('<a:prstClr val="ltGrey"/>', ("D3D3D3", None, 0.0)),
    ('<a:sysClr val="window" lastClr="FFFFFF"/>', ("FFFFFF", None, 0.0)),
    ('<a:hslClr hue="0" sat="100000" lum="50000"/>', ("FF0000", None, 0.0)),
    ('<a:schemeClr val="accent1"/>', ("4F81BD", ThemeColor.ACCENT1, 0.0)),
    ('<a:schemeClr val="bg1"/>', ("FFFFFF", ThemeColor.LIGHT1, 0.0)),
    ('<a:schemeClr val="tx1"/>', ("000000", ThemeColor.DARK1, 0.0)),
    ('<a:schemeClr val="bg1"><a:lumMod val="75000"/></a:schemeClr>', ("BFBFBF", ThemeColor.LIGHT1, -0.25)),
    ('<a:schemeClr val="tx1"><a:lumMod val="50000"/><a:lumOff val="50000"/></a:schemeClr>',
     ("808080", ThemeColor.DARK1, 0.5)),
    ('<a:srgbClr val="808080"><a:lumMod val="50000"/></a:srgbClr>', ("404040", None, 0.0)),
    ('<a:srgbClr val="00FF00"><a:inv/></a:srgbClr>', ("FF00FF", None, 0.0)),
])
def test_fill_colors(clr, expected):
    color, transparency = resolve(clr)
    assert color.rgb == expected[0] and color.theme is expected[1] and transparency == 0
    assert color.tint == pytest.approx(expected[2])


def test_tinted_theme_color_equals_the_cell_color():
    wb = unifyxl.load_workbook(book(two_cell(sp(fill=solid(
        '<a:schemeClr val="accent1"><a:lumMod val="40000"/><a:lumOff val="60000"/></a:schemeClr>')))))
    assert wb.active.shapes[0].fill.color == wb.theme_color(ThemeColor.ACCENT1, 0.6)


def test_unknown_color_is_none_not_a_guess():
    for bad in ('<a:srgbClr val="FF0000"><a:satMod val="x"/></a:srgbClr>', '<a:schemeClr val="nope"/>',
                '<a:srgbClr val="FF0000"><a:gamma/></a:srgbClr>'):
        assert resolve(bad) == (None, 0.0)


def test_transparency():
    assert shape(sp(fill=solid('<a:srgbClr val="FF0000"><a:alpha val="25000"/></a:srgbClr>'))).fill.transparency == 0.75


@pytest.mark.parametrize("xml, kind", [
    ("<a:noFill/>", FillKind.NONE), ("<a:gradFill/>", FillKind.GRADIENT),
    ("<a:blipFill/>", FillKind.PICTURE), ("<a:pattFill/>", FillKind.PATTERN),
])
def test_other_fills(xml, kind):
    assert shape(sp(fill=xml)).fill == ShapeFill(kind)


def test_style_fill_and_line():
    s = shape(sp(style=STYLE))
    assert s.fill.color.rgb == "4F81BD" and s.fill.color.theme is ThemeColor.ACCENT1
    assert s.line.width == 2.0 and s.line.fill.kind is FillKind.SOLID
    assert shape(sp(style=STYLE, fill="<a:noFill/>")).fill == ShapeFill()
    assert shape(sp()).fill == ShapeFill()


def test_line():
    ln = shape(sp(ln='<a:ln w="25400">' + solid('<a:srgbClr val="FF0000"/>') + '<a:prstDash val="dash"/></a:ln>')).line
    assert (ln.width, ln.dash, ln.fill.color.rgb) == (2.0, LineDash.DASH, "FF0000")
    # only the width is overridden: the paint still comes from the style
    assert shape(sp(style=STYLE, ln='<a:ln w="12700"/>')).line.fill.kind is FillKind.SOLID


def test_text():
    body = ('<a:p><a:pPr algn="ctr"/><a:r><a:rPr b="1" sz="1200" u="sng">' + solid('<a:srgbClr val="FF0000"/>')
            + '<a:latin typeface="Arial"/></a:rPr><a:t>bold</a:t></a:r><a:br/><a:r><a:t>日本語</a:t></a:r></a:p>'
            '<a:p><a:r><a:t>second</a:t></a:r></a:p>')
    s = shape(sp(body=body))
    assert s.text == "bold\n日本語\nsecond"
    first, second = s.paragraphs
    assert first.alignment is TextAlignment.CENTER and second.alignment is None
    run = first.runs[0]
    assert (run.bold, run.italic, run.size, run.underline, run.font_name, run.color.rgb) == (
        True, None, 12, True, "Arial", "FF0000")


def test_alternate_content():
    choice = two_cell(sp(2, "choice"))
    found = shapes(f'<mc:AlternateContent><mc:Choice Requires="a14">{choice}</mc:Choice>'
                   f'<mc:Fallback>{two_cell(sp(2, "fallback"))}</mc:Fallback></mc:AlternateContent>')
    assert [s.name for s in found] == ["choice"]
    inner = shape(f'<mc:AlternateContent><mc:Choice Requires="a14">{sp(2, "x")}</mc:Choice><mc:Fallback/></mc:AlternateContent>')
    assert inner.name == "x"


def test_xlsxwriter_file():
    out = io.BytesIO()
    wb = xlsxwriter.Workbook(out)
    ws = wb.add_worksheet()
    ws.set_column("A:A", 20)
    ws.insert_textbox("B2", "hello\nworld", {
        "width": 160, "height": 80, "fill": {"color": "#FFCC00"}, "line": {"color": "#0000FF", "width": 1.5}})
    wb.close()
    out.seek(0)
    (s,) = unifyxl.load_workbook(out).active.shapes
    assert s.kind is ShapeKind.TEXT_BOX and s.text == "hello\nworld"
    assert s.fill.color.rgb == "FFCC00" and s.line.fill.color.rgb == "0000FF" and s.line.width == 1.5
    # XlsxWriter works out positions in pixels on its own
    assert s.bounds == s.worksheet._anchor_bounds(s.anchor)
    assert (s.bounds.width, s.bounds.height) == (120, 60)


@pytest.mark.parametrize("bad", [
    lambda: AnchorPoint(0, 1), lambda: AnchorPoint(1, 16385), lambda: OneCellAnchor(AnchorPoint(1, 1), -1, 1),
    lambda: ShapeFill(FillKind.NONE, unifyxl.Color("FF0000")), lambda: ShapeFill(transparency=2),
    lambda: AbsoluteAnchor(float("nan"), 0, 1, 1),
])
def test_invalid_values(bad):
    with pytest.raises(ValueError):
        bad()


def test_converting_warns():
    wb = unifyxl.load_workbook(book(two_cell(sp())))
    with pytest.warns(unifyxl.ShapeLossWarning, match="1 on 'Sheet'"):
        wb.convert("xls")
    with pytest.warns(unifyxl.ShapeLossWarning):
        wb.save(io.BytesIO(), format="xls")


def test_saving_without_shapes_does_not_warn():
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        unifyxl.new_workbook().save(io.BytesIO())
        unifyxl.new_workbook().convert("xls")


def test_saving_warns(tmp_path):
    control = sp(nv="").replace("/><xdr:cNvSpPr", '><a:extLst><a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}">'
                                '<a14:compatExt spid="_x0000_s1025"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvSpPr')
    wb = unifyxl.load_workbook(book(two_cell(control)))
    target = tmp_path / "out.xlsx"
    with warnings.catch_warnings():
        warnings.simplefilter("error", unifyxl.ShapeLossWarning)
        with pytest.raises(unifyxl.ShapeLossWarning):
            wb.save(target)
    assert not target.exists()


def test_type_hints_resolve():
    assert typing.get_type_hints(unifyxl.Worksheet.shapes.fget)["return"] == tuple[unifyxl.Shape, ...]
