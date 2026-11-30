import io
import zipfile

import pytest
import test_shapes_save as saving
from openpyxl.chart import BarChart
from openpyxl.drawing.fill import (
    GradientFillProperties,
    PatternFillProperties,
    RelativeRect,
)
from openpyxl.drawing.geometry import Shape3D, Transform2D
from openpyxl.drawing.line import LineProperties
from shapes_util import STYLE, book, point, solid, sp, two_cell
from test_shapes_save import IMAGE, XDR, drawing, load, pic

import unifyxl
from unifyxl import (
    AbsoluteAnchor,
    AnchorPoint,
    CellRange,
    Color,
    FillKind,
    LineDash,
    OneCellAnchor,
    Placement,
    ShapeBounds,
    ShapeFill,
    ShapeKind,
    ShapeLine,
    TextAlignment,
    TextParagraph,
    TextRun,
    ThemeColor,
    TwoCellAnchor,
)

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def again(wb):
    # looked up on the module so that the output can also be validated elsewhere
    return load(saving.save(wb))


def one(wb):
    (s,) = wb.active.shapes
    return s


GROUP = ('<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="4" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr>'
         '<a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/><a:chOff x="0" y="0"/>'
         '<a:chExt cx="1270000" cy="1270000"/></a:xfrm></xdr:grpSpPr>' + sp(5, "one") + sp(6, "two") + "</xdr:grpSp>")


# ---------------------------------------------------------------- create
def test_add_shape_to_a_new_workbook():
    wb = unifyxl.new_workbook()
    s = wb.active.add_shape("B2:C4", "roundRect", text="a & b\n日本語", fill=ShapeFill.solid("FF0000", 0.25),
                            line=ShapeLine(ShapeFill.solid("0000FF"), 2.5, LineDash.DASH), name="Box")
    assert wb.active.shapes == (s,)
    for got in (s, one(again(wb)), one(again(again(wb)))):
        assert (got.kind, got.name, got.geometry, got.text) == (ShapeKind.SHAPE, "Box", "roundRect", "a & b\n日本語")
        assert got.anchor == TwoCellAnchor(AnchorPoint(2, 2), AnchorPoint(5, 4))
        assert got.bounds == ShapeBounds(48, 15, 96, 45)
        assert got.fill == ShapeFill.solid("FF0000", 0.25)
        assert got.line == ShapeLine(ShapeFill.solid("0000FF"), 2.5, LineDash.DASH)


def test_default_look():
    wb = unifyxl.new_workbook()
    ws = wb.active
    ws.add_shape("A1")
    ws.add_text_box("C1:D2", "hi")
    ws.add_connector("A5:B6", flip_vertical=True)
    s, t, c = again(wb).active.shapes
    assert s.fill.color.theme is ThemeColor.ACCENT1 and s.line.width == 2 and s.text == ""
    assert t.kind is ShapeKind.TEXT_BOX and t.text == "hi" and t.fill.color.theme is ThemeColor.LIGHT1
    assert c.kind is ShapeKind.CONNECTOR and c.flip_vertical and not c.flip_horizontal
    assert c.line.fill.color.rgb == "4A7EBB"  # accent 1, as the theme shades it
    assert len({x.id for x in (s, t, c)}) == 3 and [x.name for x in (s, t, c)] == ["Shape 1", "TextBox 2", "Connector 3"]


@pytest.mark.parametrize("anchor", [
    TwoCellAnchor(AnchorPoint(2, 2, 1.5, 2.5), AnchorPoint(4, 4, 3, 4), Placement.FREE),
    OneCellAnchor(AnchorPoint(3, 3), 100, 50), AbsoluteAnchor(10, 20, 30, 40),
])
def test_anchor_kinds(anchor):
    wb = unifyxl.new_workbook()
    s = wb.active.add_shape(anchor)
    assert s.anchor == anchor and one(again(wb)).anchor == anchor
    for other in (OneCellAnchor(AnchorPoint(1, 1), 5, 6), AbsoluteAnchor(1, 2, 3, 4), CellRange.parse("A1:B2"), "C3"):
        s.anchor = other
        assert one(again(wb)).bounds == s.bounds and one(again(wb)).anchor == s.anchor
    assert s.anchor == TwoCellAnchor(AnchorPoint(3, 3), AnchorPoint(4, 4))


def test_anchor_at_the_sheet_edge():
    s = unifyxl.new_workbook().active.add_shape("XFD1048576")
    assert s.anchor.end == AnchorPoint(1048576, 16384, 15, 48)
    assert (s.bounds.width, s.bounds.height) == (48, 15)


@pytest.mark.parametrize("kw", [
    dict(anchor="nope"), dict(anchor="A1", geometry="nope"), dict(anchor="A1", text="\x00"),
    dict(anchor="A1", fill=ShapeFill(FillKind.GRADIENT)), dict(anchor="A1", fill=ShapeFill(FillKind.SOLID)),
    dict(anchor="A1", line=ShapeLine(ShapeFill(FillKind.PATTERN))), dict(anchor="A1", name="\x01"),
])
def test_invalid_input_adds_nothing(kw):
    ws = unifyxl.new_workbook().active
    with pytest.raises(ValueError):
        ws.add_shape(**kw)
    assert ws.shapes == ()


def test_add_next_to_loaded_content():
    wb = load(book(two_cell(sp(2, "A")), two_cell(pic(9)), **IMAGE))
    wb.active.openpyxl_worksheet.add_chart(BarChart(), "H2")
    wb.active.add_shape("A1", name="new")
    assert [s.name for s in again(wb).active.shapes] == ["A", "Pic", "new", "Chart 1"]
    ws2 = wb.create_sheet("other")
    ws2.add_text_box("A1", "x")
    assert again(wb)["other"].shapes[0].text == "x"


def test_xls_is_not_supported():
    ws = unifyxl.new_workbook("xls").active
    for call in (lambda: ws.add_shape("A1"), lambda: ws.add_text_box("A1"), lambda: ws.add_connector("A1"),
                 lambda: ws.remove_shape(None)):
        with pytest.raises(unifyxl.UnsupportedFeatureError):
            call()


# ---------------------------------------------------------------- edit
def test_edit_names_and_flags():
    wb = load(book(two_cell(sp(2, "A", nv='descr="old"'))))
    s = one(wb)
    s.name, s.description, s.hidden = 'x "<&>', "line\nbreak", True
    got = one(again(wb))
    assert (got.name, got.description, got.hidden) == ('x "<&>', "line\nbreak", True)
    got.description, got.hidden = "", False
    got = one(again(got.worksheet.workbook))
    assert (got.description, got.hidden) == ("", False)


@pytest.mark.parametrize("color", [
    Color("123456"), Color.theme_color(ThemeColor.ACCENT2), Color.theme_color(ThemeColor.LIGHT1, -0.15),
    Color.theme_color(ThemeColor.DARK2, 0.4), Color.theme_color(ThemeColor.ACCENT3, 0.7999816888943144),
])
def test_fill_colors_round_trip(color):
    wb = load(book(two_cell(sp(style=STYLE, fill="<a:gradFill/>"))))
    one(wb).fill = ShapeFill.solid(color)
    got = one(again(wb)).fill
    assert got.kind is FillKind.SOLID and got.color.rgb == color.rgb and got.color.theme is color.theme
    assert got.color.tint == pytest.approx(color.tint, abs=1e-5)


def test_remove_fill_and_line():
    wb = load(book(two_cell(sp(style=STYLE))))
    s = one(wb)
    s.fill, s.line = ShapeFill.none(), s.line.replace(fill=ShapeFill.none())
    got = one(again(wb))
    assert got.fill.kind is FillKind.NONE and got.line.fill.kind is FillKind.NONE


def test_line_keeps_arrow_heads():
    wb = load(book(two_cell(sp(ln="<a:ln>" + solid('<a:srgbClr val="FF0000"/>')
                               + '<a:prstDash val="dot"/><a:round/><a:tailEnd type="arrow"/></a:ln>'))))
    s = one(wb)
    s.line = s.line.replace(width=3)
    got = one(again(wb))
    assert got.line.width == 3 and got.line.dash is LineDash.DOT
    assert [c.tag.rpartition("}")[2] for c in got.element.find(f"{XDR}spPr")[-1]] == [
        "solidFill", "prstDash", "round", "tailEnd"]


def test_text_keeps_formatting_and_drops_the_link():
    body = ('<a:p><a:pPr algn="r"/><a:r><a:rPr b="1" sz="1400"/><a:t>old</a:t></a:r></a:p><a:p/>')
    wb = load(book(two_cell(sp(body=body, attrs='textlink="Sheet!$A$1"'))))
    s = one(wb)
    s.text = "new\n\nlast"
    got = one(again(wb))
    assert got.text == "new\n\nlast" and got.text_link is None
    assert all(p.alignment is TextAlignment.RIGHT for p in got.paragraphs)
    assert got.paragraphs[2].runs[0].bold and got.paragraphs[2].runs[0].size == 14
    got.text = ""
    got.text = "again"
    assert got.paragraphs[0].runs[0].bold
    assert one(again(got.worksheet.workbook)).text == "again"


def test_paragraphs_round_trip():
    wb = load(book(two_cell(sp())))
    value = (TextParagraph((TextRun("a", "Arial", 12, True, False, True, Color("FF0000")), TextRun("b")),
                           TextAlignment.CENTER), TextParagraph(), TextParagraph((TextRun("  x "),)))
    one(wb).paragraphs = value
    assert one(again(wb)).paragraphs == value
    one(wb).paragraphs = [TextParagraph((TextRun("a\nb"),))]
    assert one(again(wb)).text == "a\nb"
    for bad in ([TextParagraph((TextRun("\x02"),))], [TextParagraph((TextRun("a", size=0),))]):
        with pytest.raises(ValueError):
            one(wb).paragraphs = bad
    assert one(wb).text == "a\nb"


def test_move_keeps_the_rest():
    wb = load(book(two_cell(sp(2, "A", style=STYLE, body="<a:p><a:r><a:t>t</a:t></a:r></a:p>"))))
    one(wb).anchor = "B2:C3"
    got = one(again(wb))
    assert got.bounds == ShapeBounds(48, 15, 96, 30) and got.text == "t"


def test_rotation():
    wb = unifyxl.new_workbook()
    s = wb.active.add_shape(AbsoluteAnchor(100, 100, 200, 100))
    s.rotation = 30
    assert s.bounds == ShapeBounds(100, 100, 200, 100) and s.anchor == AbsoluteAnchor(100, 100, 200, 100)
    s.rotation = 90
    # Excel anchors a shape on its side by the rectangle it covers
    assert s.bounds == ShapeBounds(100, 100, 200, 100) and s.anchor == AbsoluteAnchor(150, 50, 100, 200)
    assert one(again(wb)).rotation == 90
    s.anchor = AbsoluteAnchor(50, 0, 50, 100)
    assert s.bounds == ShapeBounds(25, 25, 100, 50)
    s.rotation = -45
    assert s.rotation == 315
    s.rotation = 0
    assert s.bounds == ShapeBounds(25, 25, 100, 50) and s.anchor == AbsoluteAnchor(25, 25, 100, 50)


def test_rotation_finds_cells():
    wb = unifyxl.new_workbook()
    s = wb.active.add_shape("D10:G11")  # 192 x 30 pt
    s.rotation = 90
    b = s.worksheet._anchor_bounds(s.anchor)
    assert (b.left, b.top, b.width, b.height) == pytest.approx((225, 54, 30, 192))


def test_groups():
    wb = load(book(two_cell(GROUP)))
    g = one(wb)
    first, second = g.shapes
    first.text, first.fill = "in", ShapeFill.solid("00FF00")
    g.fill = ShapeFill.solid("0000FF")
    g.anchor = "B2:C3"
    with pytest.raises(ValueError):
        first.anchor = "A1"
    with pytest.raises(ValueError):
        g.line = ShapeLine()
    with pytest.raises(ValueError):
        g.text = "x"
    wb.active.remove_shape(second)
    with pytest.raises(ValueError):
        wb.active.remove_shape(first)
    got = one(again(wb))
    (member,) = got.shapes
    assert member.text == "in" and member.fill.color.rgb == "00FF00" and got.bounds == ShapeBounds(48, 15, 96, 30)
    # the member is scaled with the group
    assert member.bounds.left == pytest.approx(48 + 10 * 0.96)


def test_remove():
    wb = load(book(two_cell(sp(2, "A")), two_cell(pic(9)), two_cell(sp(3, "B")), **IMAGE))
    ws = wb.active
    a, p, b = ws.shapes
    ws.remove_shape(p)
    assert ws.openpyxl_worksheet._images == []
    ws.remove_shape(a)
    with pytest.raises(ValueError):
        ws.remove_shape(a)
    assert [s.name for s in again(wb).active.shapes] == ["B"]
    ws.remove_shape(b)
    assert again(wb).active.shapes == ()
    with pytest.raises(ValueError):
        unifyxl.new_workbook().active.remove_shape(b)


def test_remove_from_alternate_content():
    alt = ('<mc:AlternateContent><mc:Choice Requires="a14">' + two_cell(sp(2, "A"))
           + "</mc:Choice><mc:Fallback/></mc:AlternateContent>")
    wb = load(book(alt, two_cell(sp(3, "B"))))
    wb.active.remove_shape(wb.active.shapes[0])
    assert [s.name for s in again(wb).active.shapes] == ["B"]


def test_pictures_and_charts():
    wb = load(book(two_cell(sp(2, "A")), two_cell(pic(9)), **IMAGE))
    wb.active.openpyxl_worksheet.add_chart(BarChart(), "H2")
    wb = again(wb)
    _, p, c = wb.active.shapes
    p.anchor, c.anchor = "B2:C3", OneCellAnchor(AnchorPoint(20, 2), 300, 200)
    p.name, c.name, c.description = "photo", "graph", "alt"
    p.line = ShapeLine(ShapeFill.solid("FF0000"), 1)
    for bad in (lambda: setattr(c, "fill", ShapeFill.none()), lambda: setattr(c, "rotation", 1),
                lambda: setattr(p, "text", "x"), lambda: setattr(c, "line", ShapeLine())):
        with pytest.raises(ValueError):
            bad()
    _, p, c = again(wb).active.shapes
    assert (p.name, c.name, c.description) == ("photo", "graph", "alt")
    assert p.line.fill.color.rgb == "FF0000" and 'l="10000"' in drawing(saving.save(wb))
    assert p.anchor == TwoCellAnchor(AnchorPoint(2, 2), AnchorPoint(4, 4))
    assert c.anchor == OneCellAnchor(AnchorPoint(20, 2), 300, 200)
    # still movable through openpyxl afterwards
    wb.active.openpyxl_worksheet._images[0].anchor = "J9"
    assert again(wb).active.shapes[1].anchor.start == AnchorPoint(9, 10)


def test_picture_edited_on_both_sides():
    for order in (0, 1):
        wb = load(book(two_cell(pic(9)), **IMAGE))
        img = wb.active.openpyxl_worksheet._images[0]
        s = one(wb)
        for step in (order, 1 - order):
            if step == 0:
                img.anchor.pic.blipFill.srcRect = RelativeRect(l=40000)
                img.anchor.pic.nvPicPr.cNvPr.descr = "from openpyxl"
            else:
                s.name, s.fill, s.rotation = "renamed", ShapeFill.solid("FF0000"), 30
        got = one(again(wb))
        assert (got.name, got.description, got.rotation) == ("renamed", "from openpyxl", 30)
        assert got.fill.color.rgb == "FF0000" and 'l="40000"' in drawing(saving.save(wb))


@pytest.mark.parametrize("change", [dict(rotation=30), dict(anchor="C3:D4")])
def test_change_right_after_moving_through_openpyxl(change):
    wb = load(book(two_cell(pic(9)), **IMAGE))
    wb.active.openpyxl_worksheet._images[0].anchor = "J20"
    s = one(wb)
    setattr(s, *next(iter(change.items())))
    got = one(again(wb))
    assert len(got.element.findall(f"{XDR}spPr/{A}xfrm")) == 1
    assert got.rotation == s.rotation and got.anchor == s.anchor


def filled(fill):
    return pic(9).replace("</a:prstGeom></xdr:spPr>", f"</a:prstGeom>{fill}</xdr:spPr>")


@pytest.mark.parametrize("remove", [False, True])
def test_gradient_stops_edited_through_openpyxl(remove):
    grad = "<a:gradFill><a:gsLst>" + "".join(
        f'<a:gs pos="{p}"><a:srgbClr val="{c}"/></a:gs>' for p, c in ((0, "FF0000"), (50000, "00FFFF"), (100000, "0000FF"))
    ) + "</a:gsLst></a:gradFill>"
    wb = load(book(two_cell(filled(grad)), **IMAGE))
    stops = wb.active.openpyxl_worksheet._images[0].anchor.pic.spPr.gradFill.gsLst
    if remove:
        del stops[1]
    else:
        stops[1].srgbClr = "00FF00"
    one(wb).name = "renamed"
    got = one(again(wb))
    colors = [e.get("val") for e in got.element.iter(f"{A}srgbClr")]
    assert colors == (["FF0000", "0000FF"] if remove else ["FF0000", "00FF00", "0000FF"]) and got.name == "renamed"


@pytest.mark.parametrize("ours_first", [False, True])
@pytest.mark.parametrize("ours", [ShapeFill.solid(Color.theme_color(4)), ShapeFill.none()])
def test_same_fill_edited_on_both_sides(ours_first, ours):
    wb = load(book(two_cell(filled(solid('<a:srgbClr val="FF0000"/>'))), **IMAGE))
    img = wb.active.openpyxl_worksheet._images[0]
    if ours_first:
        one(wb).fill = ours
    img.anchor.pic.spPr.solidFill.srgbClr = "00FF00"
    if not ours_first:
        one(wb).fill = ours
    got = one(again(wb))
    fills = [c for c in got.element.find(f"{XDR}spPr") if c.tag.endswith("Fill")]
    assert len(fills) == 1 and len(fills[0]) == 1 and got.fill.color.rgb == "00FF00"


def test_fill_removed_through_openpyxl():
    wb = load(book(two_cell(filled(solid('<a:srgbClr val="FF0000"/>'))), **IMAGE))
    wb.active.openpyxl_worksheet._images[0].anchor.pic.spPr.solidFill = None
    assert one(again(wb)).fill == ShapeFill()


def test_alternatives_inside_the_line():
    alt = ('<a:ln><mc:AlternateContent><mc:Choice Requires="a14">' + solid('<a:srgbClr val="FF0000"/>')
           + '<a:prstDash val="dot"/></mc:Choice><mc:Fallback/></mc:AlternateContent></a:ln>')
    wb = load(book(two_cell(sp(ln=alt))))
    one(wb).line = ShapeLine(ShapeFill.solid("00FF00"), 1, LineDash.DASH)
    ln = one(again(wb)).element.find(f"{XDR}spPr/{A}ln")
    assert [c.tag.rpartition("}")[2] for c in ln] == ["solidFill", "prstDash"]


def test_alternatives_inside_the_rectangle():
    inner = '<a:off x="127000" y="254000"/><a:ext cx="1270000" cy="635000"/>'
    alt = f'<a:xfrm><mc:AlternateContent><mc:Choice Requires="a14">{inner}</mc:Choice><mc:Fallback/></mc:AlternateContent></a:xfrm>'
    s = one(load(book(two_cell(sp(xfrm=alt)))))
    assert s.bounds == ShapeBounds(10, 20, 100, 50)
    s.rotation = 30
    assert [c.tag.rpartition("}")[2] for c in s.element.find(f"{XDR}spPr")[0]] == ["off", "ext"]


SP_PR = ["xfrm", "custGeom", "prstGeom", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "ln",
         "effectLst", "effectDag", "scene3d", "sp3d", "extLst"]
GEOMETRIES = ['<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>',
              '<a:custGeom><a:avLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst/></a:custGeom>']
SCENE = '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>'
PARTS = ["", solid('<a:srgbClr val="FF0000"/>'), "<a:noFill/>", '<a:ln w="9525"/>', "<a:effectLst/>", SCENE,
         "<a:effectLst/>" + SCENE + '<a:sp3d prstMaterial="matte"/>', '<a:ln w="9525"/><a:effectLst/>']


def _fills(sp_pr, **kw):
    for name in ("noFill", "solidFill", "gradFill", "pattFill"):
        setattr(sp_pr, name, kw.get(name))


EDITS = {
    "solidFill": lambda p: _fills(p, solidFill="00FF00"),
    "noFill": lambda p: _fills(p, noFill=True),
    "gradFill": lambda p: _fills(p, gradFill=GradientFillProperties()),
    "pattFill": lambda p: _fills(p, pattFill=PatternFillProperties(prst="pct5")),
    "no fill": lambda p: _fills(p),
    "ln": lambda p: setattr(p, "ln", LineProperties(w=12700)),
    "no ln": lambda p: setattr(p, "ln", None),
    "xfrm": lambda p: setattr(p, "xfrm", Transform2D(rot=5400000)),
    "sp3d": lambda p: setattr(p, "sp3d", Shape3D(prstMaterial="plastic")),
    "no sp3d": lambda p: setattr(p, "sp3d", None),
    "no scene3d": lambda p: setattr(p, "scene3d", None),
}


@pytest.mark.parametrize("geometry", GEOMETRIES)
@pytest.mark.parametrize("parts", PARTS)
@pytest.mark.parametrize("name", EDITS)
@pytest.mark.parametrize("both", [False, True])
def test_every_picture_edit_through_openpyxl(geometry, parts, name, both):
    before = pic(9).replace(GEOMETRIES[0], geometry + parts)
    wb = load(book(two_cell(before), **IMAGE))
    EDITS[name](wb.active.openpyxl_worksheet._images[0].anchor.pic.spPr)
    if both:
        one(wb).name = "renamed"
    got = one(again(wb))
    tags = [c.tag.removeprefix(A) for c in got.element.find(f"{XDR}spPr")]
    assert tags == sorted(set(tags), key=SP_PR.index)  # in order, and nothing twice
    assert len([t for t in tags if t.endswith("Fill")]) <= 1
    if name.startswith("no "):
        assert {"no fill": ("Fill",), "no ln": ("ln",)}.get(name, (name[3:],))[0] not in "".join(tags)
    else:
        assert name in tags
    assert geometry[3:11] in tags  # custGeom or prstGeom, untouched
    assert ("effectLst" in tags) == ("effectLst" in parts)  # openpyxl does not know it
    assert got.name == ("renamed" if both else "Pic")


@pytest.mark.parametrize("edit, gone, kept", [
    (lambda b: setattr(b, "tile", None), "tile", "srcRect"),
    (lambda b: setattr(b, "srcRect", None), "srcRect", "tile"),
    (lambda b: setattr(b.blip, "alphaModFix", None), "alphaModFix", "tile"),
])
def test_blip_properties_removed_through_openpyxl(edit, gone, kept):
    xml = (pic(9).replace('<a:blip r:embed="rId1"/>', '<a:blip r:embed="rId1"><a:alphaModFix amt="50000"/></a:blip>')
           .replace("<a:stretch><a:fillRect/></a:stretch>", '<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>'))
    wb = load(book(two_cell(xml), **IMAGE))
    edit(wb.active.openpyxl_worksheet._images[0].anchor.pic.blipFill)
    tags = {c.tag.removeprefix(A) for c in one(again(wb)).element.iter()}
    assert gone not in tags and kept in tags


def test_second_save_after_moving_on_both_sides():
    wb = load(book(two_cell(sp(1, "A")), two_cell(pic(9)), **IMAGE))
    wb.active.openpyxl_worksheet._images[0].anchor = "J20"
    s = wb.active.shapes[1]
    s.anchor, s.name = "C3:D4", "renamed"
    first, second, third = (saving.save(wb) for _ in range(3))
    assert drawing(first) == drawing(second) == drawing(third)
    assert 'l="10000"' in drawing(third) and load(third).active.shapes[1].name == "renamed"


def test_alternatives_inside_the_anchor():
    start = point("from", 1, 1)
    alt = (f'<mc:AlternateContent><mc:Choice Requires="a14">{start}</mc:Choice><mc:Fallback>{start}</mc:Fallback>'
           "</mc:AlternateContent>")
    wb = load(book(two_cell(sp()).replace(start, alt)))
    s = one(wb)
    assert s.anchor.start == AnchorPoint(2, 2)
    s.anchor = "C3:D4"
    assert [c.tag.removeprefix(XDR) for c in s._anchor_el] == ["from", "to", "sp", "clientData"]
    assert one(again(wb)).anchor == s.anchor


def test_moving_keeps_the_alternatives_of_the_object():
    alt = f'<mc:AlternateContent><mc:Choice Requires="a14">{sp(2, "x")}</mc:Choice><mc:Fallback>{sp(3, "y")}</mc:Fallback></mc:AlternateContent>'
    wb = load(book(two_cell(alt)))
    one(wb).anchor = "C3:D4"
    assert drawing(saving.save(wb)).count("<xdr:sp ") == 2


def test_alternatives_inside_the_text():
    body = ('<xdr:txBody><mc:AlternateContent><mc:Choice Requires="a14"><a:bodyPr wrap="none"/><a:lstStyle/>'
            '<a:p><a:r><a:rPr b="1"/><a:t>old</a:t></a:r></a:p></mc:Choice><mc:Fallback/></mc:AlternateContent></xdr:txBody>')
    wb = load(book(two_cell(sp().replace("</xdr:sp>", body + "</xdr:sp>"))))
    s = one(wb)
    assert s.text == "old"
    s.text = "new"
    got = one(again(wb))
    assert [c.tag.removeprefix(A) for c in got.element.find(f"{XDR}txBody")] == ["bodyPr", "lstStyle", "p"]
    assert got.text == "new" and got.paragraphs[0].runs[0].bold


def test_fill_removed_through_openpyxl_and_changed_here():
    wb = load(book(two_cell(filled("<a:noFill/>")), **IMAGE))
    one(wb).fill = ShapeFill.solid("0000FF")
    wb.active.openpyxl_worksheet._images[0].anchor.pic.spPr.noFill = False
    assert not [c for c in one(again(wb)).element.find(f"{XDR}spPr") if c.tag.endswith("Fill")]


def test_largest_id():
    wb = load(book(two_cell(sp(4294967295, "A")), two_cell(pic(9)), **IMAGE))
    wb.active.openpyxl_worksheet.add_chart(BarChart(), "H2")
    wb.active.add_shape("A1")
    wb.active.add_shape("A2")
    ids = [s.id for s in again(wb).active.shapes]
    assert len(set(ids)) == 5 and all(i <= 4294967295 for i in ids)


def test_computed_rectangle_must_fit():
    ws = unifyxl.new_workbook().active
    anchor = TwoCellAnchor(AnchorPoint(2, 2, column_offset=-2147483647), AnchorPoint(3, 3))
    with pytest.raises(ValueError):
        ws.add_shape(anchor)
    s = ws.add_shape("A1")
    before = saving.save(ws.workbook)
    with pytest.raises(ValueError):
        s.anchor = anchor
    assert drawing(saving.save(ws.workbook)) == drawing(before)


@pytest.mark.parametrize("offset", [-27273042329600, 27273042316900, -10**30, 10**30])
@pytest.mark.parametrize("content", ["sp", "pic"])
def test_extreme_offsets_in_files(offset, content):
    wb = load(book(two_cell(sp() if content == "sp" else pic(9), a=(1, 1, offset, 0)), **IMAGE))
    assert abs(one(wb).anchor.start.column_offset) <= 2147483648
    one(wb).bounds
    wb.save(io.BytesIO())


def test_edit_undone_through_openpyxl_after_saving():
    wb = load(book(two_cell(filled(solid('<a:srgbClr val="FF0000"/>'))), **IMAGE))
    pic_ = wb.active.openpyxl_worksheet._images[0].anchor.pic
    name = pic_.nvPicPr.cNvPr.name
    s = one(wb)
    s.fill, s.name = ShapeFill.solid("0000FF"), "ours"
    pic_.spPr.solidFill.srgbClr, pic_.nvPicPr.cNvPr.name = "00FF00", "theirs"
    got = one(again(wb))
    assert (got.fill.color.rgb, got.name) == ("00FF00", "theirs")
    assert (s.fill.color.rgb, s.name) == ("00FF00", "theirs")
    pic_.spPr.solidFill.srgbClr, pic_.nvPicPr.cNvPr.name = "FF0000", name
    got = one(again(wb))
    assert (got.fill.color.rgb, got.name) == ("FF0000", name)
    s.fill = ShapeFill.solid("0000FF")  # the latest change
    again(wb)
    assert one(again(wb)).fill.color.rgb == "0000FF"


@pytest.mark.parametrize("part", ["xl/media/", "xl/drawings/", "xl/workbook.xml"])
def test_saving_again_after_a_failure(part, monkeypatch):
    wb = load(book(two_cell(pic(9)), **IMAGE))
    one(wb).name = "renamed"
    wb.active.openpyxl_worksheet._images[0].anchor.pic.nvPicPr.cNvPr.descr = "theirs"
    original = zipfile.ZipFile.writestr

    def fail(self, info, *args, **kw):
        if getattr(info, "filename", info).startswith(part):
            raise OSError("disk full")
        return original(self, info, *args, **kw)

    with monkeypatch.context() as m:
        m.setattr(zipfile.ZipFile, "writestr", fail)
        with pytest.raises(OSError, match="disk full"):
            wb.save(io.BytesIO())
    got = one(again(wb))
    assert (got.name, got.description) == ("renamed", "theirs")


@pytest.mark.parametrize("part", ["xl/media/", "xl/drawings/", "xl/workbook.xml", "close"])
@pytest.mark.parametrize("undo", [False, True])
def test_failed_save_does_not_take_over_changes(part, undo, monkeypatch):
    wb = load(book(two_cell(pic(9)), **IMAGE))
    s = one(wb)
    nv = wb.active.openpyxl_worksheet._images[0].anchor.pic.nvPicPr.cNvPr
    loaded, nv.name = nv.name, "openpyxl"
    if undo:
        s.name = "unifyxl"

    def fail_at(name):
        original = getattr(zipfile.ZipFile, name)

        def fail(self, *args, **kw):
            if name == "close" or getattr(args[0], "filename", args[0]).startswith(part):
                raise OSError("disk full")
            return original(self, *args, **kw)
        return fail

    with monkeypatch.context() as m:
        name = "close" if part == "close" else "writestr"
        m.setattr(zipfile.ZipFile, name, fail_at(name))
        with pytest.raises(OSError, match="disk full"):
            wb.save(io.BytesIO())
    if undo:
        nv.name = loaded
    else:
        s.name = "unifyxl"
    assert one(again(wb)).name == ("unifyxl" if undo else "openpyxl")


def test_position_changed_through_openpyxl():
    wb = load(book(two_cell(pic(9)), **IMAGE))
    s = one(wb)
    wb.active.openpyxl_worksheet._images[0].anchor = "J20"
    assert s.anchor.start == AnchorPoint(20, 10)
    before = s.bounds
    s.rotation = 90
    assert s.bounds == before
    b = one(again(wb)).bounds
    assert (b.left, b.top, b.width, b.height) == pytest.approx((before.left, before.top, before.width, before.height))


def test_rotation_after_a_column_was_widened():
    wb = unifyxl.new_workbook()
    s = wb.active.add_shape("D10:G11")
    wb.active.set_column_width("A", 40)
    center = s.worksheet._anchor_bounds(s.anchor)
    s.rotation = 90
    assert s.bounds.left + s.bounds.width / 2 == pytest.approx(center.left + center.width / 2)


def test_rotation_at_the_sheet_edge_keeps_the_size():
    s = unifyxl.new_workbook().active.add_shape("A1:D2")
    s.rotation = 90
    assert (s.bounds.width, s.bounds.height) == (192, 30)
    before = s.bounds
    s.anchor = s.anchor
    assert s.bounds == before


def test_alternatives_with_several_objects():
    xml = ('<mc:AlternateContent><mc:Choice Requires="a14">' + two_cell(sp(2, "A")) + two_cell(sp(3, "B"))
           + "</mc:Choice><mc:Fallback/></mc:AlternateContent>")
    wb = load(book(xml))
    wb.active.remove_shape(wb.active.shapes[0])
    assert [s.name for s in again(wb).active.shapes] == ["B"]


def test_alternatives_inside_properties():
    xfrm = '<a:xfrm><a:off x="127000" y="254000"/><a:ext cx="1270000" cy="635000"/></a:xfrm>'
    alt = f'<mc:AlternateContent><mc:Choice Requires="a14">{xfrm}</mc:Choice><mc:Fallback>{xfrm}</mc:Fallback></mc:AlternateContent>'
    wb = load(book(two_cell(sp(xfrm=alt))))
    s = one(wb)
    assert s.bounds == ShapeBounds(10, 20, 100, 50)
    s.rotation = 30
    assert [c.tag.rpartition("}")[2] for c in s.element.find(f"{XDR}spPr")] == ["xfrm", "prstGeom"]


@pytest.mark.parametrize("drop", ['<a:chOff x="0" y="0"/>', '<a:chExt cx="1270000" cy="1270000"/>'])
def test_group_with_half_of_its_child_space(drop):
    assert drop in GROUP
    wb = load(book(two_cell(GROUP.replace(drop, ""))))
    one(wb).anchor = "C4:D5"
    again(wb)
    xfrm = one(wb).element.find(f"{XDR}grpSpPr")[0]
    assert [c.tag.rpartition("}")[2] for c in xfrm] == ["off", "ext", "chOff", "chExt"]


def test_huge_offsets_are_rejected():
    with pytest.raises(ValueError):
        AnchorPoint(1, 1, column_offset=1e308)


def test_zero_size_member():
    child = sp(5, "in", xfrm='<a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm>')
    grp = ('<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="4" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr>'
           '<a:xfrm><a:off x="1270000" y="2540000"/><a:ext cx="1270000" cy="1270000"/><a:chOff x="0" y="0"/>'
           f'<a:chExt cx="1270000" cy="1270000"/></a:xfrm></xdr:grpSpPr>{child}</xdr:grpSp>')
    member = one(load(book(two_cell(grp)))).shapes[0]
    member.rotation = 30
    assert member.bounds == ShapeBounds(100, 200, 0, 0)


def test_text_uses_the_first_run():
    body = '<a:p><a:r><a:t>a</a:t></a:r><a:r><a:rPr b="1"/><a:t>b</a:t></a:r></a:p>'
    s = one(load(book(two_cell(sp(body=body)))))
    s.text = "new"
    assert s.paragraphs[0].runs[0].bold is None


def test_removed_shapes_cannot_be_changed():
    wb = load(book(two_cell(GROUP), two_cell(pic(9)), **IMAGE))
    g, p = wb.active.shapes
    member = g.shapes[0]
    other = wb.create_sheet("other").openpyxl_worksheet
    (img,) = wb.active.openpyxl_worksheet._images
    wb.active.openpyxl_worksheet._images.clear()
    other.add_image(img, "J20")
    wb.active.remove_shape(g)
    for s in (g, member, p):
        for change in (dict(name="x"), dict(anchor="C3"), dict(fill=ShapeFill.none()), dict(rotation=90)):
            with pytest.raises(ValueError):
                setattr(s, *next(iter(change.items())))
    assert img.anchor == "J20"


def test_saving_the_same_workbook_repeatedly():
    wb = unifyxl.new_workbook()
    s = wb.active.add_shape("A1")
    for text in ("one", "two"):
        s.text = text
        assert one(again(wb)).text == text


def test_converting_warns():
    wb = unifyxl.new_workbook()
    wb.active.add_shape("A1")
    with pytest.warns(unifyxl.ShapeLossWarning):
        wb.save(io.BytesIO(), format="xls")
