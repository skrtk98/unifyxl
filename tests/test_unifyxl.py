import datetime as dt
import io
import warnings

import openpyxl
import pytest
import xlrd
import xlwt
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH

import unifyxl
from unifyxl import (
    Alignment,
    Border,
    CellRange,
    CellStyle,
    Fill,
    Font,
    FormatLimitError,
    MergedCellError,
    Side,
)

FORMATS = ["xlsx", "xls"]
OTHER = {"xlsx": "xls", "xls": "xlsx"}


def roundtrip(wb, tmp_path, fmt=None):
    fmt = fmt or wb.format
    path = tmp_path / f"out.{fmt}"
    wb.save(path)
    loaded = unifyxl.load_workbook(path)
    assert loaded.format == fmt
    return loaded


RICH_STYLE = CellStyle(
    font=Font(name="Arial", size=14, bold=True, italic=True, underline="double",
              strike=True, color="FF0000", vert_align="superscript"),
    fill=Fill.solid("FFFF00"),
    border=Border(Side("thin", "0000FF"), Side("thick", "00FF00"),
                  Side("dashed", None), Side("double", "800080")),
    alignment=Alignment(horizontal="center", vertical="top", wrap_text=True,
                        indent=0, text_rotation=45),
    number_format="#,##0.00",
)


# ---------------------------------------------------------------- values
@pytest.mark.parametrize("fmt", FORMATS)
def test_values_roundtrip(fmt, tmp_path):
    wb = unifyxl.new_workbook(fmt)
    ws = wb.active
    ws["A1"] = "日本語テキスト"
    ws["B1"] = 42
    ws["C1"] = 3.25
    ws["D1"] = True
    ws["E1"] = False
    ws["A2"] = dt.datetime(2024, 1, 2, 3, 4, 5)
    ws["B2"] = dt.date(2024, 5, 6)
    ws["C2"] = dt.time(12, 30)
    ws.cell(3, 1, "via cell()")
    ws.append([1, None, "x"])

    ws2 = roundtrip(wb, tmp_path).active
    assert ws2.values() == [
        ["日本語テキスト", 42, 3.25, True, False],
        [dt.datetime(2024, 1, 2, 3, 4, 5), dt.datetime(2024, 5, 6), dt.time(12, 30), None, None],
        ["via cell()", None, None, None, None],
        [1, None, "x", None, None],
    ]
    assert type(ws2["B1"].value) is int
    assert ws2["A2"].number_format == "yyyy-mm-dd h:mm:ss"
    assert ws2["B2"].number_format == "yyyy-mm-dd"
    assert ws2["C2"].number_format == "h:mm:ss"


@pytest.mark.parametrize("fmt", FORMATS)
def test_formula_written(fmt, tmp_path):
    wb = unifyxl.new_workbook(fmt)
    ws = wb.active
    ws["A1"] = 2
    ws["A2"] = "=A1*3"
    path = tmp_path / f"f.{fmt}"
    wb.save(path)
    if fmt == "xlsx":
        assert openpyxl.load_workbook(path).active["A2"].value == "=A1*3"
    else:
        # xlwt stores a real FORMULA record (xlrd sees only the cached value)
        sh = xlrd.open_workbook(path).sheet_by_index(0)
        assert sh.cell_type(1, 0) in (xlrd.XL_CELL_TEXT, xlrd.XL_CELL_NUMBER)


def test_bad_formula_for_xls_raises(tmp_path):
    wb = unifyxl.new_workbook("xls")
    wb.active["A1"] = "=SUM(("
    with pytest.raises(ValueError, match="cannot parse formula"):
        wb.save(tmp_path / "x.xls")


@pytest.mark.parametrize("fmt", FORMATS)
def test_unsupported_value_type(fmt):
    ws = unifyxl.new_workbook(fmt).active
    with pytest.raises(TypeError):
        ws["A1"] = object()


# ---------------------------------------------------------------- styles
@pytest.mark.parametrize("fmt", FORMATS)
def test_style_roundtrip_exact(fmt, tmp_path):
    wb = unifyxl.new_workbook(fmt)
    ws = wb.active
    ws["B2"] = 1234.5
    ws["B2"].style = RICH_STYLE
    ws["C3"].fill = Fill("darkGrid", "00FF00", "123456")
    ws["D4"].font = Font(bold=True)  # name/size fall back to the default

    ws2 = roundtrip(wb, tmp_path).active
    assert ws2["B2"].style == RICH_STYLE
    assert ws2["B2"].bg_color.rgb == "FFFF00"
    assert ws2["C3"].fill == Fill("darkGrid", "00FF00", "123456")
    assert ws2["C3"].bg_color is None  # not a solid fill
    f = ws2["D4"].font
    assert f.bold and f.name is not None and f.size is not None
    # untouched cell has the default (unfilled) style
    assert ws2["Z9"].fill == Fill()
    assert ws2["Z9"].value is None


@pytest.mark.parametrize("fmt", FORMATS)
def test_partial_style_setters(fmt):
    ws = unifyxl.new_workbook(fmt).active
    c = ws["A1"]
    c.value = "x"
    c.bg_color = "#00ff00"
    c.font = c.font.replace(bold=True)
    c.number_format = "0%"
    assert c.bg_color.rgb == "00FF00"
    assert c.font.bold
    assert c.number_format == "0%"
    assert c.value == "x"
    c.bg_color = None
    assert c.fill == Fill()


@pytest.mark.parametrize("fmt", FORMATS)
def test_many_colors_and_styles(fmt, tmp_path):
    wb = unifyxl.new_workbook(fmt)
    ws = wb.active
    colors = [f"{i * 4:02X}{(255 - i * 4):02X}80" for i in range(50)]
    for i, color in enumerate(colors, start=1):
        ws.cell(i, 1, i).bg_color = color
    ws2 = roundtrip(wb, tmp_path).active
    assert [ws2.cell(i, 1).bg_color.rgb for i in range(1, 51)] == colors


def test_xls_palette_overflow_uses_nearest(tmp_path):
    wb = unifyxl.new_workbook("xls")
    ws = wb.active
    for i in range(70):
        ws.cell(i + 1, 1).bg_color = f"{i * 3:02X}{i:02X}{i * 2:02X}"
    with pytest.warns(UserWarning, match="56 custom colors"):
        wb.save(tmp_path / "p.xls")
    ws2 = unifyxl.load_workbook(tmp_path / "p.xls").active
    assert all(ws2.cell(i + 1, 1).bg_color is not None for i in range(70))


def test_style_validation():
    with pytest.raises(ValueError):
        Fill("nope")
    with pytest.raises(ValueError):
        Side("wiggly")
    with pytest.raises(ValueError):
        Font(color="12345")
    with pytest.raises(ValueError):
        Alignment(horizontal="middle")
    assert Font(color=(255, 0, 16)).color.rgb == "FF0010"
    assert Font(color="80ff0000").color.rgb == "FF0000"


# ---------------------------------------------------------------- merges
@pytest.mark.parametrize("fmt", FORMATS)
def test_merge_roundtrip(fmt, tmp_path):
    wb = unifyxl.new_workbook(fmt)
    ws = wb.active
    ws["A1"] = "title"
    ws["B1"] = "will be cleared"
    ws.merge_cells("A1:C2")
    ws.merge_cells(CellRange(4, 2, 6, 2))
    assert ws["B1"].value is None
    assert ws["C2"].merged_range == CellRange.parse("A1:C2")
    assert not ws["D1"].is_merged
    with pytest.raises(MergedCellError):
        ws["B2"].value = 1
    with pytest.raises(ValueError, match="overlaps"):
        ws.merge_cells("C2:D3")

    ws2 = roundtrip(wb, tmp_path).active
    assert [str(r) for r in ws2.merged_ranges] == ["A1:C2", "B4:B6"]
    assert ws2["A1"].value == "title"
    assert ws2["B5"].merged_range.coord == "B4:B6"
    ws2.unmerge_cells("A1:C2")
    assert [str(r) for r in ws2.merged_ranges] == ["B4:B6"]
    ws2["B1"] = "ok now"


@pytest.mark.parametrize("fmt", FORMATS)
def test_merged_area_borders_survive(fmt, tmp_path):
    """Borders on the right/bottom edge cells of a merged area must survive
    a save/load cycle (openpyxl alone drops them on load)."""
    wb = unifyxl.new_workbook(fmt)
    ws = wb.active
    ws["A1"] = "boxed"
    ws.merge_cells("A1:C2")
    thick = Side("thick", "FF0000")
    for r, c in CellRange.parse("A1:C2").cells():
        cell = ws.cell(r, c)
        cell.border = Border(
            left=thick if c == 1 else Side(), right=thick if c == 3 else Side(),
            top=thick if r == 1 else Side(), bottom=thick if r == 2 else Side(),
        )
    ws2 = roundtrip(wb, tmp_path).active
    assert ws2["C2"].border.right == thick
    assert ws2["C2"].border.bottom == thick
    assert ws2["B2"].border.bottom == thick
    assert ws2["A1"].border.left == thick


def test_merge_propagates_anchor_borders_consistently():
    results = []
    for fmt in FORMATS:
        ws = unifyxl.new_workbook(fmt).active
        ws["A1"].border = Border.all("thin", "000000")
        ws["B1"].fill = Fill.solid("FF0000")  # non-anchor style is reset
        ws.merge_cells("A1:B2")
        results.append({co: ws[co].border for co in ("B1", "A2", "B2")})
        assert ws["B1"].fill == Fill()
    assert results[0] == results[1]
    assert results[0]["B2"].right == Side("thin", "000000")
    assert results[0]["B2"].bottom == Side("thin", "000000")


# ---------------------------------------------------------------- sheet layout
@pytest.mark.parametrize("fmt", FORMATS)
def test_dimensions_and_freeze(fmt, tmp_path):
    wb = unifyxl.new_workbook(fmt)
    ws = wb.active
    ws["A1"] = 1
    ws.set_column_width("A", 25.5)
    ws.set_column_width(3, 8)
    ws.set_row_height(2, 33)
    ws.freeze_panes = "B3"
    ws2 = roundtrip(wb, tmp_path).active
    assert ws2.get_column_width("A") == pytest.approx(25.5, abs=0.01)
    assert ws2.get_column_width("C") == pytest.approx(8, abs=0.01)
    assert ws2.get_column_width("B") is None
    assert ws2.get_row_height(2) == 33
    assert ws2.get_row_height(1) is None
    assert ws2.freeze_panes == "B3"


def test_xlsx_grouped_column_dims_are_split(tmp_path):
    owb = openpyxl.Workbook()
    ows = owb.active
    ows.column_dimensions.group("A", "D", hidden=False)
    ows.column_dimensions["A"].width = 20
    owb.save(tmp_path / "g.xlsx")
    ws = unifyxl.load_workbook(tmp_path / "g.xlsx").active
    assert ws.get_column_width("C") == 20
    ws.set_column_width("C", 5)
    assert [ws.get_column_width(c) for c in "ABCD"] == [20, 20, 5, 20]
    ws2 = roundtrip(ws.workbook, tmp_path).active
    assert [ws2.get_column_width(c) for c in "ABCD"] == [20, 20, 5, 20]


# ---------------------------------------------------------------- workbook
@pytest.mark.parametrize("fmt", FORMATS)
def test_sheet_management(fmt, tmp_path):
    wb = unifyxl.new_workbook(fmt)
    assert wb.sheetnames == ["Sheet"]
    a = wb.create_sheet("データ")
    wb.create_sheet("First", index=0)
    assert wb.sheetnames == ["First", "Sheet", "データ"]
    with pytest.raises(ValueError):
        wb.create_sheet("sheet")  # case-insensitive duplicate
    with pytest.raises(ValueError):
        wb.create_sheet("bad/name")
    a.title = "Renamed"
    del wb["Sheet"]
    wb.active = a
    a["A1"] = "x"
    wb2 = roundtrip(wb, tmp_path)
    assert wb2.sheetnames == ["First", "Renamed"]
    assert wb2.active.title == "Renamed"
    assert wb2["Renamed"]["A1"].value == "x"


@pytest.mark.parametrize("fmt", FORMATS)
def test_load_from_stream_and_detect(fmt, tmp_path):
    wb = unifyxl.new_workbook(fmt)
    wb.active["A1"] = "stream"
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    assert unifyxl.detect_format(buf) == fmt
    assert unifyxl.load_workbook(buf).active["A1"].value == "stream"
    # wrong extension: content sniffing wins
    wrong = tmp_path / f"misnamed.{OTHER[fmt]}"
    wrong.write_bytes(buf.getvalue())
    assert unifyxl.load_workbook(wrong).format == fmt


def test_not_excel(tmp_path):
    p = tmp_path / "x.xlsx"
    p.write_text("hello")
    with pytest.raises(unifyxl.UnsupportedFormatError):
        unifyxl.load_workbook(p)


def test_iteration_and_ranges():
    ws = unifyxl.new_workbook("xls").active
    assert ws.max_row == 0 and ws.max_column == 0
    ws["B2"] = 1
    ws["C3"] = 2
    assert ws.max_row == 3 and ws.max_column == 3
    assert list(ws.iter_rows(min_row=2, min_col=2, values_only=True)) == [(1, None), (None, 2)]
    block = ws["B2:C3"]
    assert [[c.coordinate for c in row] for row in block] == [["B2", "C2"], ["B3", "C3"]]
    assert ws[3, 3].value == 2


def test_xls_limits():
    ws = unifyxl.new_workbook("xls").active
    with pytest.raises(FormatLimitError):
        ws.cell(65537, 1).value = 1
    with pytest.raises(FormatLimitError):
        ws.cell(1, 257).value = 1


# ---------------------------------------------------------------- conversion
@pytest.mark.parametrize("fmt", FORMATS)
def test_convert_preserves_everything(fmt, tmp_path):
    wb = unifyxl.new_workbook(fmt)
    ws = wb.active
    ws.title = "Report"
    ws["A1"] = "Header"
    ws["A1"].style = RICH_STYLE
    ws.merge_cells("A1:D1")
    for col in "BCD":
        ws[f"{col}1"].border = RICH_STYLE.border
    ws["A2"] = dt.datetime(2020, 2, 29, 13, 0)
    ws["B2"] = 0.125
    ws["B2"].number_format = "0.0%"
    ws.set_column_width("A", 30)
    ws.set_row_height(1, 40)
    ws.freeze_panes = "A2"
    second = wb.create_sheet("Two")
    second["C5"] = "second"
    wb.active = second

    src = roundtrip(wb, tmp_path)  # compare with what is actually on disk
    out = roundtrip(src, tmp_path, OTHER[fmt])
    for name in ("Report", "Two"):
        s, d = src[name], out[name]
        assert d.values() == s.values()
        assert d.merged_ranges == s.merged_ranges
        for r, c in s._stored_cells():
            want = s.cell(r, c).style
            if OTHER[fmt] == "xls":  # xls has no themes: compare the visible colors
                want = want.without_theme()
            assert d.cell(r, c).style == want, (name, r, c)
    assert out["Report"].get_column_width("A") == pytest.approx(30, abs=0.01)
    assert out["Report"].get_row_height(1) == 40
    assert out["Report"].freeze_panes == "A2"
    assert out.active.title == "Two"
    assert out["Report"]["A1"].style == RICH_STYLE


def test_xlsx_to_xls_too_large_raises(tmp_path):
    wb = unifyxl.new_workbook("xlsx")
    wb.active.cell(70000, 1).value = 1
    with pytest.raises(FormatLimitError):
        wb.save(tmp_path / "big.xls")


# ---------------------------------------------------------------- foreign files
def test_reads_openpyxl_theme_and_indexed_colors(tmp_path):
    from openpyxl.styles import Color, PatternFill
    from openpyxl.styles import Font as OFont

    owb = openpyxl.Workbook()
    ows = owb.active
    ows["A1"].fill = PatternFill("solid", fgColor=Color(theme=4))  # accent1
    ows["A2"].fill = PatternFill("solid", fgColor=Color(indexed=2))  # red
    ows["A3"].font = OFont(color=Color(theme=1))  # dk1
    ows["A4"].fill = PatternFill("solid", fgColor=Color(theme=4, tint=0.3999755851924192))
    owb.save(tmp_path / "t.xlsx")
    ws = unifyxl.load_workbook(tmp_path / "t.xlsx").active
    assert ws["A1"].bg_color.rgb == "4F81BD"
    assert ws["A2"].bg_color.rgb == "FF0000"
    assert ws["A3"].font.color.rgb == "000000"
    assert ws["A4"].bg_color.rgb == "95B3D7"  # what Excel shows for accent1 +40%


def test_xlsx_untouched_parts_preserved(tmp_path):
    owb = openpyxl.Workbook()
    ows = owb.active
    ows["A1"] = "keep"
    ows["A1"].comment = openpyxl.comments.Comment("note", "me")
    owb.save(tmp_path / "c.xlsx")
    wb = unifyxl.load_workbook(tmp_path / "c.xlsx")
    wb.active["B1"] = "new"
    wb.save(tmp_path / "c2.xlsx")
    assert openpyxl.load_workbook(tmp_path / "c2.xlsx").active["A1"].comment.text == "note"


def test_xls_output_readable_by_xlrd(tmp_path):
    wb = unifyxl.new_workbook("xls")
    ws = wb.active
    ws["A1"] = "x"
    ws["A1"].style = RICH_STYLE
    ws.merge_cells("A1:B1")
    wb.save(tmp_path / "r.xls")
    book = xlrd.open_workbook(tmp_path / "r.xls", formatting_info=True)
    sh = book.sheet_by_index(0)
    assert sh.merged_cells == [(0, 1, 0, 2)]
    xf = book.xf_list[sh.cell_xf_index(0, 0)]
    assert book.colour_map[xf.background.pattern_colour_index] == (255, 255, 0)
    assert book.font_list[xf.font_index].bold


def test_no_warning_for_normal_save(tmp_path):
    wb = unifyxl.new_workbook("xls")
    wb.active["A1"].style = RICH_STYLE
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        wb.save(tmp_path / "w.xls")


# ---------------------------------------------------------------- review regressions
def _biff_record_ids(path):
    """Record ids of all BIFF records in the first worksheet substream."""
    book = xlrd.open_workbook(path, on_demand=True)
    mem = book.mem
    pos = book._sh_abs_posn[0]
    ids = []
    while pos + 4 <= len(mem):
        rid = int.from_bytes(mem[pos:pos + 2], "little")
        size = int.from_bytes(mem[pos + 2:pos + 4], "little")
        ids.append(rid)
        pos += 4 + size
        if rid == 0x000A:  # EOF
            break
    return ids


def test_xls_formula_is_real_formula_record(tmp_path):
    wb = unifyxl.new_workbook("xls")
    ws = wb.active
    ws["A1"] = "=1+2"
    assert ws["A1"].is_formula
    wb.save(tmp_path / "f.xls")
    assert 0x0006 in _biff_record_ids(tmp_path / "f.xls")  # FORMULA
    wb2 = unifyxl.new_workbook("xls")
    wb2.active["A1"] = "plain"
    wb2.save(tmp_path / "p.xls")
    assert 0x0006 not in _biff_record_ids(tmp_path / "p.xls")


@pytest.mark.parametrize("fmt", FORMATS)
def test_error_cells_roundtrip(fmt, tmp_path):
    wb = unifyxl.new_workbook(fmt)
    wb.active["A1"] = "#DIV/0!"
    path = tmp_path / f"e.{fmt}"
    wb.save(path)
    if fmt == "xls":
        sh = xlrd.open_workbook(path).sheet_by_index(0)
        assert sh.cell_type(0, 0) == xlrd.XL_CELL_ERROR
    ws = unifyxl.load_workbook(path).active
    assert ws["A1"].value == "#DIV/0!"
    # and an xls round trip keeps it an error
    out = roundtrip(ws.workbook, tmp_path, "xls")
    out.save(tmp_path / "e2.xls")
    assert xlrd.open_workbook(tmp_path / "e2.xls").sheet_by_index(0).cell_type(0, 0) == xlrd.XL_CELL_ERROR


def test_text_that_looks_like_formula_stays_text(tmp_path):
    # an xls written by another tool with literal text "=not a formula"
    book = xlwt.Workbook()
    book.add_sheet("S").write(0, 0, "=not a formula")
    book.save(tmp_path / "t.xls")
    wb = unifyxl.load_workbook(tmp_path / "t.xls")
    assert not wb.active["A1"].is_formula
    wb.save(tmp_path / "t2.xls")  # must not try to parse it as a formula
    wb.save(tmp_path / "t2.xlsx")
    ws = unifyxl.load_workbook(tmp_path / "t2.xlsx").active
    assert ws["A1"].value == "=not a formula" and not ws["A1"].is_formula
    assert openpyxl.load_workbook(tmp_path / "t2.xlsx").active["A1"].data_type == "s"


def test_xlsx_text_cell_with_equals_survives_conversion(tmp_path):
    owb = openpyxl.Workbook()
    owb.active["A1"] = "x"
    owb.active["A1"].value = "=1+1"
    owb.active["A1"].data_type = "s"
    owb.save(tmp_path / "s.xlsx")
    wb = unifyxl.load_workbook(tmp_path / "s.xlsx")
    out = roundtrip(roundtrip(wb, tmp_path, "xls"), tmp_path, "xlsx")
    assert out.active["A1"].value == "=1+1"
    assert not out.active["A1"].is_formula


@pytest.mark.parametrize("bad", [(1.5, 1), (0, 1), (True, 1), (1, 16385), (1_048_577, 1)])
def test_invalid_coordinates_rejected(bad):
    ws = unifyxl.new_workbook("xlsx").active
    with pytest.raises(ValueError):
        ws.cell(*bad)


def test_invalid_coordinates_rejected_elsewhere():
    ws = unifyxl.new_workbook("xlsx").active
    with pytest.raises(ValueError):
        ws["XFE1"]
    with pytest.raises(ValueError):
        ws.set_row_height(0, 20)
    with pytest.raises(ValueError):
        ws.set_column_width("XFE", 20)


@pytest.mark.parametrize("fmt", FORMATS)
def test_timedelta_and_microseconds(fmt, tmp_path):
    wb = unifyxl.new_workbook(fmt)
    ws = wb.active
    ws["A1"] = dt.timedelta(days=1, hours=12)
    ws["A2"] = dt.datetime(2024, 1, 1, 12, 30, 0, 123000)
    ws2 = roundtrip(wb, tmp_path).active
    assert ws2["A1"].value == dt.timedelta(days=1, hours=12)
    assert ws2["A2"].value == dt.datetime(2024, 1, 1, 12, 30, 0, 123000)


def test_elapsed_time_xlsx_to_xls(tmp_path):
    wb = unifyxl.new_workbook("xlsx")
    wb.active["A1"] = 1.5
    wb.active["A1"].number_format = "[h]:mm:ss"
    src = roundtrip(wb, tmp_path)
    assert src.active["A1"].value == dt.timedelta(days=1.5)
    out = roundtrip(src, tmp_path, "xls")
    assert out.active["A1"].value == dt.timedelta(days=1.5)
    assert out.active["A1"].number_format == "[h]:mm:ss"


@pytest.mark.parametrize("fmt", FORMATS)
def test_value_limits_are_consistent(fmt):
    ws = unifyxl.new_workbook(fmt).active
    with pytest.raises(FormatLimitError):
        ws["A1"] = "a" * 32768
    for bad in (float("nan"), float("inf")):
        with pytest.raises(ValueError):
            ws["A1"] = bad


@pytest.mark.parametrize("fmt", FORMATS)
def test_dimensions_outside_used_range_survive_conversion(fmt, tmp_path):
    wb = unifyxl.new_workbook(fmt)
    ws = wb.active
    ws["A1"] = 1
    ws.set_column_width("Z", 30)
    ws.set_row_height(100, 40)
    out = roundtrip(roundtrip(wb, tmp_path), tmp_path, OTHER[fmt]).active
    assert out.get_column_width("Z") == pytest.approx(30, abs=0.01)
    assert out.get_row_height(100) == 40


def test_xls_palette_referenced_by_number_format_is_kept(tmp_path):
    book = xlwt.Workbook()
    book.set_colour_RGB(10, 18, 52, 86)
    st = xlwt.XFStyle()
    st.num_format_str = "[Color3]0"
    book.add_sheet("S").write(0, 0, 5, st)
    book.save(tmp_path / "c.xls")
    wb = unifyxl.load_workbook(tmp_path / "c.xls")
    # use enough new colors to need every free palette slot
    for i in range(60):
        wb.active.cell(i + 2, 1).bg_color = f"{i * 4:02X}0101"
    with pytest.warns(UserWarning):
        wb.save(tmp_path / "c2.xls")
    assert xlrd.open_workbook(tmp_path / "c2.xls", formatting_info=True).colour_map[10] == (18, 52, 86)


def test_xlsx_partial_setter_keeps_unmodelled_formatting(tmp_path):
    from openpyxl.styles import Alignment as OAlignment
    from openpyxl.styles import GradientFill

    owb = openpyxl.Workbook()
    ows = owb.active
    ows["A1"].fill = GradientFill(stop=("FF0000", "0000FF"))
    ows["A1"].alignment = OAlignment(readingOrder=2)
    owb.save(tmp_path / "g.xlsx")
    wb = unifyxl.load_workbook(tmp_path / "g.xlsx")
    wb.active["A1"].number_format = "0.00"
    wb.save(tmp_path / "g2.xlsx")
    c = openpyxl.load_workbook(tmp_path / "g2.xlsx").active["A1"]
    assert c.fill.tagname == "gradientFill"
    assert c.alignment.readingOrder == 2
    assert c.number_format == "0.00"


@pytest.mark.parametrize("fmt", FORMATS)
def test_reload_does_not_invent_borders_on_merged_cells(fmt, tmp_path):
    wb = unifyxl.new_workbook(fmt)
    ws = wb.active
    ws.merge_cells("A1:B2")
    red = Side("thick", "FF0000")
    ws["B2"].border = Border(bottom=red)
    before = {co: ws[co].border for co in ("A1", "B1", "A2", "B2")}
    ws2 = roundtrip(wb, tmp_path).active
    assert {co: ws2[co].border for co in ("A1", "B1", "A2", "B2")} == before
    assert ws2["A1"].border == Border()


def test_merge_absorbs_bottom_right_borders_in_both_formats():
    results = []
    for fmt in FORMATS:
        ws = unifyxl.new_workbook(fmt).active
        ws["B2"].border = Border(right=Side("thick"), bottom=Side("thick"))
        ws.merge_cells("A1:B2")
        results.append({co: ws[co].border for co in ("A1", "B1", "A2", "B2")})
    assert results[0] == results[1]
    assert results[0]["B2"] == Border(right=Side("thick"), bottom=Side("thick"))
    assert results[0]["A1"].right == Side("thick")


def test_xls_too_many_formats(tmp_path):
    wb = unifyxl.new_workbook("xls")
    ws = wb.active
    for i in range(4001):
        ws.cell(i + 1, 1).number_format = f'0.00"{i}"'
    with pytest.raises(FormatLimitError):
        wb.save(tmp_path / "many.xls")


@pytest.mark.parametrize("fmt", FORMATS)
def test_reset_column_width(fmt, tmp_path):
    wb = unifyxl.new_workbook(fmt)
    ws = wb.active
    ws["A1"] = 1
    ws.set_column_width("A", 20)
    ws.set_column_width("A", None)
    assert ws.get_column_width("A") is None
    assert roundtrip(wb, tmp_path).active.get_column_width("A") is None


@pytest.mark.parametrize("fmt", FORMATS)
def test_active_sheet_survives_removing_earlier_sheet(fmt):
    wb = unifyxl.new_workbook(fmt)
    wb.create_sheet("B")
    wb.create_sheet("C")
    wb.active = 1
    del wb[0]
    assert wb.active.title == "B"
    wb.active = 1
    del wb["C"]  # removing the active sheet selects a neighbour
    assert wb.active.title == "B"


def test_palette_overflow_maps_to_nearest_color(tmp_path):
    wb = unifyxl.new_workbook("xls")
    ws = wb.active
    # 56 distinct far-apart colors fill the palette exactly ...
    base = [f"{r:02X}{g:02X}{b:02X}" for r in (0, 85, 170, 255) for g in (0, 85, 170, 255)
            for b in (0, 85, 170, 255)][:56]
    for i, color in enumerate(base, start=1):
        ws.cell(i, 1).bg_color = color
        ws.cell(i, 2).bg_color = color  # used twice: more than the extra color
    # ... so this rarely used one must be replaced by its nearest neighbour 5555FF
    ws.cell(60, 1).bg_color = "5A5AF0"
    with pytest.warns(UserWarning):
        wb.save(tmp_path / "n.xls")
    ws2 = unifyxl.load_workbook(tmp_path / "n.xls").active
    assert [ws2.cell(i, 1).bg_color.rgb for i in range(1, 57)] == base
    assert ws2.cell(60, 1).bg_color.rgb == "5555FF"


# ---------------------------------------------------------------- second review round
def _rewrite_sheet_xml(src, dst, fn):
    import zipfile
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = fn(data)
            zout.writestr(item, data)


def test_merged_styles_restored_when_cells_lack_r_attribute(tmp_path):
    wb = unifyxl.new_workbook("xlsx")
    ws = wb.active
    ws.merge_cells("A1:B2")
    ws["B1"].bg_color = "FF0000"
    ws["A3"] = "x"
    wb.save(tmp_path / "a.xlsx")
    _rewrite_sheet_xml(tmp_path / "a.xlsx", tmp_path / "b.xlsx",
                       lambda d: d.replace(b' r="A3"', b"").replace(b'<row r="3"', b"<row"))
    ws2 = unifyxl.load_workbook(tmp_path / "b.xlsx").active
    assert ws2["A3"].value == "x"
    assert ws2["B1"].bg_color.rgb == "FF0000"
    assert ws2["A1"].border == Border()


@pytest.mark.parametrize("fmt", FORMATS)
@pytest.mark.parametrize("numfmt", ["[h]", "[hh]", "[h]:mm:ss", "[ss].000"])
def test_elapsed_formats_read_as_timedelta(fmt, numfmt, tmp_path):
    wb = unifyxl.new_workbook(fmt)
    ws = wb.active
    ws["A1"] = dt.timedelta(hours=36)
    ws["A1"].number_format = numfmt
    assert roundtrip(wb, tmp_path).active["A1"].value == dt.timedelta(hours=36)


@pytest.mark.parametrize("target", FORMATS)
def test_conversion_keeps_palette_for_number_format_colors(target, tmp_path):
    book = xlwt.Workbook()
    book.set_colour_RGB(10, 18, 52, 86)
    st = xlwt.XFStyle()
    st.num_format_str = "[Color3]0"
    book.add_sheet("S").write(0, 0, 5, st)
    book.save(tmp_path / "c.xls")
    out = roundtrip(unifyxl.load_workbook(tmp_path / "c.xls"), tmp_path, target)
    assert out._get_palette()[2] == (18, 52, 86)
    assert out.active["A1"].number_format == "[Color3]0"
    if target == "xlsx":
        assert openpyxl.load_workbook(tmp_path / "out.xlsx")._colors[10][-6:] == "123456"


def test_default_palettes_agree():
    assert unifyxl.new_workbook("xlsx")._get_palette() == unifyxl.new_workbook("xls")._get_palette()


@pytest.mark.parametrize("fmt", FORMATS)
def test_zero_row_height_rejected(fmt):
    with pytest.raises(ValueError):
        unifyxl.new_workbook(fmt).active.set_row_height(10, 0)


@pytest.mark.parametrize("fmt", FORMATS)
def test_iter_rows_validates_coordinates(fmt):
    ws = unifyxl.new_workbook(fmt).active
    with pytest.raises(ValueError):
        list(ws.iter_rows(min_row=0, max_row=0, max_col=1, values_only=True))


def test_palette_priority_counts_cells_not_formats(tmp_path):
    wb = unifyxl.new_workbook("xls")
    ws = wb.active
    for n in range(1, 56):  # pin 55 slots via number formats
        ws.cell(n, 1).number_format = f"[Color{n}]0"
    for i in range(10):
        ws.cell(i + 1, 2).bg_color = "123456"
    for i, f in enumerate(["0.0", "0.00", "0.000", "0.0000", "0.00000", "0.000000"]):
        c = ws.cell(i + 1, 3)
        c.bg_color = "345678"
        c.number_format = f
    with pytest.warns(UserWarning):
        wb.save(tmp_path / "w.xls")
    ws2 = unifyxl.load_workbook(tmp_path / "w.xls").active
    assert ws2.cell(1, 2).bg_color.rgb == "123456"


# ---------------------------------------------------------------- theme colors
def _themed_xlsx(path, accent1=None):
    """An openpyxl-made xlsx with theme-colored font/fill/border; optionally
    with accent1 of the theme replaced."""
    from openpyxl.styles import Border as OBorder
    from openpyxl.styles import Color as OColor
    from openpyxl.styles import Font as OFont
    from openpyxl.styles import PatternFill
    from openpyxl.styles import Side as OSide

    owb = openpyxl.Workbook()
    ows = owb.active
    ows["A1"] = "x"
    ows["A1"].font = OFont(color=OColor(theme=4, tint=0.4))
    ows["A1"].fill = PatternFill("solid", fgColor=OColor(theme=5, tint=-0.25))
    ows["A1"].border = OBorder(left=OSide("thin", color=OColor(theme=1)))
    owb.save(path)
    if accent1:
        import zipfile
        tmp = path.with_suffix(".tmp")
        path.rename(tmp)
        with zipfile.ZipFile(tmp) as zin, zipfile.ZipFile(path, "w") as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "xl/theme/theme1.xml":
                    data = data.replace(b'<a:srgbClr val="4F81BD"/>', f'<a:srgbClr val="{accent1}"/>'.encode())
                zout.writestr(item, data)
    return path


def test_theme_color_read_as_color_with_reference(tmp_path):
    ws = unifyxl.load_workbook(_themed_xlsx(tmp_path / "t.xlsx")).active
    c = ws["A1"]
    assert isinstance(c.font.color, unifyxl.Color)
    assert c.font.color == unifyxl.Color("95B3D7", theme=4, tint=0.4)
    assert c.bg_color == unifyxl.Color("953735", theme=5, tint=-0.25)
    assert c.border.left.color == unifyxl.Color("000000", theme=1)
    # a theme color is not equal to the plain color that looks the same
    assert c.font.color != unifyxl.Color("95B3D7") and c.font.color != "95B3D7"
    assert c.font.color.without_theme() == unifyxl.Color("95B3D7")


def test_partial_edit_keeps_theme_reference(tmp_path):
    wb = unifyxl.load_workbook(_themed_xlsx(tmp_path / "t.xlsx"))
    c = wb.active["A1"]
    c.font = c.font.replace(bold=True)
    c.border = c.border.replace(top=Side("thin", "FF0000"))
    wb.save(tmp_path / "o.xlsx")
    oc = openpyxl.load_workbook(tmp_path / "o.xlsx").active["A1"]
    assert oc.font.b
    assert (oc.font.color.type, oc.font.color.theme, oc.font.color.tint) == ("theme", 4, 0.4)
    assert (oc.fill.fgColor.type, oc.fill.fgColor.theme, oc.fill.fgColor.tint) == ("theme", 5, -0.25)
    assert (oc.border.left.color.type, oc.border.left.color.theme) == ("theme", 1)
    assert oc.border.top.color.rgb == "FFFF0000"


def test_workbook_theme_color_uses_file_theme(tmp_path):
    wb = unifyxl.load_workbook(_themed_xlsx(tmp_path / "t.xlsx", accent1="112233"))
    assert wb.theme_colors[4] == "112233"
    col = wb.theme_color(4)
    assert col == unifyxl.Color("112233", theme=4)
    wb.active["B1"].bg_color = wb.theme_color(4, 0.5)
    wb.save(tmp_path / "o.xlsx")
    oc = openpyxl.load_workbook(tmp_path / "o.xlsx").active["B1"]
    assert (oc.fill.fgColor.type, oc.fill.fgColor.theme, oc.fill.fgColor.tint) == ("theme", 4, 0.5)
    back = unifyxl.load_workbook(tmp_path / "o.xlsx").active["B1"].bg_color
    assert back == wb.theme_color(4, 0.5)


def test_new_workbook_theme_colors_are_default():
    for fmt in FORMATS:
        wb = unifyxl.new_workbook(fmt)
        assert wb.theme_colors == unifyxl.styles.DEFAULT_THEME_COLORS
        assert wb.theme_color(4) == unifyxl.Color.theme_color(4) == unifyxl.Color("4F81BD", 4)


def test_theme_color_to_xls_becomes_rgb(tmp_path):
    wb = unifyxl.load_workbook(_themed_xlsx(tmp_path / "t.xlsx", accent1="112233"))
    wb.save(tmp_path / "o.xls")
    c = unifyxl.load_workbook(tmp_path / "o.xls").active["A1"]
    # resolved against the file's own theme, not the default one
    assert c.bg_color.rgb == "953735"
    assert c.font.color == unifyxl.Color(unifyxl.styles.apply_tint("112233", 0.4))
    assert c.font.color.theme is None


def test_theme_color_set_on_xls_model_survives_conversion_to_xlsx(tmp_path):
    wb = unifyxl.new_workbook("xls")
    wb.active["A1"].bg_color = wb.theme_color(6, -0.25)
    wb.save(tmp_path / "o.xls")
    assert unifyxl.load_workbook(tmp_path / "o.xls").active["A1"].bg_color == wb.theme_color(6, -0.25).without_theme()
    wb.save(tmp_path / "o.xlsx")
    oc = openpyxl.load_workbook(tmp_path / "o.xlsx").active["A1"]
    assert (oc.fill.fgColor.type, oc.fill.fgColor.theme, oc.fill.fgColor.tint) == ("theme", 6, -0.25)


def test_color_validation_and_immutability():
    import copy
    import pickle

    Color = unifyxl.Color
    assert Color("#4f81bd") == Color("4F81BD") == Color((0x4F, 0x81, 0xBD))
    assert Color("#4f81bd").rgb == "4F81BD" and Color("#4f81bd").theme is None
    assert Color("4F81BD") != "4F81BD"  # never equal to a plain string
    with pytest.raises(TypeError):
        Color(0x4F81BD)
    with pytest.raises(ValueError):
        Color("4F81BD", 12)
    with pytest.raises(ValueError):
        Color("4F81BD", True)
    with pytest.raises(ValueError):
        Color("4F81BD", 4, 1.5)
    with pytest.raises(ValueError):
        Color("4F81BD", None, 0.5)  # tint without theme
    with pytest.raises(ValueError):
        Color.theme_color(-1)
    c = Color.theme_color(4, 0.4)
    assert (c.rgb, c.theme, c.tint) == ("95B3D7", 4, 0.4)
    assert c != Color("95B3D7") and c != Color.theme_color(4, 0.3)
    assert len({c, Color.theme_color(4, 0.4), Color("95B3D7")}) == 2
    with pytest.raises(AttributeError):
        c.theme = 1  # type: ignore[misc]
    p = pickle.loads(pickle.dumps(c))
    assert p == c and p.theme == 4
    assert copy.deepcopy(c) == c
    assert Font(color=c).color is c  # theme reference kept by the style model
    assert Font(color="#ff0000").color == Color("FF0000")
    assert Fill.solid(c).fg_color is c
    assert unifyxl.normalize_color(c) is c


@pytest.mark.parametrize("route", [["xlsx"], ["xls", "xlsx"], ["xls"]])
def test_conversion_keeps_custom_theme(tmp_path, route):
    wb = unifyxl.load_workbook(_themed_xlsx(tmp_path / "t.xlsx", accent1="112233"))
    wb.active["B1"].bg_color = wb.theme_color(4)
    for fmt in route:
        wb = wb.convert(fmt)
    assert wb.theme_colors[4] == "112233"
    assert wb.active["B1"].bg_color.rgb == "112233"
    if route[-1] == "xlsx":
        wb.save(tmp_path / "o.xlsx")
        back = unifyxl.load_workbook(tmp_path / "o.xlsx")
        assert back.theme_colors[4] == "112233"
        c = back.active["B1"].bg_color
        assert c == unifyxl.Color("112233", theme=4)


def test_conversion_of_generated_theme_xml_is_valid(tmp_path):
    # xls has no theme XML of its own: a custom theme is rebuilt from colors
    wb = unifyxl.new_workbook("xls")
    colors = tuple(f"{i:02X}{i:02X}{i:02X}" for i in range(12))
    wb._set_theme(colors, None)
    wb.active["A1"].bg_color = wb.theme_color(7)
    wb.save(tmp_path / "o.xlsx")
    owb = openpyxl.load_workbook(tmp_path / "o.xlsx")
    assert b"<a:srgbClr val=\"070707\"" in owb.loaded_theme or b'val="070707"' in owb.loaded_theme
    assert unifyxl.load_workbook(tmp_path / "o.xlsx").theme_colors == colors


@pytest.mark.parametrize("fmt", FORMATS)
@pytest.mark.parametrize("anchor_theme", [False, True])
def test_merge_restore_respects_theme_reference(fmt, anchor_theme):
    wb = unifyxl.new_workbook(fmt)
    ws = wb.active
    ws.merge_cells("A1:B1")
    themed, plain = wb.theme_color(1), "000000"
    a, b = (themed, plain) if anchor_theme else (plain, themed)
    ws["A1"].border = Border(top=Side("thin", a))
    ws["B1"].border = Border(top=Side("thin", b))
    dst = wb.convert(OTHER[fmt]).convert(fmt) if fmt == "xls" else wb.convert("xls").convert("xlsx")
    for coord, want in (("A1", a), ("B1", b)):
        got = dst.active[coord].border.top.color
        assert got == unifyxl.normalize_color(want), coord


def test_xls_theme_color_equal_to_default_is_kept():
    wb = unifyxl.new_workbook("xls")
    ws = wb.active
    # make the default font color an explicit black, as some xls files have
    wb._default_style = wb._default_style.replace(
        font=wb._default_style.font.replace(color="000000"))
    ws["B1"] = "text"
    ws["B1"].font = ws["B1"].font.replace(color=wb.theme_color(1))
    c = ws["B1"].font.color
    assert c == wb.theme_color(1)


def _xlsx_with_theme_edit(path, fn):
    import zipfile
    _themed_xlsx(path.with_suffix(".src.xlsx"))
    with zipfile.ZipFile(path.with_suffix(".src.xlsx")) as zin, zipfile.ZipFile(path, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/theme/theme1.xml":
                data = fn(data)
            zout.writestr(item, data)
    return path


def test_theme_scrgb_and_hsl_notations(tmp_path):
    def edit(data):
        data = data.replace(b'<a:srgbClr val="4F81BD"/>', b'<a:scrgbClr r="0" g="100000" b="21586"/>')
        return data.replace(b'<a:srgbClr val="C0504D"/>', b'<a:hslClr hue="14400000" sat="100000" lum="50000"/>')
    wb = unifyxl.load_workbook(_xlsx_with_theme_edit(tmp_path / "t.xlsx", edit))
    assert wb.theme_colors[4] == "00FF80"  # linear 0.21586 -> sRGB 0x80
    assert wb.theme_colors[5] == "0000FF"  # hue 240 degrees


def test_theme_unsupported_notation_warns(tmp_path):
    def edit(data):
        return data.replace(b'<a:srgbClr val="4F81BD"/>', b'<a:prstClr val="green"/>')
    with pytest.warns(UserWarning, match="accent1"):
        wb = unifyxl.load_workbook(_xlsx_with_theme_edit(tmp_path / "t.xlsx", edit))
    assert wb.theme_colors[4] == "4F81BD"


_REL = b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'


def _theme_with_texture(data, encoding=None):
    data = data.replace(b'<a:srgbClr val="4F81BD"/>', b'<a:srgbClr val="112233"/>')
    data = data.replace(b"<a:theme ", b"<a:theme " + _REL + b" ", 1)
    data = data.replace(b"<a:bgFillStyleLst>",
                        b'<a:bgFillStyleLst><a:blipFill><a:blip r:embed="rId1"/></a:blipFill>', 1)
    assert b'r:embed="rId1"' in data
    if encoding:
        text = data.decode("utf-8").replace('<?xml version="1.0"?>', f'<?xml version="1.0" encoding="{encoding}"?>', 1)
        assert encoding in text
        data = text.encode(encoding)
    return data


@pytest.mark.parametrize("encoding", [None, "UTF-16"])
def test_theme_with_part_references_is_not_copied(tmp_path, encoding):
    path = _xlsx_with_theme_edit(tmp_path / "t.xlsx", lambda d: _theme_with_texture(d, encoding))
    src = unifyxl.load_workbook(path)
    assert src.theme_colors[4] == "112233"
    for dst in (src.convert("xlsx"), src.convert("xls").convert("xlsx")):
        from unifyxl._xlsx import _has_part_references
        xml = dst.openpyxl_workbook.loaded_theme
        assert xml is not None and not _has_part_references(xml)
        rel_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
        import xml.etree.ElementTree as ET
        assert not any(k.startswith(rel_ns) for el in ET.fromstring(xml).iter() for k in el.attrib)
        assert dst.theme_colors[4] == "112233"


def test_theme_with_unused_rel_namespace_is_copied(tmp_path):
    def edit(data):
        data = data.replace(b"<a:theme ", b"<a:theme " + _REL + b" ", 1)
        return data.replace(b'typeface="Cambria"', b'typeface="MyFont"', 1)
    src = unifyxl.load_workbook(_xlsx_with_theme_edit(tmp_path / "t.xlsx", edit))
    dst = src.convert("xls").convert("xlsx")
    xml = dst.openpyxl_workbook.loaded_theme
    assert b"MyFont" in (xml.encode() if isinstance(xml, str) else xml)


def test_generated_theme_follows_schema_order():
    import xml.etree.ElementTree as ET

    from unifyxl._xlsx import _theme_xml_with_colors
    colors = tuple(f"{i:02X}0000" for i in range(12))
    root = ET.fromstring(_theme_xml_with_colors(colors))
    a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    scheme = root.find(f".//{a}clrScheme")
    assert [c.tag.removeprefix(a) for c in scheme] == [
        "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3",
        "accent4", "accent5", "accent6", "hlink", "folHlink"]
    assert scheme.find(f"{a}dk1")[0].get("val") == "010000"  # theme=1 is dk1
    assert scheme.find(f"{a}lt1")[0].get("val") == "000000"  # theme=0 is lt1


def test_theme_percent_notation_and_transforms(tmp_path):
    def edit(data):
        data = data.replace(b'<a:srgbClr val="4F81BD"/>', b'<a:scrgbClr r="0%" g="100%" b="21.586%"/>')
        data = data.replace(b'<a:srgbClr val="C0504D"/>', b'<a:hslClr hue="14400000" sat="100%" lum="50%"/>')
        return data.replace(b'<a:srgbClr val="9BBB59"/>', b'<a:srgbClr val="9BBB59"><a:lumMod val="50000"/></a:srgbClr>')
    with pytest.warns(UserWarning, match="accent3") as rec:
        wb = unifyxl.load_workbook(_xlsx_with_theme_edit(tmp_path / "t.xlsx", edit))
    assert "accent1" not in str(rec[0].message) and "accent2" not in str(rec[0].message)
    assert wb.theme_colors[4:6] == ("00FF80", "0000FF")


def test_theme_extlst_does_not_warn(tmp_path):
    def edit(data):
        return data.replace(b"</a:clrScheme>", b'<a:extLst><a:ext uri="{X}"/></a:extLst></a:clrScheme>', 1)
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        wb = unifyxl.load_workbook(_xlsx_with_theme_edit(tmp_path / "t.xlsx", edit))
        wb.convert("xls")
    assert wb.theme_colors == unifyxl.styles.DEFAULT_THEME_COLORS


def test_theme_generation_leaves_namespace_registry_alone():
    import xml.etree.ElementTree as ET
    saved = dict(ET._namespace_map)
    try:
        ET.register_namespace("a", "urn:example")
        wb = unifyxl.new_workbook("xls")
        wb._set_theme(tuple("123456" for _ in range(12)), None)
        wb.convert("xlsx")
        assert ET.tostring(ET.Element("{urn:example}x")) == b'<a:x xmlns:a="urn:example" />'
    finally:
        ET._namespace_map.clear()
        ET._namespace_map.update(saved)


@pytest.mark.parametrize("decl", ['encoding="unknown"', 'encoding="Shift_JIS"'])
def test_theme_with_unusable_encoding_falls_back(tmp_path, decl):
    def edit(data):
        out = data.replace(b'<?xml version="1.0"?>', b'<?xml version="1.0" ' + decl.encode() + b"?>", 1)
        assert out != data
        return out
    with pytest.warns(UserWarning, match="unreadable theme"):
        wb = unifyxl.load_workbook(_xlsx_with_theme_edit(tmp_path / "t.xlsx", edit))
    assert wb.active["A1"].value == "x"
    assert wb.theme_colors == unifyxl.styles.DEFAULT_THEME_COLORS
    out = wb.convert("xls").convert("xlsx")  # not copied, nothing breaks
    assert out.theme_colors == unifyxl.styles.DEFAULT_THEME_COLORS


@pytest.mark.parametrize("bad", [
    b'<a:scrgbClr r="' + b"9" * 400 + b'" g="0" b="0"/>',
    b'<a:hslClr hue="' + b"9" * 400 + b'" sat="0" lum="0"/>',
    b"<a:scrgbClr/>",
    b"<a:hslClr/>",
    b'<a:scrgbClr r="NaN%" g="0%" b="0%"/>',
    b'<a:scrgbClr r="Infinity%" g="0%" b="0%"/>',
    b'<a:srgbClr val="12345678"/>',
    b'<a:hslClr hue="' + b"9" * 300 + b'" sat="100000" lum="50000"/>',
    b'<a:hslClr hue="21600000" sat="100000" lum="50000"/>',
])
def test_theme_invalid_color_values_fall_back(tmp_path, bad):
    def edit(data):
        return data.replace(b'<a:srgbClr val="4F81BD"/>', bad)
    with pytest.warns(UserWarning, match="accent1"):
        wb = unifyxl.load_workbook(_xlsx_with_theme_edit(tmp_path / "t.xlsx", edit))
    assert wb.theme_colors[4] == "4F81BD"


@pytest.mark.parametrize("slot", [b"<a:accent1/>", b""])
def test_theme_missing_color_slot_warns(tmp_path, slot):
    def edit(data):
        out = data.replace(b'<a:accent1>\n        <a:srgbClr val="4F81BD"/>\n      </a:accent1>', slot, 1)
        assert out != data
        return out
    with pytest.warns(UserWarning, match="accent1"):
        wb = unifyxl.load_workbook(_xlsx_with_theme_edit(tmp_path / "t.xlsx", edit))
    assert wb.theme_colors[4] == "4F81BD"


def test_xls_format_limit_ignores_theme_only_differences(tmp_path):
    wb = unifyxl.new_workbook("xls")
    ws = wb.active
    n = unifyxl._xls.MAX_CELL_FORMATS // 2 + 10
    for i in range(1, n + 1):
        # the same visible style twice: once as a theme color, once as RGB
        num = f'0.{"0" * (i % 20)}"{i}"'
        ws.cell(i, 1).number_format = num
        ws.cell(i, 1).bg_color = wb.theme_color(4)
        ws.cell(i, 2).number_format = num
        ws.cell(i, 2).bg_color = wb.theme_color(4).without_theme()
    wb.save(tmp_path / "o.xls")  # must not raise FormatLimitError
    back = unifyxl.load_workbook(tmp_path / "o.xls").active
    assert back.cell(n, 1).style == back.cell(n, 2).style


def test_xls_format_limit_counts_formats_after_palette_mapping(tmp_path):
    wb = unifyxl.new_workbook("xls")
    ws = wb.active
    for i in range(unifyxl._xls.MAX_CELL_FORMATS):
        ws.cell(i + 1, 1).bg_color = f"{i + 1:06X}"
    with pytest.warns(UserWarning, match="56 custom colors"):
        wb.save(tmp_path / "o.xls")  # at most 56 colors -> far fewer XFs
    book = xlrd.open_workbook(tmp_path / "o.xls", formatting_info=True)
    assert len(book.xf_list) < 200


@pytest.mark.parametrize("kind", ["rgb", "indexed"])
def test_tint_on_rgb_and_indexed_colors_is_applied(tmp_path, kind):
    from openpyxl.styles import Color as OColor
    from openpyxl.styles import Font as OFont

    owb = openpyxl.Workbook()
    oc = OColor(rgb="FFFF0000", tint=0.5) if kind == "rgb" else OColor(indexed=2, tint=0.5)
    owb.active["A1"].font = OFont(color=oc)
    owb.save(tmp_path / "t.xlsx")
    wb = unifyxl.load_workbook(tmp_path / "t.xlsx")
    c = wb.active["A1"]
    want = unifyxl.Color(unifyxl.styles.apply_tint("FF0000", 0.5))
    assert c.font.color == want
    c.font = c.font.replace(bold=True)  # the visible color must not change
    wb.save(tmp_path / "o.xlsx")
    assert unifyxl.load_workbook(tmp_path / "o.xlsx").active["A1"].font.color == want
    wb.save(tmp_path / "o.xls")
    assert unifyxl.load_workbook(tmp_path / "o.xls").active["A1"].font.color == want


@pytest.mark.parametrize("bad", ["FF0000\n", "FF0000 ", "\nFF0000", "80FF0000\n"])
def test_color_rejects_trailing_or_leading_junk(bad):
    with pytest.raises(ValueError):
        unifyxl.Color(bad)
    with pytest.raises(ValueError):
        unifyxl.new_workbook().active["A1"].bg_color = bad


def test_xls_format_limit_counts_rounded_font_sizes(tmp_path):
    wb = unifyxl.new_workbook("xls")
    for i in range(unifyxl._xls.MAX_CELL_FORMATS):
        wb.active.cell(i + 1, 1).font = Font(size=10 + (i + 1) / 1_000_000)
    wb.save(tmp_path / "o.xls")  # all are 10 pt (200 twips) in the file


@pytest.mark.parametrize("idx", [-1, -65])
def test_negative_indexed_color_is_automatic(idx):
    from openpyxl.styles import Color as OColor
    from openpyxl.styles import Font as OFont

    wb = unifyxl.new_workbook()
    wb.openpyxl_workbook.active["A1"].font = OFont(color=OColor(indexed=idx))
    assert wb.active["A1"].font.color is None


@pytest.mark.parametrize("fmt", FORMATS)
@pytest.mark.parametrize("key", [(1,), (1, 1, 99)])
def test_coordinate_tuple_must_have_two_entries(fmt, key):
    ws = unifyxl.new_workbook(fmt).active
    ws["A1"] = "original"
    with pytest.raises(TypeError):
        ws[key]
    with pytest.raises(TypeError):
        ws[key] = "x"
    assert ws["A1"].value == "original"


@pytest.mark.parametrize("fmt", FORMATS)
def test_auto_sheet_name_skips_names_differing_only_in_case(fmt):
    wb = unifyxl.new_workbook(fmt)
    wb.create_sheet("sheet3")
    ws = wb.create_sheet()
    assert ws.title == "Sheet4"


@pytest.mark.parametrize(("underline", "code"), [
    (None, 0x00), ("single", 0x01), ("double", 0x02),
    ("singleAccounting", 0x21), ("doubleAccounting", 0x22),
])
def test_xls_underline_codes(underline, code, tmp_path):
    import xlrd
    import xlwt

    # Written code matches the BIFF specification.
    wb = unifyxl.new_workbook("xls")
    wb.active["A1"] = "x"
    wb.active["A1"].font = Font(underline=underline)
    wb.save(tmp_path / "u.xls")
    book = xlrd.open_workbook(tmp_path / "u.xls", formatting_info=True)
    xf = book.xf_list[book.sheet_by_index(0).cell_xf_index(0, 0)]
    assert book.font_list[xf.font_index].underline_type == code

    # A file written independently with that code reads back as the name.
    xbook = xlwt.Workbook()
    style = xlwt.XFStyle()
    style.font.underline = code
    xbook.add_sheet("S").write(0, 0, "x", style)
    xbook.save(tmp_path / "x.xls")
    assert unifyxl.load_workbook(tmp_path / "x.xls").active["A1"].font.underline == underline


def test_style_names_are_str_enums():
    from unifyxl import BorderStyle, HorizontalAlignment, UnderlineStyle

    # Constructors accept members and plain strings, and store members.
    assert Side(BorderStyle.THIN) == Side("thin")
    assert Side("thin").style is BorderStyle.THIN
    a = Alignment(horizontal="center")
    assert a.horizontal is HorizontalAlignment.CENTER
    assert a.horizontal == "center"  # StrEnum compares equal to its value
    assert Font(underline="double").underline is UnderlineStyle.DOUBLE
    with pytest.raises(ValueError, match="invalid border style"):
        Side("thinn")
    with pytest.raises(ValueError, match="invalid horizontal alignment"):
        Alignment(horizontal="centre")
    with pytest.raises(ValueError, match="invalid underline"):
        Font(underline=1)


@pytest.mark.parametrize("fmt", FORMATS)
def test_style_names_read_back_as_enums(fmt, tmp_path):
    from unifyxl import BorderStyle, FillPattern, HorizontalAlignment, VerticalAlignment

    wb = unifyxl.new_workbook(fmt)
    c = wb.active["A1"]
    c.border = Border.all("dashed")
    c.fill = Fill(FillPattern.DARK_GRID, "FF0000", "00FF00")
    c.alignment = Alignment("right", "top")
    wb.save(tmp_path / f"e.{fmt}")
    c = unifyxl.load_workbook(tmp_path / f"e.{fmt}").active["A1"]
    assert c.border.left.style is BorderStyle.DASHED
    assert c.fill.pattern is FillPattern.DARK_GRID
    assert c.alignment.horizontal is HorizontalAlignment.RIGHT
    assert c.alignment.vertical is VerticalAlignment.TOP


def test_theme_color_enum():
    from unifyxl import Color, ThemeColor
    from unifyxl.styles import THEME_COLOR_NAMES

    assert [m.value for m in ThemeColor] == list(range(len(THEME_COLOR_NAMES)))
    assert ThemeColor.LIGHT1 == 0 and ThemeColor.DARK1 == 1
    assert ThemeColor.FOLLOWED_HYPERLINK == THEME_COLOR_NAMES.index("folHlink")
    wb = unifyxl.new_workbook("xlsx")
    c = wb.theme_color(ThemeColor.ACCENT1, tint=0.4)
    assert c == wb.theme_color(4, tint=0.4)
    assert c.theme is ThemeColor.ACCENT1
    assert Color("000000", theme=1).theme is ThemeColor.DARK1


def test_xls_style_codes_follow_biff(tmp_path):
    # Every enum member is written with its MS-XLS code and read back.
    import xlrd

    from unifyxl import BorderStyle, FillPattern, HorizontalAlignment, VerticalAlignment

    borders = list(BorderStyle)
    patterns = list(FillPattern)
    horizontals = list(HorizontalAlignment)
    verticals = list(VerticalAlignment)
    n = max(len(borders), len(patterns), len(horizontals), len(verticals))
    wb = unifyxl.new_workbook("xls")
    ws = wb.active
    for i in range(n):
        c = ws.cell(i + 1, 1, "x")
        c.border = Border(left=Side(borders[i % len(borders)], "000000"))
        c.fill = Fill(patterns[i % len(patterns)], "FF0000", "00FF00")
        c.alignment = Alignment(horizontals[i % len(horizontals)], verticals[i % len(verticals)])
    wb.save(tmp_path / "codes.xls")
    book = xlrd.open_workbook(tmp_path / "codes.xls", formatting_info=True)
    sh = book.sheet_by_index(0)
    for i in range(n):
        xf = book.xf_list[sh.cell_xf_index(i, 0)]
        assert xf.border.left_line_style == i % len(borders) + 1
        assert xf.background.fill_pattern == i % len(patterns) + 1
        assert xf.alignment.hor_align == i % len(horizontals)
        assert xf.alignment.vert_align == i % len(verticals)
    back = unifyxl.load_workbook(tmp_path / "codes.xls").active
    for i in range(n):
        c = back.cell(i + 1, 1)
        assert c.border.left.style is borders[i % len(borders)]
        assert c.fill.pattern is patterns[i % len(patterns)]
        assert c.alignment.horizontal is horizontals[i % len(horizontals)]
        assert c.alignment.vertical is verticals[i % len(verticals)]


# ------------------------------------------- locale-dependent built-in formats
def _xlsx_with_format_ids(values, epoch=None):
    """One cell in column A per (format id, value)."""
    owb = openpyxl.Workbook()
    if epoch is not None:
        owb.epoch = epoch
    ows = owb.active
    for r, (fmt_id, value) in enumerate(values, 1):
        c = ows.cell(r, 1, value)
        c.number_format = "0.00"
        c._style.numFmtId = fmt_id
    b = io.BytesIO()
    owb.save(b)
    b.seek(0)
    return b


def _format_ids(wb):
    b = io.BytesIO()
    wb.save(b)
    b.seek(0)
    return [c._style.numFmtId for (c,) in openpyxl.load_workbook(b).active.iter_rows()]


def test_locale_date_formats_xlsx():
    day = dt.datetime(2006, 8, 23)
    src = _xlsx_with_format_ids([(57, 38952), (58, 38952.5), (32, 0.5), (31, 60), (31, -1), (31, "x"), (2, 38952)])
    wb = unifyxl.load_workbook(src)
    ws = wb.active
    assert [row[0] for row in ws.values()] == [
        day, day.replace(hour=12), dt.time(12), 60, dt.datetime(1899, 12, 29), "x", 38952]
    assert ws["A1"].number_format == "[$-411]ge.m.d"
    assert ws["A3"].number_format == 'h"時"mm"分"'
    assert _format_ids(wb) == [57, 58, 32, 31, 31, 31, 2]

    # edits of anything but the format keep the id
    ws["A1"] = day.replace(day=24)
    ws["A1"].font = ws["A1"].font.replace(bold=True)
    ws["A2"].style = ws["A2"].style.replace(number_format="0")
    ws["A3"].number_format = "General"
    ws["A4"].style = ws["A4"].style
    assert _format_ids(wb) == [57, 1, 0, 31, 31, 31, 2]
    assert ws["A1"].number_format == "[$-411]ge.m.d"


@pytest.mark.parametrize("epoch", [WINDOWS_EPOCH, MAC_EPOCH])
def test_locale_date_formats_edit_through_openpyxl(epoch):
    wb = unifyxl.load_workbook(_xlsx_with_format_ids([(57, 38952), (57, 200), (57, 38952)], epoch))
    ws, owb = wb.active, wb.openpyxl_workbook
    day = ws["A1"].value
    ows = ws.openpyxl_worksheet
    owb.copy_worksheet(ows)
    ows["A1"].value = ows["A1"].value
    ows["A2"].value = None
    ows["A2"].number_format = "0"
    ows["A2"].value = 200
    ows["A3"].value = day.replace(day=1)
    assert ws["A2"].value == 200
    assert _format_ids(wb) == [57, 1, 57]
    assert _format_ids(wb) == [57, 1, 57]  # saving changes nothing
    for out in (wb, wb.convert("xls")):
        b = io.BytesIO()
        out.save(b)
        b.seek(0)
        first, second = unifyxl.load_workbook(b).worksheets
        assert [r[0] for r in first.values()] == [day, 200, day.replace(day=1)]
        assert second["A1"].value == day


def test_locale_date_formats_epoch_change():
    wb = unifyxl.load_workbook(_xlsx_with_format_ids([(57, 38952)]))
    wb.openpyxl_workbook.epoch = MAC_EPOCH
    b = io.BytesIO()
    wb.save(b)
    b.seek(0)
    assert unifyxl.load_workbook(b).active["A1"].value == dt.datetime(2006, 8, 23)


def test_locale_date_formats_and_equal_custom_format():
    code = 'yyyy"年"m"月"d"日"'
    owb = openpyxl.load_workbook(_xlsx_with_format_ids([(31, 38952), (0, 1), (31, 38952)]))
    owb.active["A2"].number_format = code
    owb.active.column_dimensions["C"].number_format = code
    owb.active.column_dimensions["D"].number_format = "0.00"
    owb.active.column_dimensions["D"]._style.numFmtId = 31
    b = io.BytesIO()
    owb.save(b)
    b.seek(0)
    wb = unifyxl.load_workbook(b)
    assert [c.number_format for c in (wb.active["A1"], wb.active["A2"])] == [code, code]
    wb.active["B1"].number_format = code  # assigned codes are custom formats
    b = io.BytesIO()
    wb.save(b)
    b.seek(0)
    ows = openpyxl.load_workbook(b).active
    assert [ows.cell(r, 1)._style.numFmtId for r in (1, 3)] == [31, 31]
    assert [ows[c].number_format for c in ("A2", "B1")] == [code, code]
    assert ows.column_dimensions["C"].number_format == code
    assert ows.column_dimensions["D"]._style.numFmtId == 31


@pytest.mark.parametrize("epoch", [WINDOWS_EPOCH, MAC_EPOCH])
def test_locale_date_formats_convert_to_xls(tmp_path, epoch):
    wb = unifyxl.load_workbook(_xlsx_with_format_ids([(57, 38952), (55, 38952)], epoch))
    want = wb.active.values()
    assert isinstance(want[0][0], dt.datetime)
    for fmt in ("xls", "xlsx"):
        wb = wb.convert("xls")
        b = io.BytesIO()
        wb.save(b)
        b.seek(0)
        wb = unifyxl.load_workbook(b).convert(fmt)
        assert wb.active.values() == want
        assert wb.active["A1"].number_format == "[$-411]ge.m.d"
        assert wb.active["A2"].number_format == 'yyyy"年"m"月"'


def test_locale_date_formats_xls():
    book = xlwt.Workbook(style_compression=2)
    sheet = book.add_sheet("s")
    style = xlwt.XFStyle()
    style.num_format_str = "0.00"
    sheet.write(0, 0, 38952, style)
    b = io.BytesIO()
    book.save(b)
    data = b.getvalue()
    # point the XF records (id 0x00E0, 20 bytes) with format 2 to 57
    xf, n = b"\xe0\x00\x14\x00", 0
    i = data.find(xf)
    while i >= 0:
        if data[i + 6:i + 8] == b"\x02\x00":
            data, n = data[:i + 6] + b"\x39\x00" + data[i + 8:], n + 1
        i = data.find(xf, i + 24)
    assert n == 1
    wb = unifyxl.load_workbook(io.BytesIO(data))
    for target in (wb, wb.convert("xlsx")):
        b = io.BytesIO()
        target.save(b)
        b.seek(0)
        ws = unifyxl.load_workbook(b).active
        assert ws["A1"].value == dt.datetime(2006, 8, 23)
        assert ws["A1"].number_format == "[$-411]ge.m.d"


# ------------------------------------------------ dimensions at the limits
def test_convert_drops_dimensions_beyond_xls_limits():
    wb = unifyxl.new_workbook()
    ws = wb.active
    ws["A1"] = 1
    dim = ws.openpyxl_worksheet.column_dimensions["IU"]
    dim.min, dim.max, dim.width = 255, 16384, 5
    ws.set_row_height(65536, 30)
    ws.set_row_height(65537, 30)
    out = wb.convert("xls").active
    assert out.get_column_width(256) == 5 and out.get_column_width(257) is None
    assert out.get_row_height(65536) == 30 and out.get_row_height(65537) is None
    ws.cell(1, 257).value = 1  # cells are never dropped
    with pytest.raises(FormatLimitError):
        wb.convert("xls")


@pytest.mark.parametrize("fmt", FORMATS)
def test_largest_row_height(fmt, tmp_path):
    wb = unifyxl.new_workbook(fmt)
    wb.active["A1"] = 1
    wb.active.set_row_height(1, 409.5)
    assert roundtrip(wb, tmp_path).active.get_row_height(1) == 409.5
    for other in FORMATS:
        assert wb.convert(other).active.get_row_height(1) == 409.5
    with pytest.raises(ValueError):
        wb.active.set_row_height(1, 409.6)


# ------------------------------------------------------------ xlwt work-arounds
@pytest.mark.parametrize("fmt", FORMATS)
def test_error_values_in_xls(fmt, tmp_path):
    errors = ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A"]
    wb = unifyxl.new_workbook(fmt)
    for r, e in enumerate(errors, 1):
        wb.active.cell(r, 1).value = e
    ws = roundtrip(wb.convert("xls"), tmp_path).active
    assert [row[0] for row in ws.values()] == errors
    assert all(ws._is_error(r, 1) for r in range(1, 8))


def test_xls_formula_refers_to_later_sheet(tmp_path):
    wb = unifyxl.new_workbook("xls")
    wb.active["A1"] = "=data!B2+'other sheet'!A1"
    wb.create_sheet("data")["B2"] = 1
    wb.create_sheet("other sheet")["A1"] = 2
    ws = roundtrip(wb, tmp_path)
    assert ws.sheetnames == ["Sheet", "data", "other sheet"]
    with pytest.raises(ValueError):
        wb.active["A1"] = "=missing!A1"
        wb.save(io.BytesIO())


def _referenced_sheets(wb):
    """Positions of the (first, last) sheets the formulas of an xls file refer to."""
    b = io.BytesIO()
    wb.save(b)
    book = xlrd.open_workbook(file_contents=b.getvalue())
    return [tuple(ref[1:]) for ref in book._externsheet_info]


@pytest.mark.parametrize("formula, want", [
    ("='1'!A1", (2, 2)),
    ("='0'!A1", (3, 3)),
    ("='１'!A1", (4, 4)),
    ("=DECOY!A1", (1, 1)),
    ("=SUM(decoy:'0'!A1)", (1, 3)),
])
def test_xls_formula_sheet_names(formula, want):
    wb = unifyxl.new_workbook("xls")
    for name in ("decoy", "1", "0", "１"):
        wb.create_sheet(name)
    wb.active["A1"] = formula
    assert want in _referenced_sheets(wb)


@pytest.mark.parametrize("formula", ["='2'!A1", "='renamed'!A1", "=SUM('0':decoy!A1)"])
def test_xls_formula_bad_sheet_names(formula):
    wb = unifyxl.new_workbook("xls")
    for name in ("decoy", "0", "x"):
        wb.create_sheet(name)
    wb.active["A1"] = formula
    with pytest.raises(ValueError, match="Sheet!A1"):
        wb.save(io.BytesIO())
