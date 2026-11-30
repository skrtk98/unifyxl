"""Build xlsx files with drawings the way Excel writes them."""

import io
import zipfile

import openpyxl

NS = ('xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
      'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"')
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PREFIX = "http://schemas.openxmlformats.org/package/2006"
DRAWING_CT = "application/vnd.openxmlformats-officedocument.drawing+xml"

STYLE = ('<xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef>'
         '<a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>'
         '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>'
         '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style>')


def point(tag, col, row, col_off=0, row_off=0):
    return (f"<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>{col_off}</xdr:colOff>"
            f"<xdr:row>{row}</xdr:row><xdr:rowOff>{row_off}</xdr:rowOff></xdr:{tag}>")


def two_cell(content, a=(1, 1), b=(3, 4), attrs=""):
    return (f"<xdr:twoCellAnchor {attrs}>{point('from', *a)}{point('to', *b)}{content}"
            "<xdr:clientData/></xdr:twoCellAnchor>")


def sp(id=2, name="Shape", body="", fill="", ln="", style="", geom="rect", xfrm=None, attrs="", nv="", tx=""):
    if xfrm is None:
        xfrm = '<a:xfrm><a:off x="127000" y="254000"/><a:ext cx="1270000" cy="635000"/></a:xfrm>'
    tb = f"<xdr:txBody><a:bodyPr/><a:lstStyle/>{body}</xdr:txBody>" if body else ""
    return (f'<xdr:sp macro="" {attrs}><xdr:nvSpPr><xdr:cNvPr id="{id}" name="{name}" {nv}/><xdr:cNvSpPr {tx}/>'
            f'</xdr:nvSpPr><xdr:spPr>{xfrm}<a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>{fill}{ln}</xdr:spPr>'
            f"{style}{tb}</xdr:sp>")


def solid(color):
    return f"<a:solidFill>{color}</a:solidFill>"


def book(*anchors, rels=(), parts=None, sheets=1, types=None, root_attrs=""):
    """A workbook whose first sheet has the given anchors, as a stream.

    rels: (id, type suffix, target, external); parts: {name: bytes}.
    """
    wb = openpyxl.Workbook()
    for _ in range(sheets - 1):
        wb.create_sheet()
    raw, out = io.BytesIO(), io.BytesIO()
    wb.save(raw)
    types = {"/xl/drawings/drawing1.xml": DRAWING_CT, **(types or {})}
    overrides = "".join(f'<Override PartName="{n}" ContentType="{t}"/>' for n, t in types.items())
    with zipfile.ZipFile(raw) as src, zipfile.ZipFile(out, "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "xl/worksheets/sheet1.xml":
                data = data.replace(b"</worksheet>", f'<drawing xmlns:r="{REL}" r:id="rId1"/></worksheet>'.encode())
            if name == "[Content_Types].xml":
                data = data.replace(b"</Types>", (
                    '<Default Extension="png" ContentType="image/png"/>' + overrides + "</Types>").encode())
            dst.writestr(name, data)
        dst.writestr("xl/worksheets/_rels/sheet1.xml.rels",
                     f'<Relationships xmlns="{PREFIX}/relationships"><Relationship Id="rId1" '
                     f'Type="{REL}/drawing" Target="../drawings/drawing1.xml"/></Relationships>')
        dst.writestr("xl/drawings/drawing1.xml", f"<xdr:wsDr {NS} {root_attrs}>{''.join(anchors)}</xdr:wsDr>")
        if rels:
            items = "".join(
                f'<Relationship Id="{i}" Type="{t if t.startswith("http") else REL + "/" + t}" Target="{target}"'
                + (' TargetMode="External"' if ext else "") + "/>" for i, t, target, ext in rels)
            dst.writestr("xl/drawings/_rels/drawing1.xml.rels",
                         f'<Relationships xmlns="{PREFIX}/relationships">{items}</Relationships>')
        for name, data in (parts or {}).items():
            dst.writestr(name, data)
    out.seek(0)
    return out
