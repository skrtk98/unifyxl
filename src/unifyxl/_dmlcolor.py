"""DrawingML colors, theme styles and fills, resolved to the common model."""

from __future__ import annotations

import colorsys
import math
import xml.etree.ElementTree as ET
from collections.abc import Iterable
from dataclasses import dataclass

from ._xmlio import child_of, children, flatten
from .shapes import FillKind, LineDash, ShapeFill, ShapeLine
from .styles import THEME_COLOR_NAMES, Color

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
EMU = 12700  # per point

_FILL_KINDS = {
    "noFill": FillKind.NONE, "solidFill": FillKind.SOLID, "gradFill": FillKind.GRADIENT,
    "blipFill": FillKind.PICTURE, "pattFill": FillKind.PATTERN,
}
_SCHEME_ALIASES = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}

# ST_PresetColorVal, with the dk/lt/med spellings expanded.
_PRESET_COLORS = dict(item.split(":") for item in """
aliceBlue:F0F8FF antiqueWhite:FAEBD7 aqua:00FFFF aquamarine:7FFFD4 azure:F0FFFF beige:F5F5DC
bisque:FFE4C4 black:000000 blanchedAlmond:FFEBCD blue:0000FF blueViolet:8A2BE2 brown:A52A2A
burlyWood:DEB887 cadetBlue:5F9EA0 chartreuse:7FFF00 chocolate:D2691E coral:FF7F50
cornflowerBlue:6495ED cornsilk:FFF8DC crimson:DC143C cyan:00FFFF darkBlue:00008B darkCyan:008B8B
darkGoldenrod:B8860B darkGray:A9A9A9 darkGreen:006400 darkKhaki:BDB76B darkMagenta:8B008B
darkOliveGreen:556B2F darkOrange:FF8C00 darkOrchid:9932CC darkRed:8B0000 darkSalmon:E9967A
darkSeaGreen:8FBC8F darkSlateBlue:483D8B darkSlateGray:2F4F4F darkTurquoise:00CED1
darkViolet:9400D3 deepPink:FF1493 deepSkyBlue:00BFFF dimGray:696969 dodgerBlue:1E90FF
firebrick:B22222 floralWhite:FFFAF0 forestGreen:228B22 fuchsia:FF00FF gainsboro:DCDCDC
ghostWhite:F8F8FF gold:FFD700 goldenrod:DAA520 gray:808080 green:008000 greenYellow:ADFF2F
honeydew:F0FFF0 hotPink:FF69B4 indianRed:CD5C5C indigo:4B0082 ivory:FFFFF0 khaki:F0E68C
lavender:E6E6FA lavenderBlush:FFF0F5 lawnGreen:7CFC00 lemonChiffon:FFFACD lightBlue:ADD8E6
lightCoral:F08080 lightCyan:E0FFFF lightGoldenrodYellow:FAFAD2 lightGray:D3D3D3 lightGreen:90EE90
lightPink:FFB6C1 lightSalmon:FFA07A lightSeaGreen:20B2AA lightSkyBlue:87CEFA
lightSlateGray:778899 lightSteelBlue:B0C4DE lightYellow:FFFFE0 lime:00FF00 limeGreen:32CD32
linen:FAF0E6 magenta:FF00FF maroon:800000 mediumAquamarine:66CDAA mediumBlue:0000CD
mediumOrchid:BA55D3 mediumPurple:9370DB mediumSeaGreen:3CB371 mediumSlateBlue:7B68EE
mediumSpringGreen:00FA9A mediumTurquoise:48D1CC mediumVioletRed:C71585 midnightBlue:191970
mintCream:F5FFFA mistyRose:FFE4E1 moccasin:FFE4B5 navajoWhite:FFDEAD navy:000080 oldLace:FDF5E6
olive:808000 oliveDrab:6B8E23 orange:FFA500 orangeRed:FF4500 orchid:DA70D6 paleGoldenrod:EEE8AA
paleGreen:98FB98 paleTurquoise:AFEEEE paleVioletRed:DB7093 papayaWhip:FFEFD5 peachPuff:FFDAB9
peru:CD853F pink:FFC0CB plum:DDA0DD powderBlue:B0E0E6 purple:800080 red:FF0000 rosyBrown:BC8F8F
royalBlue:4169E1 saddleBrown:8B4513 salmon:FA8072 sandyBrown:F4A460 seaGreen:2E8B57
seaShell:FFF5EE sienna:A0522D silver:C0C0C0 skyBlue:87CEEB slateBlue:6A5ACD slateGray:708090
snow:FFFAFA springGreen:00FF7F steelBlue:4682B4 tan:D2B48C teal:008080 thistle:D8BFD8
tomato:FF6347 turquoise:40E0D0 violet:EE82EE wheat:F5DEB3 white:FFFFFF whiteSmoke:F5F5F5
yellow:FFFF00 yellowGreen:9ACD32
""".split())


def _preset(name: str) -> str:
    for short, full in (("dk", "dark"), ("lt", "light"), ("med", "medium")):
        if name.startswith(short) and name[len(short):len(short) + 1].isupper():
            name = full + name[len(short):]
    # "Grey" is an alternative spelling of "Gray"
    return _PRESET_COLORS[name.replace("Grey", "Gray").replace("grey", "gray")]


def fraction(text: str | None) -> float:
    """A DrawingML percentage ("50000" or "50%") as a fraction."""
    if text is None:
        raise ValueError("missing percentage")
    v = float(text[:-1]) / 100 if text.endswith("%") else int(text) / 100000
    if not math.isfinite(v):
        raise ValueError(text)
    return v


def _clamp(v: float) -> float:
    return min(1.0, max(0.0, v))


def _to_linear(v: float) -> float:
    return v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4


def _to_srgb(v: float) -> float:
    v = _clamp(v)
    return 12.92 * v if v <= 0.0031308 else 1.055 * v ** (1 / 2.4) - 0.055


def _hls(rgb: list[float], which: str, op: str, v: float) -> list[float]:
    h, l, s = colorsys.rgb_to_hls(*rgb)
    parts = {"hue": h, "lum": l, "sat": s}
    cur = parts[which]
    new = cur * v if op == "Mod" else cur + v if op == "Off" else v
    parts[which] = new % 1.0 if which == "hue" else _clamp(new)
    return list(colorsys.hls_to_rgb(parts["hue"], parts["lum"], parts["sat"]))


def _hex(rgb: list[float]) -> str:
    return "{:02X}{:02X}{:02X}".format(*(round(_clamp(v) * 255) for v in rgb))


def _unhex(text: str) -> list[float]:
    return [int(text[i:i + 2], 16) / 255 for i in (0, 2, 4)]


def _transform(rgb: list[float], name: str, el: ET.Element) -> list[float]:
    for which in ("hue", "lum", "sat"):
        if name in (which, which + "Mod", which + "Off"):
            op = name[3:]
            text = el.get("val")
            # hue and hueOff are angles in 1/60000 degree; the rest percentages
            v = int(text or "") / 21600000 if which == "hue" and op != "Mod" else fraction(text)
            return _hls(rgb, which, op, v)
    if name == "shade":
        v = fraction(el.get("val"))
        return [_to_srgb(_to_linear(c) * v) for c in rgb]
    if name == "tint":
        v = fraction(el.get("val"))
        return [_to_srgb(_to_linear(c) * v + 1 - v) for c in rgb]
    if name == "gray":
        return [0.2126 * rgb[0] + 0.7152 * rgb[1] + 0.0722 * rgb[2]] * 3
    if name == "comp":
        return _hls(rgb, "hue", "Off", 0.5)
    if name == "inv":
        return [1 - c for c in rgb]
    raise ValueError(f"unsupported color transform: {name}")


def resolve_color(el: ET.Element, theme: list[str],
                  placeholder: tuple[Color | None, float] = (None, 0.0)) -> tuple[Color | None, float]:
    """Color and transparency of a color element; ``(None, 0.0)`` if unknown."""
    try:
        return _resolve(el, theme, placeholder)
    except (ArithmeticError, KeyError, TypeError, ValueError):
        pass
    try:  # the transparency may be known even if the color is not
        alpha = _alpha(el, 1 - placeholder[1] if el.get("val") == "phClr" else 1.0)
    except (ArithmeticError, ValueError):
        return None, 0.0
    return None, 1 - alpha


def _alpha(el: ET.Element, alpha: float) -> float:
    for child in el:
        name = child.tag.removeprefix(A)
        if name in ("alpha", "alphaMod", "alphaOff"):
            v = fraction(child.get("val"))
            alpha = _clamp(v if name == "alpha" else alpha * v if name == "alphaMod" else alpha + v)
    return alpha


def _resolve(el: ET.Element, theme: list[str],
             placeholder: tuple[Color | None, float]) -> tuple[Color | None, float]:
    tag = el.tag.removeprefix(A)
    slot: int | None = None
    tint0 = 0.0
    alpha = 1.0
    if tag == "srgbClr":
        base = Color(el.get("val", "")).rgb
    elif tag == "sysClr":
        default = "FFFFFF" if el.get("val") in ("window", "btnHighlight", "highlightText") else "000000"
        base = Color(el.get("lastClr") or default).rgb
    elif tag == "prstClr":
        base = _preset(el.get("val", ""))
    elif tag == "scrgbClr":
        base = _hex([_to_srgb(fraction(el.get(k))) for k in "rgb"])
    elif tag == "hslClr":
        base = _hex(list(colorsys.hls_to_rgb(
            int(el.get("hue", "")) / 21600000 % 1.0,
            _clamp(fraction(el.get("lum"))), _clamp(fraction(el.get("sat"))),
        )))
    elif tag == "schemeClr":
        name = el.get("val", "")
        if name == "phClr":
            if placeholder[0] is None:
                return None, 0.0
            slot, tint0, base = placeholder[0].theme, placeholder[0].tint, placeholder[0].rgb
            alpha = 1 - placeholder[1]
        else:
            slot = THEME_COLOR_NAMES.index(_SCHEME_ALIASES.get(name, name))
            base = theme[slot]
    else:
        return None, 0.0

    mods: list[tuple[str, float]] = []
    others = False
    rgb = _unhex(base)
    for child in el:
        name = child.tag.removeprefix(A)
        if name in ("alpha", "alphaMod", "alphaOff"):
            continue
        if name in ("lumMod", "lumOff"):
            mods.append((name, fraction(child.get("val"))))
        else:
            others = True
        rgb = _transform(rgb, name, child)
    transparency = 1 - _alpha(el, alpha)
    if not others and slot is not None:
        # lumMod x / lumOff 1-x is exactly what Excel calls a tint
        tint = None
        if not mods:
            tint = tint0
        elif not tint0 and [n for n, _ in mods] == ["lumMod"] and 0 <= mods[0][1] <= 1:
            tint = mods[0][1] - 1
        elif (not tint0 and [n for n, _ in mods] == ["lumMod", "lumOff"] and 0 <= mods[0][1] <= 1
              and abs(mods[0][1] + mods[1][1] - 1) < 1e-9):
            tint = mods[1][1]
        if tint is not None:
            return Color.theme_color(slot, tint, theme), transparency
    return Color(_hex(rgb)), transparency


def color_child(el: ET.Element | None) -> ET.Element | None:
    if el is None:
        return None
    return next((c for c in el if c.tag.startswith(A) and c.tag.endswith("Clr")), None)


def find_fill(props: Iterable[ET.Element] | None) -> ET.Element | None:
    """The fill element among the children of ``spPr``, ``ln``, ..."""
    if props is None:
        return None
    return next((c for c in children(props) if c.tag.removeprefix(A) in (*_FILL_KINDS, "grpFill")), None)


def read_fill(el: ET.Element, theme: list[str],
              placeholder: tuple[Color | None, float] = (None, 0.0)) -> ShapeFill:
    kind = _FILL_KINDS[el.tag.removeprefix(A)]
    if kind is not FillKind.SOLID:
        return ShapeFill(kind)
    clr = color_child(el)
    color, transparency = (None, 0.0) if clr is None else resolve_color(clr, theme, placeholder)
    return ShapeFill(kind, color, transparency)


@dataclass
class ThemeStyles:
    """The parts of a theme that shape style references point to."""

    colors: list[str]
    fills: list[ET.Element]
    backgrounds: list[ET.Element]
    lines: list[ET.Element]

    @classmethod
    def parse(cls, colors: list[str], xml: bytes | str) -> ThemeStyles:
        try:
            root = ET.fromstring(xml)
        except (ET.ParseError, ValueError, LookupError):
            return cls(colors, [], [], [])

        def items(name: str) -> list[ET.Element]:
            found = root.find(f".//{A}fmtScheme/{A}{name}")
            return [] if found is None else list(found)

        return cls(colors, items("fillStyleLst"), items("bgFillStyleLst"), items("lnStyleLst"))

    def _style_ref(self, style: ET.Element | None, name: str) -> tuple[int, tuple[Color | None, float]]:
        ref = None if style is None else style.find(f"{A}{name}")
        if ref is None:
            return 0, (None, 0.0)
        try:
            idx = int(ref.get("idx", "0"))
        except ValueError:
            return 0, (None, 0.0)
        clr = color_child(ref)
        return idx, (None, 0.0) if clr is None else resolve_color(clr, self.colors)

    def style_fill(self, style: ET.Element | None) -> ShapeFill:
        """The fill an ``xdr:style`` element's ``fillRef`` selects."""
        idx, placeholder = self._style_ref(style, "fillRef")
        items, i = (self.backgrounds, idx - 1001) if idx > 1000 else (self.fills, idx - 1)
        if not 0 <= i < len(items) or items[i].tag.removeprefix(A) not in _FILL_KINDS:
            return ShapeFill()
        return read_fill(items[i], self.colors, placeholder)

    def line(self, ln: ET.Element | None, style: ET.Element | None) -> ShapeLine:
        """An outline: ``a:ln`` on top of what ``lnRef`` selects."""
        idx, placeholder = self._style_ref(style, "lnRef")
        base = self.lines[idx - 1] if 0 < idx <= len(self.lines) else None
        fill = ShapeFill()
        width = 9525
        dash_value: LineDash | None = LineDash.SOLID
        for el, ph in ((base, placeholder), (ln, (None, 0.0))):
            if el is None:
                continue
            paint = find_fill(el)
            if paint is not None and paint.tag != f"{A}grpFill":
                fill = read_fill(paint, self.colors, ph)
            try:
                width = int(el.get("w", width))
            except ValueError:
                pass
            if child_of(el, f"{A}custDash") is not None:
                dash_value = None
            preset = child_of(el, f"{A}prstDash")
            if preset is not None:
                try:
                    dash_value = LineDash(preset.get("val", "solid"))
                except ValueError:
                    dash_value = None
        return ShapeLine(fill, min(1584.0, max(0, width) / EMU), dash_value)


def color_element(color: Color, transparency: float = 0.0) -> ET.Element:
    """The inverse of :func:`resolve_color`."""
    if color.theme is not None:
        el = ET.Element(f"{A}schemeClr", val=THEME_COLOR_NAMES[color.theme])
        if color.tint:
            mod = round((1 - abs(color.tint)) * 100000)
            ET.SubElement(el, f"{A}lumMod", val=str(mod))
            if color.tint > 0:
                ET.SubElement(el, f"{A}lumOff", val=str(100000 - mod))
    else:
        el = ET.Element(f"{A}srgbClr", val=color.rgb)
    if transparency:
        ET.SubElement(el, f"{A}alpha", val=str(round((1 - transparency) * 100000)))
    return el


def fill_element(fill: ShapeFill) -> ET.Element:
    if not isinstance(fill, ShapeFill):
        raise TypeError(f"expected a ShapeFill, not {fill!r}")
    if fill.kind is FillKind.NONE:
        return ET.Element(f"{A}noFill")
    if fill.kind is not FillKind.SOLID:
        raise ValueError(f"cannot create a {fill.kind.value} fill")
    if fill.color is None:
        raise ValueError("a solid fill needs a color")
    el = ET.Element(f"{A}solidFill")
    el.append(color_element(fill.color, fill.transparency))
    return el


def set_fill(props: ET.Element, fill: ET.Element, before: tuple[str, ...]) -> None:
    """Replace the fill in ``props``, placed after the elements in ``before``."""
    for el in list(props):
        if el.tag.removeprefix(A) in (*_FILL_KINDS, "grpFill"):
            props.remove(el)
    insert_after(props, fill, before)


def insert_after(parent: ET.Element, el: ET.Element, before: tuple[str, ...]) -> None:
    index = 0
    for i, child in enumerate(parent):
        if child.tag.removeprefix(A) in before:
            index = i + 1
    parent.insert(index, el)


def set_line(props: ET.Element, line: ShapeLine) -> None:
    """Change the ``a:ln`` of ``props``, keeping its arrow heads, joins, etc."""
    if not isinstance(line, ShapeLine):
        raise TypeError(f"expected a ShapeLine, not {line!r}")
    fill = fill_element(line.fill)
    ln = props.find(f"{A}ln")
    if ln is None:
        ln = ET.Element(f"{A}ln")
        insert_after(props, ln, ("xfrm", "custGeom", "prstGeom", *_FILL_KINDS, "grpFill"))
    flatten(ln)
    ln.set("w", str(round(line.width * EMU)))
    set_fill(ln, fill, ())
    if line.dash is not None:
        for el in list(ln):
            if el.tag in (f"{A}prstDash", f"{A}custDash"):
                ln.remove(el)
        insert_after(ln, ET.Element(f"{A}prstDash", val=line.dash.value), tuple(_FILL_KINDS))
