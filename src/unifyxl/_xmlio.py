"""Parse and serialize XML without renaming its namespace prefixes.

ElementTree invents prefixes (``ns0``...) when writing, which breaks markup
compatibility attributes such as ``mc:Ignorable="a14"`` that name prefixes.
"""

from __future__ import annotations

import io
import xml.etree.ElementTree as ET

_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
_XSI_TYPE = "{http://www.w3.org/2001/XMLSchema-instance}type"
_XML = "http://www.w3.org/XML/1998/namespace"
_PREFIX_LISTS = ("Ignorable", "ProcessContent", "PreserveElements", "PreserveAttributes", "MustUnderstand")
_PREFIX_ATTRS = {_XSI_TYPE, *(_MC + n for n in _PREFIX_LISTS)}


def _unused(wanted: str, taken: set[str]) -> str:
    if wanted and wanted != "xml" and wanted not in taken:
        return wanted
    base = wanted or "ns"
    n = 1
    while f"{base}{n}" in taken:
        n += 1
    return f"{base}{n}"


def parse(xml: bytes, prefixes: dict[str, str]) -> ET.Element:
    """Parse ``xml``, recording in ``prefixes`` one prefix for each namespace.

    Attributes that name prefixes are rewritten to use the recorded ones.
    """
    scope: list[tuple[str, str]] = []
    root: ET.Element | None = None
    source = io.BytesIO(xml)
    for event, value in ET.iterparse(source, events=("start-ns", "end-ns", "start")):
        if event == "start-ns":
            prefix, uri = value
            scope.append((prefix, uri))
            if uri and uri != _XML and uri not in prefixes:
                prefixes[uri] = _unused(prefix, set(prefixes.values()))
        elif event == "end-ns":
            scope.pop()
        else:
            if root is None:
                root = value
            names = [k for k in value.attrib if k in _PREFIX_ATTRS or (k == "Requires" and value.tag == f"{_MC}Choice")]
            for name in names:
                current = dict(scope)
                value.set(name, " ".join(_rename(t, current, prefixes) for t in value.get(name).split()))
    assert root is not None
    return root


def _rename(token: str, scope: dict[str, str], prefixes: dict[str, str]) -> str:
    prefix, sep, rest = token.partition(":")
    uri = scope.get(prefix)
    return token if uri is None or uri not in prefixes else prefixes[uri] + sep + rest


def _escape(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\r", "&#13;")


def _escape_attr(text: str) -> str:
    return _escape(text).replace('"', "&quot;").replace("\n", "&#10;").replace("\t", "&#9;")


def serialize(root: ET.Element, prefixes: dict[str, str]) -> bytes:
    """Serialize, declaring every namespace of ``prefixes`` on the root."""
    names = dict(prefixes)
    for el in root.iter():
        for name in (el.tag, *el.attrib):
            uri = name[1:].partition("}")[0] if name.startswith("{") else ""
            if uri and uri != _XML and uri not in names:
                names[uri] = _unused("ns", set(names.values()))
    out: list[str] = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n']

    def qname(name: str) -> str:
        if not name.startswith("{"):
            return name
        uri, _, local = name[1:].partition("}")
        return f"xml:{local}" if uri == _XML else f"{names[uri]}:{local}"

    def write(el: ET.Element, extra: str = "") -> None:
        attrs = "".join(f' {qname(k)}="{_escape_attr(v)}"' for k, v in el.attrib.items())
        tag = qname(el.tag)
        if len(el) or el.text:
            out.append(f"<{tag}{extra}{attrs}>{_escape(el.text or '')}")
            for child in el:
                write(child)
                if child.tail:
                    out.append(_escape(child.tail))
            out.append(f"</{tag}>")
        else:
            out.append(f"<{tag}{extra}{attrs}/>")

    write(root, "".join(f' xmlns:{p}="{_escape_attr(u)}"' for u, p in names.items()))
    return "".join(out).encode()
