"""Pure lxml OOXML namespace constants and XPath / attribute lookup helpers."""

from __future__ import annotations

from typing import cast

from lxml import etree

XmlElement = etree._Element

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
P15_NS = "http://schemas.microsoft.com/office/powerpoint/2012/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

NS: dict[str, str] = {
    "a": A_NS,
    "a14": A14_NS,
    "c": C_NS,
    "mc": MC_NS,
    "p": P_NS,
    "p14": P14_NS,
    "p15": P15_NS,
    "r": R_NS,
    "rel": REL_NS,
}

REL_TYPE_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
REL_TYPE_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
REL_TYPE_SLIDE_LAYOUT = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
)
REL_TYPE_SLIDE_MASTER = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
)
REL_TYPE_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"

_NV_PR_TAGS = (
    "p:nvSpPr",
    "p:nvCxnSpPr",
    "p:nvPicPr",
    "p:nvGrpSpPr",
    "p:nvGraphicFramePr",
)


def qn(prefixed_name: str) -> str:
    """Convert a prefixed OOXML tag or attribute (e.g. 'p:sp', 'r:embed') to Clark notation."""
    prefix, sep, local = prefixed_name.partition(":")
    if not sep:
        return prefixed_name
    uri = NS[prefix]
    return f"{{{uri}}}{local}"


def local_name(elem_or_tag: XmlElement | str) -> str:
    """Return the local tag name without any '{namespace}' prefix."""
    tag = elem_or_tag if isinstance(elem_or_tag, str) else str(elem_or_tag.tag)
    if tag.startswith("{"):
        _, _, local = tag.partition("}")
        return local
    return tag


def find(elem: XmlElement, path: str) -> XmlElement | None:
    """Find the first descendant element matching an OOXML prefix-qualified path."""
    return elem.find(path, namespaces=NS)


def findall(elem: XmlElement, path: str) -> list[XmlElement]:
    """Find all descendant elements matching an OOXML prefix-qualified path."""
    return elem.findall(path, namespaces=NS)


def xpath_elements(elem: XmlElement, expr: str) -> list[XmlElement]:
    """Evaluate an XPath expression using OOXML namespaces and return matching elements."""
    raw = elem.xpath(expr, namespaces=NS)
    if not isinstance(raw, list):
        return []
    return [cast(XmlElement, node) for node in raw if isinstance(node, etree._Element)]


def get_attr(elem: XmlElement, attr: str, default: str | None = None) -> str | None:
    """Read an attribute by plain name or prefix-qualified OOXML name (e.g. 'r:embed')."""
    key = qn(attr) if ":" in attr else attr
    val = elem.get(key)
    return val if val is not None else default


def get_cnvpr(shape_elem: XmlElement) -> XmlElement | None:
    """Return the p:cNvPr element for any PresentationML shape, group, picture, or frame."""
    for nv_tag in _NV_PR_TAGS:
        nv = elem_find_child(shape_elem, nv_tag)
        if nv is not None:
            cnv = find(nv, "p:cNvPr")
            if cnv is not None:
                return cnv
    return None


def elem_find_child(elem: XmlElement, prefixed_tag: str) -> XmlElement | None:
    """Find a direct child element by prefixed OOXML tag name."""
    return elem.find(qn(prefixed_tag))


def get_shape_id(shape_elem: XmlElement) -> str | None:
    """Return the shape ID string (p:cNvPr@id) for a shape element, or None."""
    cnv = get_cnvpr(shape_elem)
    return cnv.get("id") if cnv is not None else None


def get_shape_name(shape_elem: XmlElement) -> str:
    """Return the shape name string (p:cNvPr@name) for a shape element, defaulting to ''."""
    cnv = get_cnvpr(shape_elem)
    if cnv is None:
        return ""
    return cnv.get("name") or ""
