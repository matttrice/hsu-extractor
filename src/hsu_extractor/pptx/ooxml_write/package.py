"""Pure lxml + zipfile OPC PPTX package assembler for DeckDocument IR exports."""

from __future__ import annotations

import io
import posixpath
import zipfile
from collections.abc import Mapping, Sequence
from datetime import UTC, datetime
from pathlib import Path
from typing import Any, cast

from lxml import etree

from hsu_extractor.domain.assets import MediaBlob
from hsu_extractor.domain.diagnostics import Diagnostic
from hsu_extractor.domain.document import CustomShowDef, DeckDocument, SlideNode
from hsu_extractor.formats.mbs_theme import normalize_hex
from hsu_extractor.pptx.namespaces import (
    A_NS,
    P_NS,
    R_NS,
    REL_NS,
    REL_TYPE_SLIDE,
    REL_TYPE_SLIDE_LAYOUT,
    REL_TYPE_SLIDE_MASTER,
    REL_TYPE_THEME,
    XmlElement,
    qn,
)
from hsu_extractor.pptx.ooxml_write.shapes import SlideBuildContext, build_slide_xml
from hsu_extractor.pptx.ooxml_write.text import (
    DEFAULT_SLIDE_HEIGHT_EMU,
    DEFAULT_SLIDE_WIDTH_EMU,
    EMU_PER_STROKE_PX,
    SlideMetrics,
    sanitize_xml_text,
)
from hsu_extractor.pptx.theme import ThemeColorMap

CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DC_NS = "http://purl.org/dc/elements/1.1/"
DCTERMS_NS = "http://purl.org/dc/terms/"
DCMITYPE_NS = "http://purl.org/dc/dcmitype/"
XSI_NS = "http://www.w3.org/2001/XMLSchema-instance"
APP_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"

REL_TYPE_OFFICE_DOC = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
)
REL_TYPE_CORE_PROPS = (
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
)
REL_TYPE_EXT_PROPS = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties"
)
REL_TYPE_PRES_PROPS = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps"
)
REL_TYPE_VIEW_PROPS = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps"
)
REL_TYPE_TABLE_STYLES = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles"
)

MEDIA_CONTENT_TYPES: dict[str, str] = {
    "png": "image/png",
    "jpeg": "image/jpeg",
    "jpg": "image/jpeg",
    "gif": "image/gif",
    "svg": "image/svg+xml",
    "webp": "image/webp",
    "bmp": "image/bmp",
    "tif": "image/tiff",
    "tiff": "image/tiff",
    "emf": "image/x-emf",
    "wmf": "image/x-wmf",
}

# MBS semantic palette defaults for ppt/theme/theme1.xml (12 DrawingML scheme slots).
DEFAULT_MBS_THEME_SCHEME: dict[str, str] = {
    "dk1": "#000000",
    "lt1": "#F4F4F4",
    "dk2": "#666666",
    "lt2": "#E8E8E8",
    "accent1": "#1EA8F2",
    "accent2": "#0000FF",
    "accent3": "#FF0000",
    "accent4": "#FD8017",
    "accent5": "#05D000",
    "accent6": "#B01A1A",
    "hlink": "#0000CC",
    "folHlink": "#969696",
}

_THEME_SLOT_ORDER: tuple[str, ...] = (
    "dk1",
    "lt1",
    "dk2",
    "lt2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hlink",
    "folHlink",
)


def _xml_bytes(root: XmlElement) -> bytes:
    """Serialize an lxml element with XML declaration in UTF-8 standalone='yes'."""
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _nsmap(mapping: Mapping[str | None, str]) -> Any:
    """Return a runtime lxml nsmap typed for compatibility with lxml-stubs."""
    return cast(Any, dict(mapping))


def _build_effective_theme_map(
    doc: DeckDocument,
    *,
    preserve_theme: bool = True,
) -> tuple[dict[str, str], ThemeColorMap]:
    """Merge MBS semantic theme defaults with optional ``doc.theme_colors`` overrides."""
    merged = dict(DEFAULT_MBS_THEME_SCHEME)
    if preserve_theme and doc.theme_colors:
        parsed = ThemeColorMap.from_mapping(doc.theme_colors)
        for slot in _THEME_SLOT_ORDER:
            val = parsed.resolve(slot)
            if val:
                norm = normalize_hex(val)
                if norm:
                    merged[slot] = norm
    return merged, ThemeColorMap.from_mapping(merged)


def _build_content_types_xml(
    slide_count: int,
    media_blobs: Sequence[MediaBlob],
) -> bytes:
    """Build ``[Content_Types].xml`` with dynamic media Defaults and part Overrides."""
    types = etree.Element(f"{{{CONTENT_TYPES_NS}}}Types", nsmap=_nsmap({None: CONTENT_TYPES_NS}))
    etree.SubElement(
        types,
        f"{{{CONTENT_TYPES_NS}}}Default",
        Extension="rels",
        ContentType="application/vnd.openxmlformats-package.relationships+xml",
    )
    etree.SubElement(
        types,
        f"{{{CONTENT_TYPES_NS}}}Default",
        Extension="xml",
        ContentType="application/xml",
    )

    seen_exts: set[str] = {"rels", "xml"}
    for blob in media_blobs:
        ext = Path(blob.filename).suffix.lstrip(".").lower()
        if not ext or ext in seen_exts:
            continue
        seen_exts.add(ext)
        mime = MEDIA_CONTENT_TYPES.get(ext) or blob.ref.mime_type or "application/octet-stream"
        etree.SubElement(
            types,
            f"{{{CONTENT_TYPES_NS}}}Default",
            Extension=ext,
            ContentType=mime,
        )

    overrides: list[tuple[str, str]] = [
        (
            "/ppt/presentation.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
        ),
        (
            "/ppt/slideMasters/slideMaster1.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml",
        ),
        (
            "/ppt/slideLayouts/slideLayout1.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
        ),
        (
            "/ppt/theme/theme1.xml",
            "application/vnd.openxmlformats-officedocument.theme+xml",
        ),
        (
            "/ppt/presProps.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml",
        ),
        (
            "/ppt/viewProps.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml",
        ),
        (
            "/ppt/tableStyles.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml",
        ),
        (
            "/docProps/core.xml",
            "application/vnd.openxmlformats-package.core-properties+xml",
        ),
        (
            "/docProps/app.xml",
            "application/vnd.openxmlformats-officedocument.extended-properties+xml",
        ),
    ]
    for idx in range(1, slide_count + 1):
        overrides.append(
            (
                f"/ppt/slides/slide{idx}.xml",
                "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
            )
        )

    for part_name, content_type in overrides:
        etree.SubElement(
            types,
            f"{{{CONTENT_TYPES_NS}}}Override",
            PartName=part_name,
            ContentType=content_type,
        )
    return _xml_bytes(types)


def _build_root_rels_xml() -> bytes:
    """Build package-root ``_rels/.rels``."""
    root = etree.Element(f"{{{REL_NS}}}Relationships", nsmap=_nsmap({None: REL_NS}))
    for r_id, rel_type, target in (
        ("rId1", REL_TYPE_OFFICE_DOC, "ppt/presentation.xml"),
        ("rId2", REL_TYPE_CORE_PROPS, "docProps/core.xml"),
        ("rId3", REL_TYPE_EXT_PROPS, "docProps/app.xml"),
    ):
        etree.SubElement(
            root,
            f"{{{REL_NS}}}Relationship",
            Id=r_id,
            Type=rel_type,
            Target=target,
        )
    return _xml_bytes(root)


def _build_core_props_xml(doc: DeckDocument) -> bytes:
    """Build ``docProps/core.xml`` metadata."""
    now_iso = datetime.now(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
    title = sanitize_xml_text(doc.title or doc.deck_id or Path(doc.file_name).stem)
    root = etree.Element(
        f"{{{CP_NS}}}coreProperties",
        nsmap={
            "cp": CP_NS,
            "dc": DC_NS,
            "dcterms": DCTERMS_NS,
            "dcmitype": DCMITYPE_NS,
            "xsi": XSI_NS,
        },
    )
    dc_title = etree.SubElement(root, f"{{{DC_NS}}}title")
    dc_title.text = title
    dc_creator = etree.SubElement(root, f"{{{DC_NS}}}creator")
    dc_creator.text = "hsu-extractor"
    cp_last = etree.SubElement(root, f"{{{CP_NS}}}lastModifiedBy")
    cp_last.text = "hsu-extractor"
    cp_rev = etree.SubElement(root, f"{{{CP_NS}}}revision")
    cp_rev.text = "1"
    created = etree.SubElement(
        root,
        f"{{{DCTERMS_NS}}}created",
        attrib={f"{{{XSI_NS}}}type": "dcterms:W3CDTF"},
    )
    created.text = now_iso
    modified = etree.SubElement(
        root,
        f"{{{DCTERMS_NS}}}modified",
        attrib={f"{{{XSI_NS}}}type": "dcterms:W3CDTF"},
    )
    modified.text = now_iso
    return _xml_bytes(root)


def _build_app_props_xml(total_slides: int, hidden_slides: int) -> bytes:
    """Build ``docProps/app.xml`` extended presentation properties."""
    root = etree.Element(
        f"{{{APP_NS}}}Properties",
        nsmap=_nsmap({None: APP_NS, "vt": VT_NS}),
    )
    app = etree.SubElement(root, f"{{{APP_NS}}}Application")
    app.text = "hsu-extractor"
    fmt = etree.SubElement(root, f"{{{APP_NS}}}PresentationFormat")
    fmt.text = "On-screen Show (16:9)"
    slides_el = etree.SubElement(root, f"{{{APP_NS}}}Slides")
    slides_el.text = str(total_slides)
    notes_el = etree.SubElement(root, f"{{{APP_NS}}}Notes")
    notes_el.text = "0"
    hidden_el = etree.SubElement(root, f"{{{APP_NS}}}HiddenSlides")
    hidden_el.text = str(hidden_slides)
    scale_el = etree.SubElement(root, f"{{{APP_NS}}}ScaleCrop")
    scale_el.text = "false"
    return _xml_bytes(root)


def _build_theme_xml(scheme_colors: Mapping[str, str]) -> bytes:
    """Build ``ppt/theme/theme1.xml`` with MBS semantic colors and Arial font scheme."""
    theme = etree.Element(
        qn("a:theme"),
        name="MBS Theme",
        nsmap={"a": A_NS},
    )
    theme_elems = etree.SubElement(theme, qn("a:themeElements"))

    clr_scheme = etree.SubElement(theme_elems, qn("a:clrScheme"), name="MBS")
    for slot in _THEME_SLOT_ORDER:
        hex_val = scheme_colors.get(slot, DEFAULT_MBS_THEME_SCHEME[slot]).lstrip("#").upper()
        slot_el = etree.SubElement(clr_scheme, qn(f"a:{slot}"))
        etree.SubElement(slot_el, qn("a:srgbClr"), val=hex_val)

    font_scheme = etree.SubElement(theme_elems, qn("a:fontScheme"), name="MBS Arial")
    for grp_tag in ("a:majorFont", "a:minorFont"):
        grp = etree.SubElement(font_scheme, qn(grp_tag))
        etree.SubElement(grp, qn("a:latin"), typeface="Arial")
        etree.SubElement(grp, qn("a:ea"), typeface="")
        etree.SubElement(grp, qn("a:cs"), typeface="")

    fmt_scheme = etree.SubElement(theme_elems, qn("a:fmtScheme"), name="MBS")

    fill_lst = etree.SubElement(fmt_scheme, qn("a:fillStyleLst"))
    for _ in range(3):
        sf = etree.SubElement(fill_lst, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:schemeClr"), val="phClr")

    ln_lst = etree.SubElement(fmt_scheme, qn("a:lnStyleLst"))
    for w_val in ("9525", "25400", "38100"):
        ln = etree.SubElement(ln_lst, qn("a:ln"), w=w_val, cap="flat", cmpd="sng", algn="ctr")
        sf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:schemeClr"), val="phClr")
        etree.SubElement(ln, qn("a:prstDash"), val="solid")

    eff_lst = etree.SubElement(fmt_scheme, qn("a:effectStyleLst"))
    for _ in range(3):
        es = etree.SubElement(eff_lst, qn("a:effectStyle"))
        etree.SubElement(es, qn("a:effectLst"))

    bg_fill_lst = etree.SubElement(fmt_scheme, qn("a:bgFillStyleLst"))
    for _ in range(3):
        sf = etree.SubElement(bg_fill_lst, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:schemeClr"), val="phClr")

    etree.SubElement(theme, qn("a:objectDefaults"))
    etree.SubElement(theme, qn("a:extraClrSchemeLst"))
    return _xml_bytes(theme)


def _append_default_levels(container: XmlElement, *, default_sz: str = "1800") -> None:
    """Populate lvl1pPr..lvl9pPr defaulting to Arial, tx1 (black), and left alignment."""
    for lvl in range(1, 10):
        lvl_ppr = etree.SubElement(
            container,
            qn(f"a:lvl{lvl}pPr"),
            marL=str((lvl - 1) * 457200),
            algn="l",
            defTabSz="457200",
            rtl="0",
            eaLnBrk="1",
            latinLnBrk="0",
            hangingPunct="1",
        )
        def_rpr = etree.SubElement(lvl_ppr, qn("a:defRPr"), sz=default_sz, kern="1200")
        sf = etree.SubElement(def_rpr, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:schemeClr"), val="tx1")
        etree.SubElement(def_rpr, qn("a:latin"), typeface="Arial")
        etree.SubElement(def_rpr, qn("a:ea"), typeface="Arial")
        etree.SubElement(def_rpr, qn("a:cs"), typeface="Arial")


def _build_slide_master_xml() -> bytes:
    """Build ``ppt/slideMasters/slideMaster1.xml``."""
    master = etree.Element(
        qn("p:sldMaster"),
        nsmap={"a": A_NS, "r": R_NS, "p": P_NS},
    )
    c_sld = etree.SubElement(master, qn("p:cSld"))
    bg = etree.SubElement(c_sld, qn("p:bg"))
    bg_ref = etree.SubElement(bg, qn("p:bgRef"), idx="1001")
    etree.SubElement(bg_ref, qn("a:schemeClr"), val="bg1")

    sp_tree = etree.SubElement(c_sld, qn("p:spTree"))
    nv_grp = etree.SubElement(sp_tree, qn("p:nvGrpSpPr"))
    etree.SubElement(nv_grp, qn("p:cNvPr"), id="1", name="")
    etree.SubElement(nv_grp, qn("p:cNvGrpSpPr"))
    etree.SubElement(nv_grp, qn("p:nvPr"))
    grp_pr = etree.SubElement(sp_tree, qn("p:grpSpPr"))
    xfrm = etree.SubElement(grp_pr, qn("a:xfrm"))
    etree.SubElement(xfrm, qn("a:off"), x="0", y="0")
    etree.SubElement(xfrm, qn("a:ext"), cx="0", cy="0")
    etree.SubElement(xfrm, qn("a:chOff"), x="0", y="0")
    etree.SubElement(xfrm, qn("a:chExt"), cx="0", cy="0")

    etree.SubElement(
        master,
        qn("p:clrMap"),
        bg1="lt1",
        tx1="dk1",
        bg2="lt2",
        tx2="dk2",
        accent1="accent1",
        accent2="accent2",
        accent3="accent3",
        accent4="accent4",
        accent5="accent5",
        accent6="accent6",
        hlink="hlink",
        folHlink="folHlink",
    )

    sld_layout_id_lst = etree.SubElement(master, qn("p:sldLayoutIdLst"))
    etree.SubElement(
        sld_layout_id_lst,
        qn("p:sldLayoutId"),
        attrib={"id": "2147483649", qn("r:id"): "rId1"},
    )

    tx_styles = etree.SubElement(master, qn("p:txStyles"))
    title_style = etree.SubElement(tx_styles, qn("p:titleStyle"))
    _append_default_levels(title_style, default_sz="4400")
    body_style = etree.SubElement(tx_styles, qn("p:bodyStyle"))
    _append_default_levels(body_style, default_sz="2000")
    other_style = etree.SubElement(tx_styles, qn("p:otherStyle"))
    _append_default_levels(other_style, default_sz="1800")

    return _xml_bytes(master)


def _build_slide_master_rels_xml() -> bytes:
    """Build ``ppt/slideMasters/_rels/slideMaster1.xml.rels``."""
    root = etree.Element(f"{{{REL_NS}}}Relationships", nsmap=_nsmap({None: REL_NS}))
    etree.SubElement(
        root,
        f"{{{REL_NS}}}Relationship",
        Id="rId1",
        Type=REL_TYPE_SLIDE_LAYOUT,
        Target="../slideLayouts/slideLayout1.xml",
    )
    etree.SubElement(
        root,
        f"{{{REL_NS}}}Relationship",
        Id="rId2",
        Type=REL_TYPE_THEME,
        Target="../theme/theme1.xml",
    )
    return _xml_bytes(root)


def _build_blank_slide_layout_xml() -> bytes:
    """Build clean blank ``ppt/slideLayouts/slideLayout1.xml``."""
    layout = etree.Element(
        qn("p:sldLayout"),
        type="blank",
        preserve="1",
        nsmap={"a": A_NS, "r": R_NS, "p": P_NS},
    )
    c_sld = etree.SubElement(layout, qn("p:cSld"), name="Blank")
    sp_tree = etree.SubElement(c_sld, qn("p:spTree"))
    nv_grp = etree.SubElement(sp_tree, qn("p:nvGrpSpPr"))
    etree.SubElement(nv_grp, qn("p:cNvPr"), id="1", name="")
    etree.SubElement(nv_grp, qn("p:cNvGrpSpPr"))
    etree.SubElement(nv_grp, qn("p:nvPr"))
    grp_pr = etree.SubElement(sp_tree, qn("p:grpSpPr"))
    xfrm = etree.SubElement(grp_pr, qn("a:xfrm"))
    etree.SubElement(xfrm, qn("a:off"), x="0", y="0")
    etree.SubElement(xfrm, qn("a:ext"), cx="0", cy="0")
    etree.SubElement(xfrm, qn("a:chOff"), x="0", y="0")
    etree.SubElement(xfrm, qn("a:chExt"), cx="0", cy="0")

    clr_ovr = etree.SubElement(layout, qn("p:clrMapOvr"))
    etree.SubElement(clr_ovr, qn("a:masterClrMapping"))
    return _xml_bytes(layout)


def _build_slide_layout_rels_xml() -> bytes:
    """Build ``ppt/slideLayouts/_rels/slideLayout1.xml.rels``."""
    root = etree.Element(f"{{{REL_NS}}}Relationships", nsmap=_nsmap({None: REL_NS}))
    etree.SubElement(
        root,
        f"{{{REL_NS}}}Relationship",
        Id="rId1",
        Type=REL_TYPE_SLIDE_MASTER,
        Target="../slideMasters/slideMaster1.xml",
    )
    return _xml_bytes(root)


def _build_pres_props_xml() -> bytes:
    """Build ``ppt/presProps.xml``."""
    root = etree.Element(
        qn("p:presentationPr"),
        nsmap={"a": A_NS, "r": R_NS, "p": P_NS},
    )
    return _xml_bytes(root)


def _build_view_props_xml() -> bytes:
    """Build ``ppt/viewProps.xml``."""
    root = etree.Element(
        qn("p:viewPr"),
        nsmap={"a": A_NS, "r": R_NS, "p": P_NS},
    )
    norm_view = etree.SubElement(root, qn("p:normalViewPr"))
    etree.SubElement(norm_view, qn("p:restoredLeft"), sz="15620")
    etree.SubElement(norm_view, qn("p:restoredTop"), sz="94660")
    slide_view = etree.SubElement(root, qn("p:slideViewPr"))
    c_sld_view = etree.SubElement(slide_view, qn("p:cSldViewPr"))
    c_view = etree.SubElement(c_sld_view, qn("p:cViewPr"), varScale="1")
    scale = etree.SubElement(c_view, qn("p:scale"))
    etree.SubElement(scale, qn("a:sx"), n="100", d="100")
    etree.SubElement(scale, qn("a:sy"), n="100", d="100")
    etree.SubElement(c_view, qn("p:origin"), x="0", y="0")
    etree.SubElement(root, qn("p:gridSpacing"), cx="76200", cy="76200")
    return _xml_bytes(root)


def _build_table_styles_xml() -> bytes:
    """Build ``ppt/tableStyles.xml``."""
    root = etree.Element(
        qn("a:tblStyleLst"),
        attrib={"def": "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"},
        nsmap={"a": A_NS},
    )
    return _xml_bytes(root)


def _build_presentation_xml_and_rels(
    *,
    emitted_slides: Sequence[tuple[int, SlideNode, bool]],
    custom_shows: Mapping[str, CustomShowDef],
    orig_slide_num_to_emitted: Mapping[int, int],
    slide_width_emu: int,
    slide_height_emu: int,
) -> tuple[bytes, bytes]:
    """Build ``ppt/presentation.xml`` and ``ppt/_rels/presentation.xml.rels``."""
    rels_root = etree.Element(f"{{{REL_NS}}}Relationships", nsmap=_nsmap({None: REL_NS}))

    def _add_pres_rel(r_id: str, rel_type: str, target: str) -> None:
        etree.SubElement(
            rels_root,
            f"{{{REL_NS}}}Relationship",
            Id=r_id,
            Type=rel_type,
            Target=target,
        )

    _add_pres_rel("rId1", REL_TYPE_SLIDE_MASTER, "slideMasters/slideMaster1.xml")
    _add_pres_rel("rId2", REL_TYPE_PRES_PROPS, "presProps.xml")
    _add_pres_rel("rId3", REL_TYPE_VIEW_PROPS, "viewProps.xml")
    _add_pres_rel("rId4", REL_TYPE_THEME, "theme/theme1.xml")
    _add_pres_rel("rId5", REL_TYPE_TABLE_STYLES, "tableStyles.xml")

    emitted_idx_to_rid: dict[int, str] = {}
    next_rid = 6
    for emitted_idx, _, _ in emitted_slides:
        r_id = f"rId{next_rid}"
        next_rid += 1
        _add_pres_rel(r_id, REL_TYPE_SLIDE, f"slides/slide{emitted_idx}.xml")
        emitted_idx_to_rid[emitted_idx] = r_id

    pres = etree.Element(
        qn("p:presentation"),
        saveSubsetFonts="1",
        autoCompressPictures="0",
        nsmap={"a": A_NS, "r": R_NS, "p": P_NS},
    )

    # ECMA-376 CT_Presentation child order:
    # sldMasterIdLst -> sldIdLst -> sldSz -> notesSz -> custShowLst -> defaultTextStyle
    master_lst = etree.SubElement(pres, qn("p:sldMasterIdLst"))
    etree.SubElement(
        master_lst,
        qn("p:sldMasterId"),
        attrib={"id": "2147483648", qn("r:id"): "rId1"},
    )

    if emitted_slides:
        sld_id_lst = etree.SubElement(pres, qn("p:sldIdLst"))
        for emitted_idx, _, _ in emitted_slides:
            etree.SubElement(
                sld_id_lst,
                qn("p:sldId"),
                attrib={
                    "id": str(255 + emitted_idx),
                    qn("r:id"): emitted_idx_to_rid[emitted_idx],
                },
            )

    sld_sz_attrib = {"cx": str(slide_width_emu), "cy": str(slide_height_emu)}
    if slide_width_emu == DEFAULT_SLIDE_WIDTH_EMU and slide_height_emu == DEFAULT_SLIDE_HEIGHT_EMU:
        sld_sz_attrib["type"] = "screen16x9"
    etree.SubElement(pres, qn("p:sldSz"), attrib=sld_sz_attrib)
    etree.SubElement(pres, qn("p:notesSz"), cx="6858000", cy="9144000")

    if custom_shows:
        ordered_shows = sorted(custom_shows.values(), key=lambda show: show.id)
        cust_lst = etree.SubElement(pres, qn("p:custShowLst"))
        for show in ordered_shows:
            show_el = etree.SubElement(
                cust_lst,
                qn("p:custShow"),
                name=sanitize_xml_text(show.name),
                id=str(show.id),
            )
            sld_lst = etree.SubElement(show_el, qn("p:sldLst"))
            for orig_slide_num in show.slide_numbers:
                emitted_idx = orig_slide_num_to_emitted.get(orig_slide_num)
                if emitted_idx is None:
                    continue
                target_rid = emitted_idx_to_rid.get(emitted_idx)
                if target_rid:
                    etree.SubElement(sld_lst, qn("p:sld"), attrib={qn("r:id"): target_rid})

    default_tx = etree.SubElement(pres, qn("p:defaultTextStyle"))
    def_ppr = etree.SubElement(default_tx, qn("a:defPPr"))
    etree.SubElement(def_ppr, qn("a:defRPr"), lang="en-US")
    _append_default_levels(default_tx, default_sz="1800")

    return _xml_bytes(pres), _xml_bytes(rels_root)


def _index_media_blobs(assets: Sequence[MediaBlob]) -> tuple[list[MediaBlob], dict[str, MediaBlob]]:
    """Deduplicate MediaBlobs by canonical filename and build flexible lookup keys."""
    unique_blobs: list[MediaBlob] = []
    seen_filenames: set[str] = set()
    lookup: dict[str, MediaBlob] = {}

    for blob in assets:
        canonical = posixpath.basename(blob.filename or blob.ref.media_path)
        if not canonical:
            continue
        if canonical not in seen_filenames:
            seen_filenames.add(canonical)
            unique_blobs.append(blob)
            canonical_blob = blob
        else:
            canonical_blob = lookup[canonical]

        lookup.setdefault(canonical, canonical_blob)
        if blob.ref.id:
            lookup.setdefault(blob.ref.id, canonical_blob)
        if blob.ref.filename:
            lookup.setdefault(blob.ref.filename, canonical_blob)
        if blob.ref.media_path:
            lookup.setdefault(blob.ref.media_path, canonical_blob)
            lookup.setdefault(f"ppt/{blob.ref.media_path.lstrip('/')}", canonical_blob)

    return unique_blobs, lookup


def _order_slides_for_emission(
    doc: DeckDocument,
) -> tuple[list[tuple[int, SlideNode, bool]], dict[int, int]]:
    """Order visible slides first, then linked slides sorted numerically by slide number.

    Returns ``(emitted_slides, orig_slide_num_to_emitted)`` where each item is
    ``(emitted_1_indexed_position, SlideNode, hidden_flag)``.
    """
    emitted: list[tuple[int, SlideNode, bool]] = []
    orig_to_emitted: dict[int, int] = {}

    for slide in doc.slides:
        emitted_idx = len(emitted) + 1
        emitted.append((emitted_idx, slide, False))
        orig_to_emitted[slide.slide_number] = emitted_idx

    def _linked_sort_key(item: tuple[str, SlideNode]) -> tuple[int, int, str]:
        key_str, slide_node = item
        if key_str.isdigit():
            return (0, int(key_str), key_str)
        return (1, slide_node.slide_number, key_str)

    for key_str, slide in sorted(doc.linked_slides.items(), key=_linked_sort_key):
        emitted_idx = len(emitted) + 1
        emitted.append((emitted_idx, slide, True))
        orig_to_emitted[slide.slide_number] = emitted_idx
        if key_str.isdigit():
            orig_to_emitted.setdefault(int(key_str), emitted_idx)

    return emitted, orig_to_emitted


def build_pptx_package(
    document: DeckDocument,
    assets: Sequence[MediaBlob] = (),
    *,
    slide_width_emu: int = DEFAULT_SLIDE_WIDTH_EMU,
    slide_height_emu: int = DEFAULT_SLIDE_HEIGHT_EMU,
    preserve_theme: bool = True,
) -> tuple[bytes, list[Diagnostic]]:
    """Assemble a complete standards-compliant OPC ``.pptx`` package in memory."""
    diagnostics: list[Diagnostic] = []
    scheme_colors, theme_map = _build_effective_theme_map(
        document, preserve_theme=preserve_theme
    )
    unique_media, media_lookup = _index_media_blobs(assets)

    emitted_slides, orig_to_emitted = _order_slides_for_emission(document)
    hidden_count = sum(1 for _, _, is_hidden in emitted_slides if is_hidden)

    is_canvas_native = (
        document.source_dimensions.width == document.target_canvas.width
        and document.source_dimensions.height == document.target_canvas.height
        and abs(document.scale_factor - 1.0) < 1e-3
    )
    stroke_emu_per_px = (
        min(
            slide_width_emu / max(document.target_canvas.width, 1),
            slide_height_emu / max(document.target_canvas.height, 1),
        )
        if is_canvas_native
        else float(EMU_PER_STROKE_PX)
    )

    metrics = SlideMetrics(
        slide_width_emu=slide_width_emu,
        slide_height_emu=slide_height_emu,
        canvas_width=document.target_canvas.width,
        canvas_height=document.target_canvas.height,
        stroke_emu_per_px=stroke_emu_per_px,
    )

    pres_xml, pres_rels_xml = _build_presentation_xml_and_rels(
        emitted_slides=emitted_slides,
        custom_shows=document.custom_shows,
        orig_slide_num_to_emitted=orig_to_emitted,
        slide_width_emu=slide_width_emu,
        slide_height_emu=slide_height_emu,
    )

    parts: dict[str, bytes] = {
        "[Content_Types].xml": _build_content_types_xml(len(emitted_slides), unique_media),
        "_rels/.rels": _build_root_rels_xml(),
        "docProps/core.xml": _build_core_props_xml(document),
        "docProps/app.xml": _build_app_props_xml(len(emitted_slides), hidden_count),
        "ppt/presentation.xml": pres_xml,
        "ppt/_rels/presentation.xml.rels": pres_rels_xml,
        "ppt/theme/theme1.xml": _build_theme_xml(scheme_colors),
        "ppt/slideMasters/slideMaster1.xml": _build_slide_master_xml(),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": _build_slide_master_rels_xml(),
        "ppt/slideLayouts/slideLayout1.xml": _build_blank_slide_layout_xml(),
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": _build_slide_layout_rels_xml(),
        "ppt/presProps.xml": _build_pres_props_xml(),
        "ppt/viewProps.xml": _build_view_props_xml(),
        "ppt/tableStyles.xml": _build_table_styles_xml(),
    }

    for blob in unique_media:
        canonical = posixpath.basename(blob.filename or blob.ref.media_path)
        parts[f"ppt/media/{canonical}"] = blob.data

    for emitted_idx, slide_node, is_hidden in emitted_slides:
        ctx = SlideBuildContext(
            slide=slide_node,
            emitted_slide_index=emitted_idx,
            hidden=is_hidden,
            metrics=metrics,
            theme_map=theme_map,
            custom_shows=document.custom_shows,
            orig_slide_num_to_emitted=orig_to_emitted,
            media_by_key=media_lookup,
            diagnostics=diagnostics,
        )
        sld_root, rels_builder = build_slide_xml(ctx)
        parts[f"ppt/slides/slide{emitted_idx}.xml"] = _xml_bytes(sld_root)
        parts[f"ppt/slides/_rels/slide{emitted_idx}.xml.rels"] = rels_builder.to_xml_bytes()

    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for part_name, payload in parts.items():
            zf.writestr(part_name, payload)

    return buffer.getvalue(), diagnostics


__all__ = [
    "DEFAULT_MBS_THEME_SCHEME",
    "MEDIA_CONTENT_TYPES",
    "build_pptx_package",
]
