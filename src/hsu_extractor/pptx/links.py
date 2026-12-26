"""Pure lxml custom-show parser and DrawingML hyperlink resolver."""

from __future__ import annotations

import re
from collections.abc import Mapping

from hsu_extractor.domain.document import CustomShowDef
from hsu_extractor.domain.elements import Hyperlink
from hsu_extractor.pptx.archive import PptxArchive, Relationship, SlideXmlContext
from hsu_extractor.pptx.namespaces import XmlElement, find, findall, get_attr, get_cnvpr

_CUSTOMSHOW_ID_RE = re.compile(r"id=(\d+)", re.IGNORECASE)
_SLIDE_TARGET_RE = re.compile(r"slide(\d+)\.xml$", re.IGNORECASE)
_EXTERNAL_URL_PREFIXES = ("http://", "https://", "mailto:", "ftp://")


def _build_rid_to_slide_number(
    presentation_root: XmlElement,
    presentation_rels: Mapping[str, Relationship],
    slide_part_to_number: Mapping[str, int] | None = None,
) -> dict[str, int]:
    """Build a mapping of presentation relationship ID -> 1-indexed slide number."""
    part_to_num: dict[str, int] = dict(slide_part_to_number) if slide_part_to_number else {}
    if not part_to_num:
        sld_id_lst = find(presentation_root, "p:sldIdLst")
        if sld_id_lst is not None:
            for idx, sld_id_elem in enumerate(findall(sld_id_lst, "p:sldId"), start=1):
                r_id = get_attr(sld_id_elem, "r:id")
                if r_id and r_id in presentation_rels:
                    resolved = presentation_rels[r_id].resolved_path
                    if resolved:
                        part_to_num[resolved] = idx

    rid_to_slide: dict[str, int] = {}
    for r_id, rel in presentation_rels.items():
        if rel.resolved_path and rel.resolved_path in part_to_num:
            rid_to_slide[r_id] = part_to_num[rel.resolved_path]
            continue
        target_lower = rel.target.lower()
        if (
            "slide" in target_lower
            and "layout" not in target_lower
            and "master" not in target_lower
        ):
            match = _SLIDE_TARGET_RE.search(rel.target)
            if match:
                rid_to_slide[r_id] = int(match.group(1))
    return rid_to_slide


def parse_custom_shows(
    presentation_root: XmlElement,
    presentation_rels: Mapping[str, Relationship],
    *,
    slide_part_to_number: Mapping[str, int] | None = None,
) -> tuple[dict[str, CustomShowDef], set[int]]:
    """Parse p:custShowLst/p:custShow entries from presentation.xml.

    Returns a tuple of:
    - dict mapping string show ID (e.g. "0") -> CustomShowDef
    - set of 1-indexed slide numbers referenced across all custom shows
    """
    rid_to_slide = _build_rid_to_slide_number(
        presentation_root,
        presentation_rels,
        slide_part_to_number=slide_part_to_number,
    )

    custom_shows: dict[str, CustomShowDef] = {}
    referenced_slides: set[int] = set()

    for cust_show in findall(presentation_root, ".//p:custShow"):
        show_id_attr = cust_show.get("id")
        if show_id_attr is None:
            continue
        try:
            show_id = int(show_id_attr)
        except ValueError:
            continue

        show_name = cust_show.get("name", "")
        slide_numbers: list[int] = []
        for sld_ref in findall(cust_show, ".//p:sld"):
            r_id = get_attr(sld_ref, "r:id")
            if r_id and r_id in rid_to_slide:
                slide_num = rid_to_slide[r_id]
                slide_numbers.append(slide_num)
                referenced_slides.add(slide_num)

        custom_shows[str(show_id)] = CustomShowDef(
            id=show_id,
            name=show_name,
            slide_numbers=slide_numbers,
        )

    return custom_shows, referenced_slides


def parse_custom_shows_from_archive(
    archive: PptxArchive,
) -> tuple[dict[str, CustomShowDef], set[int]]:
    """Parse custom show definitions directly from a loaded PptxArchive."""
    part_to_num = {slide.part_path: slide.slide_number for slide in archive.slides}
    return parse_custom_shows(
        archive.presentation_root,
        archive.presentation_rels,
        slide_part_to_number=part_to_num,
    )


def _lookup_custom_show(
    show_id: int,
    custom_shows: Mapping[str, CustomShowDef] | Mapping[int, CustomShowDef] | None,
) -> CustomShowDef | None:
    """Look up a CustomShowDef by int or string show ID."""
    if not custom_shows:
        return None
    str_key = str(show_id)
    if str_key in custom_shows:
        return custom_shows[str_key]  # type: ignore[index]
    if show_id in custom_shows:
        return custom_shows[show_id]  # type: ignore[index]
    return None


def _is_external_relationship(rel: Relationship) -> bool:
    """Return True when an OPC relationship points to an external target or URL."""
    if rel.target_mode and rel.target_mode.lower() == "external":
        return True
    target_lower = rel.target.lower()
    return target_lower.startswith(_EXTERNAL_URL_PREFIXES)


def _resolve_slide_number(
    r_id: str,
    slide_rels: Mapping[str, int] | None,
    relationships: Mapping[str, Relationship] | None,
) -> int | None:
    """Resolve a slide-jump relationship ID to its 1-indexed slide number."""
    if slide_rels and r_id in slide_rels:
        return slide_rels[r_id]
    if relationships and r_id in relationships:
        rel = relationships[r_id]
        match = _SLIDE_TARGET_RE.search(rel.resolved_path or rel.target)
        if match:
            return int(match.group(1))
    return None


def _parse_hlink_click(
    hlink: XmlElement,
    *,
    relationships: Mapping[str, Relationship] | None = None,
    slide_rels: Mapping[str, int] | None = None,
    custom_shows: Mapping[str, CustomShowDef] | Mapping[int, CustomShowDef] | None = None,
    include_external_urls: bool = True,
) -> Hyperlink | None:
    """Parse a single a:hlinkClick element into a typed Hyperlink."""
    action = hlink.get("action", "") or ""
    r_id = get_attr(hlink, "r:id") or ""
    action_lower = action.lower()

    if "customshow" in action_lower:
        match = _CUSTOMSHOW_ID_RE.search(action)
        if match:
            show_id = int(match.group(1))
            show_def = _lookup_custom_show(show_id, custom_shows)
            return Hyperlink(
                type="customshow",
                id=show_id,
                name=show_def.name if show_def is not None else None,
                return_here="return=true" in action_lower,
            )

    if "hlinksldjump" in action_lower and r_id:
        target_slide = _resolve_slide_number(r_id, slide_rels, relationships)
        if target_slide is not None:
            return Hyperlink(type="slide", slide_number=target_slide)
        return Hyperlink(type="slide", r_id=r_id)

    if "hlinkshowjump" in action_lower:
        return Hyperlink(type="action", action=action)

    if action:
        ext_url: str | None = None
        if r_id and relationships and r_id in relationships:
            rel = relationships[r_id]
            if _is_external_relationship(rel) and rel.target:
                ext_url = rel.target
        return Hyperlink(type="action", action=action, url=ext_url)

    if include_external_urls and r_id and relationships and r_id in relationships:
        rel = relationships[r_id]
        if _is_external_relationship(rel) and rel.target:
            return Hyperlink(type="url", url=rel.target, r_id=r_id)

    return None


def resolve_hyperlink(
    hyperlink: Hyperlink,
    *,
    slide_ctx: SlideXmlContext | None = None,
    relationships: Mapping[str, Relationship] | None = None,
    slide_rels: Mapping[str, int] | None = None,
    custom_shows: Mapping[str, CustomShowDef] | Mapping[int, CustomShowDef] | None = None,
) -> Hyperlink:
    """Resolve slide numbers, custom show names, or external URLs on an existing Hyperlink."""
    eff_rels = relationships if relationships is not None else (
        slide_ctx.relationships if slide_ctx is not None else None
    )
    eff_slide_rels = slide_rels if slide_rels is not None else (
        slide_ctx.slide_rels if slide_ctx is not None else None
    )

    if hyperlink.type == "slide" and hyperlink.slide_number is None and hyperlink.r_id:
        target_slide = _resolve_slide_number(hyperlink.r_id, eff_slide_rels, eff_rels)
        if target_slide is not None:
            return hyperlink.model_copy(update={"slide_number": target_slide, "r_id": None})

    if hyperlink.type == "customshow" and hyperlink.id is not None and hyperlink.name is None:
        show_def = _lookup_custom_show(hyperlink.id, custom_shows)
        if show_def is not None:
            return hyperlink.model_copy(update={"name": show_def.name})

    if hyperlink.type == "url" and hyperlink.url is None and hyperlink.r_id and eff_rels:
        rel = eff_rels.get(hyperlink.r_id)
        if rel is not None and rel.target:
            return hyperlink.model_copy(update={"url": rel.target})

    return hyperlink


def extract_hyperlink_from_element(
    elem: XmlElement,
    *,
    slide_ctx: SlideXmlContext | None = None,
    relationships: Mapping[str, Relationship] | None = None,
    slide_rels: Mapping[str, int] | None = None,
    custom_shows: Mapping[str, CustomShowDef] | Mapping[int, CustomShowDef] | None = None,
    include_external_urls: bool = True,
) -> Hyperlink | None:
    """Extract and resolve the primary a:hlinkClick on a shape, picture, or its text runs.

    Shape/picture-level links on p:cNvPr take precedence over text-run links.
    """
    eff_rels = relationships if relationships is not None else (
        slide_ctx.relationships if slide_ctx is not None else None
    )
    eff_slide_rels = slide_rels if slide_rels is not None else (
        slide_ctx.slide_rels if slide_ctx is not None else None
    )

    cnvpr = get_cnvpr(elem)
    if cnvpr is not None:
        hlink_click = find(cnvpr, "a:hlinkClick")
        if hlink_click is not None:
            parsed = _parse_hlink_click(
                hlink_click,
                relationships=eff_rels,
                slide_rels=eff_slide_rels,
                custom_shows=custom_shows,
                include_external_urls=include_external_urls,
            )
            if parsed is not None:
                return parsed

    for hlink_click in findall(elem, ".//a:hlinkClick"):
        parsed = _parse_hlink_click(
            hlink_click,
            relationships=eff_rels,
            slide_rels=eff_slide_rels,
            custom_shows=custom_shows,
            include_external_urls=include_external_urls,
        )
        if parsed is not None:
            return parsed

    return None


def extract_all_hyperlinks_from_element(
    elem: XmlElement,
    *,
    slide_ctx: SlideXmlContext | None = None,
    relationships: Mapping[str, Relationship] | None = None,
    slide_rels: Mapping[str, int] | None = None,
    custom_shows: Mapping[str, CustomShowDef] | Mapping[int, CustomShowDef] | None = None,
    include_external_urls: bool = True,
) -> list[Hyperlink]:
    """Extract all resolved a:hlinkClick entries on a shape/picture and its text runs."""
    eff_rels = relationships if relationships is not None else (
        slide_ctx.relationships if slide_ctx is not None else None
    )
    eff_slide_rels = slide_rels if slide_rels is not None else (
        slide_ctx.slide_rels if slide_ctx is not None else None
    )

    links: list[Hyperlink] = []
    for hlink_click in findall(elem, ".//a:hlinkClick"):
        parsed = _parse_hlink_click(
            hlink_click,
            relationships=eff_rels,
            slide_rels=eff_slide_rels,
            custom_shows=custom_shows,
            include_external_urls=include_external_urls,
        )
        if parsed is not None:
            links.append(parsed)
    return links
