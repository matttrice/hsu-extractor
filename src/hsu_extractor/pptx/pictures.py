"""Pure lxml PowerPoint picture (p:pic) parser resolving media assets, borders, and links."""

from __future__ import annotations

from collections.abc import Callable, Mapping

from hsu_extractor.domain.assets import AssetRef
from hsu_extractor.domain.document import CustomShowDef
from hsu_extractor.domain.elements import PictureElement
from hsu_extractor.domain.styles import StrokeSpec
from hsu_extractor.pptx.archive import PptxArchive, Relationship, SlideXmlContext
from hsu_extractor.pptx.links import extract_hyperlink_from_element
from hsu_extractor.pptx.namespaces import (
    XmlElement,
    find,
    findall,
    get_attr,
    get_cnvpr,
    get_shape_id,
    get_shape_name,
)
from hsu_extractor.pptx.tables import (
    GroupTransform,
    LayoutResolver,
    compute_ancestor_group_transform,
    emu_to_px_rounded,
    extract_layout_from_xfrm,
    get_enclosing_group_id,
)
from hsu_extractor.pptx.text import extract_color_from_solid_fill

AssetRefLookup = Callable[[str], AssetRef | None]

_PIC_DASH_MAP: dict[str, str] = {
    "dash": "dash",
    "dashDot": "dashDot",
    "dashDotDot": "dashDotDot",
    "lgDash": "lgDash",
    "lgDashDot": "lgDashDot",
    "lgDashDotDot": "lgDashDotDot",
    "sysDash": "sysDash",
    "sysDot": "dot",
    "dot": "dot",
}


def _extract_picture_border(
    sp_pr: XmlElement | None,
    theme_colors: Mapping[str, str] | None = None,
) -> StrokeSpec | None:
    """Extract border StrokeSpec from a picture's p:spPr/a:ln element."""
    if sp_pr is None:
        return None
    ln = find(sp_pr, "a:ln")
    if ln is None:
        return None

    width: int | None = None
    width_attr = ln.get("w")
    if width_attr:
        width = emu_to_px_rounded(int(width_attr))

    color: str | None = None
    theme_color: str | None = None
    color_value = extract_color_from_solid_fill(find(ln, "a:solidFill"), theme_colors)
    if color_value is not None:
        color = color_value.hex
        theme_color = color_value.theme_color

    dash: str | None = None
    prst_dash = find(ln, "a:prstDash")
    if prst_dash is not None:
        dash_val = prst_dash.get("val")
        if dash_val and dash_val != "solid":
            dash = _PIC_DASH_MAP.get(dash_val, dash_val)

    if width is None and color is None and theme_color is None and dash is None:
        return None

    return StrokeSpec(
        width=width,
        color=color,
        color_value=color_value,
        theme_color=theme_color,
        dash=dash,
    )


def parse_picture_element(
    pic_elem: XmlElement,
    *,
    image_rels: Mapping[str, str],
    slide_ctx: SlideXmlContext | None = None,
    relationships: Mapping[str, Relationship] | None = None,
    slide_rels: Mapping[str, int] | None = None,
    custom_shows: Mapping[str, CustomShowDef] | Mapping[int, CustomShowDef] | None = None,
    archive: PptxArchive | None = None,
    asset_ref_lookup: AssetRefLookup | None = None,
    slide_width: float | None = None,
    slide_height: float | None = None,
    theme_colors: Mapping[str, str] | None = None,
    group_transforms: Mapping[str, GroupTransform] | None = None,
    layout_resolver: LayoutResolver | None = None,
    z_index: int | None = None,
) -> PictureElement | None:
    """Parse a single OOXML p:pic element into a PictureElement model."""
    cnvpr = get_cnvpr(pic_elem)
    if cnvpr is None:
        return None
    shape_id = cnvpr.get("id")
    if not shape_id:
        return None

    shape_name = get_shape_name(pic_elem)
    description = cnvpr.get("descr") or None

    blip = find(pic_elem, "p:blipFill/a:blip")
    if blip is None:
        return None
    embed_rid = get_attr(blip, "r:embed")
    if not embed_rid:
        return None

    image_filename = image_rels.get(embed_rid)
    if not image_filename:
        return None

    asset_ref: AssetRef | None = None
    if asset_ref_lookup is not None:
        asset_ref = asset_ref_lookup(image_filename)
    elif archive is not None:
        asset_ref = archive.get_asset_ref(image_filename)

    sp_pr = find(pic_elem, "p:spPr")
    if layout_resolver is not None:
        layout = layout_resolver(pic_elem, shape_id)
    else:
        if group_transforms is not None and shape_id in group_transforms:
            group_xform = group_transforms[shape_id]
        else:
            group_xform = compute_ancestor_group_transform(pic_elem)
        xfrm = find(sp_pr, "a:xfrm") if sp_pr is not None else None
        layout = extract_layout_from_xfrm(
            xfrm,
            slide_width=slide_width,
            slide_height=slide_height,
            group_xform=group_xform,
        )

    line = _extract_picture_border(sp_pr, theme_colors=theme_colors)
    hyperlink = extract_hyperlink_from_element(
        pic_elem,
        slide_ctx=slide_ctx,
        relationships=relationships,
        slide_rels=slide_rels,
        custom_shows=custom_shows,
    )
    group_id = get_enclosing_group_id(pic_elem)

    return PictureElement(
        shape_id=shape_id,
        shape_name=shape_name,
        image=image_filename,
        asset_ref=asset_ref,
        description=description,
        z_index=z_index,
        group_id=group_id,
        layout=layout,
        line=line,
        hyperlink=hyperlink,
    )


def parse_pictures_from_slide(
    slide_ctx_or_root: SlideXmlContext | XmlElement,
    *,
    image_rels: Mapping[str, str] | None = None,
    relationships: Mapping[str, Relationship] | None = None,
    slide_rels: Mapping[str, int] | None = None,
    custom_shows: Mapping[str, CustomShowDef] | Mapping[int, CustomShowDef] | None = None,
    archive: PptxArchive | None = None,
    asset_ref_lookup: AssetRefLookup | None = None,
    slide_width: float | None = None,
    slide_height: float | None = None,
    shape_z_indices: Mapping[str, int] | None = None,
    theme_colors: Mapping[str, str] | None = None,
    group_transforms: Mapping[str, GroupTransform] | None = None,
    layout_resolver: LayoutResolver | None = None,
) -> dict[str, PictureElement]:
    """Parse all p:pic elements on a slide into a shape_id -> PictureElement mapping."""
    if isinstance(slide_ctx_or_root, SlideXmlContext):
        slide_ctx: SlideXmlContext | None = slide_ctx_or_root
        root = slide_ctx_or_root.root
        eff_image_rels: Mapping[str, str] = (
            image_rels if image_rels is not None else slide_ctx_or_root.image_rels
        )
    else:
        slide_ctx = None
        root = slide_ctx_or_root
        eff_image_rels = image_rels if image_rels is not None else {}

    eff_custom_shows = custom_shows
    if eff_custom_shows is None and archive is not None:
        eff_custom_shows = archive.custom_shows

    pictures: dict[str, PictureElement] = {}
    for pic_elem in findall(root, ".//p:pic"):
        sid = get_shape_id(pic_elem)
        z_idx = shape_z_indices.get(sid) if (shape_z_indices and sid) else None
        parsed = parse_picture_element(
            pic_elem,
            image_rels=eff_image_rels,
            slide_ctx=slide_ctx,
            relationships=relationships,
            slide_rels=slide_rels,
            custom_shows=eff_custom_shows,
            archive=archive,
            asset_ref_lookup=asset_ref_lookup,
            slide_width=slide_width,
            slide_height=slide_height,
            theme_colors=theme_colors,
            group_transforms=group_transforms,
            layout_resolver=layout_resolver,
            z_index=z_idx,
        )
        if parsed is not None and parsed.shape_id is not None:
            pictures[parsed.shape_id] = parsed

    return pictures
