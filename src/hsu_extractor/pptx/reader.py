"""Unified PPTX SlideExtractor and PptxDeckReader producing canonical 960x540 DeckDocument IR."""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from pathlib import Path

from hsu_extractor.domain.assets import MediaBlob
from hsu_extractor.domain.diagnostics import Diagnostic
from hsu_extractor.domain.document import (
    CustomShowDef,
    DeckDocument,
    SlideBackground,
    SlideNode,
)
from hsu_extractor.domain.elements import (
    AnimatedElement,
    Hyperlink,
    PictureElement,
    ShapeElement,
    SlideElement,
    StaticElement,
    TableCell,
    TableElement,
)
from hsu_extractor.domain.geometry import ArcPath, BoundingBox, LineEndpoints
from hsu_extractor.domain.styles import (
    AnimationSpec,
    ArrowEnds,
    CellBorders,
    CircleMarker,
    ColorValue,
    FontSpec,
    StrokeSpec,
)
from hsu_extractor.formats.mbs_json import format_display_file_path
from hsu_extractor.formats.mbs_theme import ColorRole, enrich_color_value
from hsu_extractor.pptx.adapter import AdaptedShape, AdaptedSlide, PptxPresentationAdapter
from hsu_extractor.pptx.animations import extract_slide_animations
from hsu_extractor.pptx.archive import PptxArchive, SlideXmlContext
from hsu_extractor.pptx.geometry import (
    CanvasTransform,
    GroupTransform,
    compute_canvas_transform,
    compute_group_membership,
    compute_group_transforms,
    extract_layout_from_element,
)
from hsu_extractor.pptx.links import (
    extract_hyperlink_from_element,
    parse_custom_shows_from_archive,
)
from hsu_extractor.pptx.namespaces import (
    XmlElement,
    find,
    findall,
    get_shape_id,
    get_shape_name,
)
from hsu_extractor.pptx.paths import (
    BLOCK_ARROW_PRESETS,
    CONNECTOR_LINE_PRESETS,
    CURVED_BLOCK_ARROWS,
    extract_arc_path,
    extract_arrow_ends,
    extract_block_arrow_geometry,
    extract_endpoint_markers,
    extract_line_endpoints,
    extract_stroke_from_shape,
    extract_svg_path_from_cust_geom,
    get_preset_geometry,
)
from hsu_extractor.pptx.pictures import parse_pictures_from_slide
from hsu_extractor.pptx.scripture import (
    annotate_slide_scripture_elements,
    is_title_placeholder_or_label,
    sanitize_scripture_block_font,
)
from hsu_extractor.pptx.tables import parse_tables_from_slide
from hsu_extractor.pptx.text import (
    extract_font_from_shape_xml,
    extract_styled_paragraphs_from_shape_xml,
    extract_text_and_markup_from_shape_xml,
    get_plain_text_from_shape_xml,
    postprocess_text_and_font,
)
from hsu_extractor.pptx.theme import (
    ThemeColorMap,
    extract_slide_background,
    extract_slide_transition,
    extract_theme_colors_from_archive,
    parse_theme_colors,
    resolve_shape_fill_color,
)
from hsu_extractor.service.ports import (
    ExtractOptions,
    ExtractRequest,
    ExtractResult,
)


@dataclass(frozen=True)
class _XmlShapeRecord:
    """Parsed XML metadata for a p:sp or p:cxnSp node on a slide."""

    shape_id: str
    name: str
    element: XmlElement
    text: str
    is_scripture: bool
    hyperlink: Hyperlink | None
    is_connector: bool


def _enrich_color(
    color: ColorValue | None,
    *,
    role: ColorRole,
    enabled: bool,
) -> ColorValue | None:
    """Optionally enrich a ColorValue with an MBS semantic theme token."""
    if color is None or not enabled:
        return color
    return enrich_color_value(color, role=role)


def _enrich_stroke(stroke: StrokeSpec | None, *, enabled: bool) -> StrokeSpec | None:
    """Optionally enrich a StrokeSpec's ColorValue with an MBS stroke token."""
    if stroke is None or not enabled:
        return stroke
    cv = stroke.color_value
    if cv is None and stroke.color is not None:
        cv = ColorValue(hex=stroke.color, theme_color=stroke.theme_color)
    enriched_cv = _enrich_color(cv, role="stroke", enabled=True)
    if enriched_cv is None or enriched_cv == stroke.color_value:
        return stroke
    return stroke.model_copy(update={"color_value": enriched_cv})


def _enrich_font(font: FontSpec | None, *, enabled: bool) -> FontSpec | None:
    """Optionally enrich a FontSpec's ColorValue with an MBS text token."""
    if font is None or not enabled:
        return font
    cv = font.color_value
    if cv is None and font.color is not None:
        cv = ColorValue(hex=font.color, theme_color=font.theme_color)
    enriched_cv = _enrich_color(cv, role="text", enabled=True)
    if enriched_cv is None or enriched_cv == font.color_value:
        return font
    return font.model_copy(update={"color_value": enriched_cv})


def _enrich_background(
    background: SlideBackground | None,
    *,
    enabled: bool,
) -> SlideBackground | None:
    """Optionally enrich a SlideBackground's ColorValue with an MBS background token."""
    if background is None or not enabled:
        return background
    cv = background.fill_color
    if cv is None and background.fill is not None:
        cv = ColorValue(hex=background.fill)
    enriched_cv = _enrich_color(cv, role="bg", enabled=True)
    if enriched_cv is None or enriched_cv == background.fill_color:
        return background
    return background.model_copy(update={"fill_color": enriched_cv})


def _enrich_table_element(table_elem: TableElement, *, enabled: bool) -> TableElement:
    """Optionally enrich ColorValues across table cells and cell borders."""
    if not enabled:
        return table_elem
    enriched_rows: list[list[TableCell]] = []
    for row in table_elem.table.cells:
        enriched_row: list[TableCell] = []
        for cell in row:
            updates: dict[str, object] = {}
            if cell.font is not None:
                enriched_font = _enrich_font(cell.font, enabled=True)
                if enriched_font is not cell.font:
                    updates["font"] = enriched_font
            if cell.fill_color is not None or cell.fill is not None:
                base_cv = cell.fill_color or ColorValue(hex=cell.fill)
                enriched_cv = _enrich_color(base_cv, role="bg", enabled=True)
                if enriched_cv != cell.fill_color:
                    updates["fill_color"] = enriched_cv
            if cell.borders is not None:
                b = cell.borders
                enriched_borders = CellBorders(
                    left=_enrich_stroke(b.left, enabled=True),
                    right=_enrich_stroke(b.right, enabled=True),
                    top=_enrich_stroke(b.top, enabled=True),
                    bottom=_enrich_stroke(b.bottom, enabled=True),
                )
                if enriched_borders != b:
                    updates["borders"] = enriched_borders
            enriched_row.append(cell.model_copy(update=updates) if updates else cell)
        enriched_rows.append(enriched_row)
    updated_table = table_elem.table.model_copy(update={"cells": enriched_rows})
    return table_elem.model_copy(update={"table": updated_table})


def _infer_xml_shape_type(elem: XmlElement, *, is_connector: bool, preset: str | None) -> str:
    """Infer a normalized shape_type string for XML-only fallback shapes."""
    if is_connector:
        return "connector"
    if preset in BLOCK_ARROW_PRESETS:
        return "arrow"
    if find(elem, "p:spPr/a:custGeom") is not None:
        return "freeform"
    if preset in CONNECTOR_LINE_PRESETS:
        return "connector"
    return "text_box"


class SlideExtractor:
    """Unified extractor converting both visible and hidden slides into SlideNode models."""

    def __init__(
        self,
        archive: PptxArchive,
        adapter: PptxPresentationAdapter,
        *,
        canvas: CanvasTransform,
        theme_map: ThemeColorMap,
        custom_shows: Mapping[str, CustomShowDef],
        options: ExtractOptions,
    ) -> None:
        self.archive = archive
        self.adapter = adapter
        self.canvas = canvas
        self.theme_map = theme_map
        self.theme_colors_dict: dict[str, str] = theme_map.to_mso_dict()
        self.custom_shows = custom_shows
        self.options = options
        self._primary_theme_path: str | None = (
            "ppt/theme/theme1.xml"
            if "ppt/theme/theme1.xml" in archive.themes
            else (sorted(archive.themes.keys())[0] if archive.themes else None)
        )

    def _resolve_slide_theme(self, slide_ctx: SlideXmlContext) -> ThemeColorMap:
        """Return the effective ThemeColorMap for a slide (per-master override or deck primary)."""
        if (
            slide_ctx.theme_root is not None
            and slide_ctx.theme_part_path != self._primary_theme_path
        ):
            clr_map = (
                find(slide_ctx.master_root, "p:clrMap")
                if slide_ctx.master_root is not None
                else None
            )
            return parse_theme_colors(slide_ctx.theme_root, clr_map_elem=clr_map)
        return self.theme_map

    def _collect_xml_shapes(
        self,
        slide_ctx: SlideXmlContext,
    ) -> tuple[dict[str, _XmlShapeRecord], dict[str, XmlElement]]:
        """Collect all p:sp then p:cxnSp elements in canonical XML order."""
        records: dict[str, _XmlShapeRecord] = {}
        xml_by_id: dict[str, XmlElement] = {}

        for sp in findall(slide_ctx.root, ".//p:sp"):
            shape_id = get_shape_id(sp)
            if not shape_id:
                continue
            shape_name = get_shape_name(sp)
            text, is_scripture = extract_text_and_markup_from_shape_xml(sp)
            hyperlink = extract_hyperlink_from_element(
                sp,
                slide_ctx=slide_ctx,
                custom_shows=self.custom_shows,
            )
            records[shape_id] = _XmlShapeRecord(
                shape_id=shape_id,
                name=shape_name,
                element=sp,
                text=text,
                is_scripture=is_scripture,
                hyperlink=hyperlink,
                is_connector=False,
            )
            xml_by_id[shape_id] = sp

        for cxn in findall(slide_ctx.root, ".//p:cxnSp"):
            shape_id = get_shape_id(cxn)
            if not shape_id:
                continue
            shape_name = get_shape_name(cxn)
            hyperlink = extract_hyperlink_from_element(
                cxn,
                slide_ctx=slide_ctx,
                custom_shows=self.custom_shows,
            )
            records[shape_id] = _XmlShapeRecord(
                shape_id=shape_id,
                name=shape_name,
                element=cxn,
                text="",
                is_scripture=False,
                hyperlink=hyperlink,
                is_connector=True,
            )
            xml_by_id[shape_id] = cxn

        return records, xml_by_id

    def _build_shape_from_adapted(
        self,
        record: _XmlShapeRecord,
        adapted_shape: AdaptedShape,
        *,
        slide_ctx: SlideXmlContext,
        slide_theme_map: ThemeColorMap,
        group_transform: GroupTransform | None,
        is_static: bool,
        animation_spec: AnimationSpec | None,
        group_id_override: str | None,
    ) -> ShapeElement:
        """Assemble a ShapeElement from a python-pptx AdaptedShape merged with pure-XML text."""
        pres_root = (
            slide_ctx.presentation_root
            if slide_ctx.presentation_root is not None
            else self.archive.presentation_root
        )
        visual = adapted_shape.extract_visual_properties(
            self.canvas,
            theme_map=slide_theme_map,
            group_transform=group_transform,
            layout_root=slide_ctx.layout_root,
            master_root=slide_ctx.master_root,
            presentation_root=pres_root,
        )
        hints = self.options.include_mbs_hints

        has_text = bool(record.text)
        has_nav_link = record.hyperlink is not None and record.hyperlink.type != "url"
        will_be_scripture = (
            record.is_scripture
            and not has_nav_link
            and not is_title_placeholder_or_label(visual.shape_type, record.name)
        )

        final_text: str | None = None
        final_font: FontSpec | None = None
        if has_text:
            processed_text, processed_font = postprocess_text_and_font(
                record.text,
                visual.font,
                layout=visual.layout,
                is_scripture=will_be_scripture,
            )
            final_text = processed_text or None
            final_font = _enrich_font(processed_font, enabled=hints)

        group_id = group_id_override if group_id_override is not None else visual.group_id

        base_fill_cv = visual.fill_color
        if base_fill_cv is None and visual.fill is not None:
            base_fill_cv = ColorValue(hex=visual.fill)

        element = ShapeElement(
            shape_id=record.shape_id,
            shape_name=record.name,
            shape_type=visual.shape_type,
            preset_geometry=visual.preset_geometry,
            static=is_static,
            z_index=visual.z_index,
            group_id=group_id,
            layout=visual.layout,
            text=final_text,
            font=final_font,
            paragraphs=list(visual.paragraphs) if has_text else [],
            fill=visual.fill,
            fill_color=_enrich_color(base_fill_cv, role="bg", enabled=hints),
            line=_enrich_stroke(visual.line, enabled=hints),
            arrow_ends=visual.arrow_ends,
            line_endpoints=visual.line_endpoints,
            arc_path=visual.arc_path,
            start_marker=visual.start_marker,
            end_marker=visual.end_marker,
            svg_path=visual.svg_path,
            hyperlink=record.hyperlink,
            animation=animation_spec,
        )
        return sanitize_scripture_block_font(element, is_scripture=record.is_scripture)

    def _build_shape_from_xml_fallback(
        self,
        record: _XmlShapeRecord,
        *,
        slide_ctx: SlideXmlContext,
        slide_theme_map: ThemeColorMap,
        slide_theme_dict: Mapping[str, str],
        group_transform: GroupTransform | None,
        group_membership: Mapping[str, str],
        is_static: bool,
        animation_spec: AnimationSpec | None,
        group_id_override: str | None,
    ) -> ShapeElement:
        """Assemble a ShapeElement purely from OOXML for shapes not enumerated by python-pptx."""
        elem = record.element
        hints = self.options.include_mbs_hints
        preset = get_preset_geometry(elem)
        shape_type = _infer_xml_shape_type(elem, is_connector=record.is_connector, preset=preset)
        layout = extract_layout_from_element(elem, self.canvas, group_transform=group_transform)

        fill_cv = resolve_shape_fill_color(elem, slide_theme_map)
        fill_hex = fill_cv.hex if fill_cv is not None else None
        line = extract_stroke_from_shape(elem, slide_theme_map, ignore_no_fill=True)
        arrow_ends: ArrowEnds | None = extract_arrow_ends(elem)
        start_marker: CircleMarker | None
        end_marker: CircleMarker | None
        start_marker, end_marker = extract_endpoint_markers(elem, stroke=line)

        line_endpoints: LineEndpoints | None = None
        arc_path: ArcPath | None = None
        svg_path: str | None = None
        if layout is not None:
            if preset in BLOCK_ARROW_PRESETS:
                block = extract_block_arrow_geometry(
                    elem,
                    layout,
                    group_transform=group_transform,
                )
                if block is not None:
                    line_endpoints = block.line_endpoints
                    arc_path = block.arc_path
                    if arrow_ends is None and block.arrow_ends is not None:
                        arrow_ends = block.arrow_ends
            elif preset in CONNECTOR_LINE_PRESETS or shape_type in ("connector", "line"):
                line_endpoints = extract_line_endpoints(
                    elem,
                    layout,
                    group_transform=group_transform,
                )

            if arc_path is None and (
                preset == "arc"
                or preset in CURVED_BLOCK_ARROWS
                or preset == "curvedConnector3"
                or shape_type == "freeform"
            ):
                arc_path = extract_arc_path(elem, layout, group_transform=group_transform)

            if shape_type == "freeform":
                svg_path = extract_svg_path_from_cust_geom(
                    elem,
                    layout,
                    group_transform=group_transform,
                )

        has_text = bool(record.text)
        has_nav_link = record.hyperlink is not None and record.hyperlink.type != "url"
        will_be_scripture = (
            record.is_scripture
            and not has_nav_link
            and not is_title_placeholder_or_label(shape_type, record.name)
        )

        final_text: str | None = None
        final_font: FontSpec | None = None
        paragraphs = []
        if has_text:
            pres_root = (
                slide_ctx.presentation_root
                if slide_ctx.presentation_root is not None
                else self.archive.presentation_root
            )
            raw_font = extract_font_from_shape_xml(
                elem,
                scale_factor=self.canvas.scale,
                theme_colors=slide_theme_dict,
                layout=layout,
                layout_root=slide_ctx.layout_root,
                master_root=slide_ctx.master_root,
                presentation_root=pres_root,
            )
            paragraphs = extract_styled_paragraphs_from_shape_xml(
                elem,
                scale_factor=self.canvas.scale,
                theme_colors=slide_theme_dict,
                layout_root=slide_ctx.layout_root,
                master_root=slide_ctx.master_root,
                presentation_root=pres_root,
            )
            processed_text, processed_font = postprocess_text_and_font(
                record.text,
                raw_font,
                layout=layout,
                is_scripture=will_be_scripture,
            )
            final_text = processed_text or None
            final_font = _enrich_font(processed_font, enabled=hints)

        group_id = (
            group_id_override
            if group_id_override is not None
            else group_membership.get(record.shape_id)
        )

        element = ShapeElement(
            shape_id=record.shape_id,
            shape_name=record.name,
            shape_type=shape_type,
            preset_geometry=preset,
            static=is_static,
            z_index=0,
            group_id=group_id,
            layout=layout,
            text=final_text,
            font=final_font,
            paragraphs=paragraphs,
            fill=fill_hex,
            fill_color=_enrich_color(fill_cv, role="bg", enabled=hints),
            line=_enrich_stroke(line, enabled=hints),
            arrow_ends=arrow_ends,
            line_endpoints=line_endpoints,
            arc_path=arc_path,
            start_marker=start_marker,
            end_marker=end_marker,
            svg_path=svg_path,
            hyperlink=record.hyperlink,
            animation=animation_spec,
        )
        return sanitize_scripture_block_font(element, is_scripture=record.is_scripture)

    def _build_shape_element(
        self,
        record: _XmlShapeRecord,
        adapted_slide: AdaptedSlide,
        *,
        slide_ctx: SlideXmlContext,
        slide_theme_map: ThemeColorMap,
        slide_theme_dict: Mapping[str, str],
        group_transforms: Mapping[str, GroupTransform],
        group_membership: Mapping[str, str],
        is_static: bool,
        animation_spec: AnimationSpec | None,
        group_id_override: str | None = None,
    ) -> ShapeElement:
        """Build a ShapeElement via AdaptedShape when indexed, or unified pure-XML fallback."""
        adapted_shape = adapted_slide.get_shape(record.shape_id)
        gt = group_transforms.get(record.shape_id)
        if adapted_shape is not None:
            return self._build_shape_from_adapted(
                record,
                adapted_shape,
                slide_ctx=slide_ctx,
                slide_theme_map=slide_theme_map,
                group_transform=gt,
                is_static=is_static,
                animation_spec=animation_spec,
                group_id_override=group_id_override,
            )
        return self._build_shape_from_xml_fallback(
            record,
            slide_ctx=slide_ctx,
            slide_theme_map=slide_theme_map,
            slide_theme_dict=slide_theme_dict,
            group_transform=gt,
            group_membership=group_membership,
            is_static=is_static,
            animation_spec=animation_spec,
            group_id_override=group_id_override,
        )

    def _detect_slide_title(
        self,
        adapted_slide: AdaptedSlide,
        shape_records: Mapping[str, _XmlShapeRecord],
    ) -> str | None:
        """Return plain title text from a slide's TITLE placeholder when present."""
        for shape in adapted_slide.shapes:
            if shape.is_title_placeholder and shape.shape_id in shape_records:
                plain = get_plain_text_from_shape_xml(shape_records[shape.shape_id].element)
                if plain:
                    return " ".join(plain.split())
        return None

    def extract_slide(
        self,
        slide_ctx: SlideXmlContext,
        adapted_slide: AdaptedSlide,
    ) -> tuple[SlideNode, list[Diagnostic]]:
        """Extract one slide (visible or hidden) through the unified extraction pipeline."""
        slide_theme_map = self._resolve_slide_theme(slide_ctx)
        slide_theme_dict = slide_theme_map.to_mso_dict()
        hints = self.options.include_mbs_hints

        # Group transforms & membership across all element kinds (including tables).
        group_transforms = compute_group_transforms(slide_ctx.root)
        group_membership = compute_group_membership(slide_ctx.root)
        table_group_tuples: dict[str, tuple[float, float, float, float]] = {
            sid: (gt.tx, gt.ty, gt.scale_x, gt.scale_y)
            for sid, gt in group_transforms.items()
        }

        def _resolve_layout(elem: XmlElement, sid: str | None) -> BoundingBox | None:
            gt = group_transforms.get(sid) if sid else None
            return extract_layout_from_element(elem, self.canvas, group_transform=gt)

        # Slide-level background & transition metadata (ADDITIVE_MBS_FIELDS).
        background = _enrich_background(
            extract_slide_background(
                slide_ctx,
                theme_map=slide_theme_map,
                asset_lookup=self.archive.get_asset_ref,
            ),
            enabled=hints,
        )
        transition = extract_slide_transition(slide_ctx.root)

        # Collect shapes (p:sp -> p:cxnSp), pictures (p:pic), and tables (a:tbl).
        shape_records, xml_by_shape_id = self._collect_xml_shapes(slide_ctx)

        raw_pictures = parse_pictures_from_slide(
            slide_ctx,
            custom_shows=self.custom_shows,
            archive=self.archive,
            slide_width=self.canvas.source_width_px,
            slide_height=self.canvas.source_height_px,
            shape_z_indices=adapted_slide.z_indices_by_id,
            theme_colors=slide_theme_dict,
            group_transforms=table_group_tuples,
            layout_resolver=_resolve_layout,
        )
        pictures: dict[str, PictureElement] = {
            pid: (
                pic.model_copy(update={"line": _enrich_stroke(pic.line, enabled=hints)})
                if pic.line is not None
                else pic
            )
            for pid, pic in raw_pictures.items()
        }

        raw_tables = parse_tables_from_slide(
            slide_ctx.root,
            slide_width=self.canvas.source_width_px,
            slide_height=self.canvas.source_height_px,
            scale_factor=self.canvas.scale,
            shape_z_indices=adapted_slide.z_indices_by_id,
            theme_colors=slide_theme_dict,
            group_transforms=table_group_tuples,
            layout_resolver=_resolve_layout,
        )
        tables: dict[str, TableElement] = {
            tid: _enrich_table_element(tbl, enabled=hints)
            for tid, tbl in raw_tables.items()
        }

        # Parse slide animation timeline and expand groups cleanly.
        anim_plan = extract_slide_animations(
            slide_ctx,
            slide_width_emu=self.archive.slide_width_emu,
            slide_height_emu=self.archive.slide_height_emu,
        )
        diagnostics: list[Diagnostic] = list(anim_plan.diagnostics)

        animation_sequence: list[AnimatedElement] = []
        sequence_num = 1

        for entry in anim_plan.entries:
            shape_id = entry.shape_id

            if entry.kind == "exit":
                shape_name: str | None = None
                if shape_id in shape_records:
                    shape_name = shape_records[shape_id].name
                elif shape_id in pictures:
                    shape_name = pictures[shape_id].shape_name
                if shape_name is None:
                    continue
                animation_sequence.append(
                    entry.to_exit_event(shape_name=shape_name, sequence=sequence_num)
                )
                sequence_num += 1
                continue

            anim_spec = entry.to_animation_spec(sequence=sequence_num)

            if entry.child_shape_ids:
                for child_id in entry.child_shape_ids:
                    if child_id in shape_records:
                        animation_sequence.append(
                            self._build_shape_element(
                                shape_records[child_id],
                                adapted_slide,
                                slide_ctx=slide_ctx,
                                slide_theme_map=slide_theme_map,
                                slide_theme_dict=slide_theme_dict,
                                group_transforms=group_transforms,
                                group_membership=group_membership,
                                is_static=False,
                                animation_spec=anim_spec,
                                group_id_override=shape_id,
                            )
                        )
                sequence_num += 1
            elif shape_id in shape_records:
                animation_sequence.append(
                    self._build_shape_element(
                        shape_records[shape_id],
                        adapted_slide,
                        slide_ctx=slide_ctx,
                        slide_theme_map=slide_theme_map,
                        slide_theme_dict=slide_theme_dict,
                        group_transforms=group_transforms,
                        group_membership=group_membership,
                        is_static=False,
                        animation_spec=anim_spec,
                    )
                )
                sequence_num += 1
            elif shape_id in pictures:
                animation_sequence.append(
                    pictures[shape_id].model_copy(
                        update={"static": False, "animation": anim_spec}
                    )
                )
                sequence_num += 1
            elif shape_id in tables:
                animation_sequence.append(
                    tables[shape_id].model_copy(
                        update={"static": False, "animation": anim_spec}
                    )
                )
                sequence_num += 1

        # Static content in canonical order: p:sp -> p:cxnSp -> p:pic -> a:tbl.
        static_content: list[StaticElement] = []
        animated_ids = anim_plan.animated_shape_ids

        for shape_id, record in shape_records.items():
            if shape_id not in animated_ids:
                static_content.append(
                    self._build_shape_element(
                        record,
                        adapted_slide,
                        slide_ctx=slide_ctx,
                        slide_theme_map=slide_theme_map,
                        slide_theme_dict=slide_theme_dict,
                        group_transforms=group_transforms,
                        group_membership=group_membership,
                        is_static=True,
                        animation_spec=None,
                    )
                )

        for pic_id, pic in pictures.items():
            if pic_id not in animated_ids:
                static_content.append(pic.model_copy(update={"static": True, "animation": None}))

        for tbl_id, tbl in tables.items():
            if tbl_id not in animated_ids:
                static_content.append(tbl.model_copy(update={"static": True, "animation": None}))

        # Annotate slide-level scripture metadata, stacked overlays, and Pen spans.
        if hints and (animation_sequence or static_content):
            anim_count = len(animation_sequence)
            combined: list[SlideElement] = [*animation_sequence, *static_content]
            annotated = annotate_slide_scripture_elements(
                combined,
                xml_by_shape_id=xml_by_shape_id,
                theme_colors=slide_theme_dict,
            )
            animation_sequence = list(annotated[:anim_count])
            static_content = [
                elem
                for elem in annotated[anim_count:]
                if isinstance(elem, (ShapeElement, PictureElement, TableElement))
            ]

        slide_title = self._detect_slide_title(adapted_slide, shape_records)

        slide_node = SlideNode(
            slide_number=slide_ctx.slide_number,
            title=slide_title,
            hidden=slide_ctx.hidden,
            background=background,
            transition=transition,
            animation_sequence=animation_sequence,
            static_content=static_content,
        )
        return slide_node, diagnostics


class PptxDeckReader:
    """DeckReader implementation extracting PPTX archives into DeckDocument IR and media blobs."""

    def read(self, request: ExtractRequest) -> ExtractResult:
        """Read a PPTX source (Path, str, bytes, or BinaryIO) and return ExtractResult."""
        archive = PptxArchive.from_source(
            request.source,
            file_name=request.file_name,
            load_media_dimensions=True,
        )
        adapter = PptxPresentationAdapter.from_archive(archive)

        canvas = compute_canvas_transform(archive.slide_width_emu, archive.slide_height_emu)
        theme_map = extract_theme_colors_from_archive(archive)
        custom_shows, _ = parse_custom_shows_from_archive(archive)

        extractor = SlideExtractor(
            archive,
            adapter,
            canvas=canvas,
            theme_map=theme_map,
            custom_shows=custom_shows,
            options=request.options,
        )

        visible_slides: list[SlideNode] = []
        linked_slides: dict[str, SlideNode] = {}
        diagnostics: list[Diagnostic] = []

        for slide_ctx in archive.slides:
            slide_num = slide_ctx.slide_number
            try:
                adapted_slide = adapter.get_slide(slide_num)
                slide_node, slide_diags = extractor.extract_slide(slide_ctx, adapted_slide)
                diagnostics.extend(slide_diags)
            except Exception as exc:
                slide_node = SlideNode(
                    slide_number=slide_num,
                    hidden=slide_ctx.hidden,
                    error=str(exc),
                )
                diagnostics.append(
                    Diagnostic(
                        code="SLIDE_EXTRACTION_ERROR",
                        severity="error",
                        slide_number=slide_num,
                        message=str(exc),
                    )
                )

            if slide_ctx.hidden:
                linked_slides[str(slide_num)] = slide_node
            else:
                visible_slides.append(slide_node)

        display_file_path = (
            format_display_file_path(archive.source_path)
            if archive.source_path is not None
            else None
        )
        images_folder = request.options.images_folder or Path(archive.file_name).stem

        document = DeckDocument(
            deck_id=Path(archive.file_name).stem,
            file_path=display_file_path,
            file_name=archive.file_name,
            images_folder=images_folder,
            total_slides=len(visible_slides),
            total_custom_shows=len(custom_shows),
            total_linked_slides=len(linked_slides),
            source_dimensions=canvas.source_dimensions,
            target_canvas=canvas.target_dimensions,
            scale_factor=round(canvas.scale, 6),
            theme_colors=theme_map.to_mso_dict(),
            custom_shows=custom_shows,
            linked_slides=linked_slides,
            slides=visible_slides,
            assets=archive.list_asset_refs(),
            diagnostics=diagnostics,
        )

        media_blobs: list[MediaBlob] = (
            archive.list_media_blobs() if request.options.include_assets else []
        )
        return ExtractResult(document=document, assets=media_blobs)


__all__ = [
    "PptxDeckReader",
    "SlideExtractor",
]
