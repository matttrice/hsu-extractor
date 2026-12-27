"""MBS Extractor JSON serializer producing canonical 960x540 presentation payloads."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from hsu_extractor.domain.document import DeckDocument, SlideBackground, SlideNode
from hsu_extractor.domain.elements import (
    ExitEvent,
    Hyperlink,
    PenSpan,
    PictureElement,
    ScriptureMeta,
    ShapeElement,
    SlideElement,
    TableCell,
    TableData,
    TableElement,
    TextParagraph,
    TextRun,
)
from hsu_extractor.domain.geometry import ArcPath, BoundingBox, KeyframeSpec, LineEndpoints
from hsu_extractor.domain.styles import (
    AnimationSpec,
    ArrowEnds,
    CellBorders,
    CircleMarker,
    ColorValue,
    FontSpec,
    RectStroke,
    SlideTransition,
    StrokeSpec,
)
from hsu_extractor.formats.mbs_theme import ColorRole, enrich_color_value, hex_to_token


def format_display_file_path(file_path: str | Path | None) -> str | None:
    """Format a file path using a home-relative ``~/...`` prefix when under the home directory."""
    if file_path is None:
        return None
    raw = str(file_path)
    if not raw:
        return None
    if raw.startswith("~/"):
        return raw

    path = Path(raw)
    if not path.is_absolute():
        return path.as_posix()

    home = Path.home().resolve()
    try:
        resolved = path.resolve()
        rel = resolved.relative_to(home)
        return f"~/{rel.as_posix()}"
    except ValueError:
        return path.as_posix()


def _resolve_color_and_token(
    hex_str: str | None,
    color_value: ColorValue | None,
    *,
    role: ColorRole,
    include_mbs_extensions: bool,
) -> tuple[str | None, str | None]:
    """Resolve a hex color string and optional semantic MBS token for a color role."""
    resolved_hex = hex_str
    resolved_token: str | None = None

    if color_value is not None:
        enriched = (
            enrich_color_value(color_value, role=role)
            if include_mbs_extensions
            else color_value
        )
        if resolved_hex is None and enriched.hex is not None:
            resolved_hex = enriched.hex
        if include_mbs_extensions and enriched.mbs_token is not None:
            resolved_token = enriched.mbs_token

    if include_mbs_extensions and resolved_token is None and resolved_hex is not None:
        resolved_token = hex_to_token(resolved_hex, role=role)
        if resolved_token is None and role != "accent":
            resolved_token = hex_to_token(resolved_hex, role="accent")

    return resolved_hex, resolved_token


def _serialize_layout(layout: BoundingBox) -> dict[str, Any]:
    data: dict[str, Any] = {
        "x": layout.x,
        "y": layout.y,
        "width": layout.width,
        "height": layout.height,
        "rotation": layout.rotation,
    }
    if layout.padding is not None:
        data["padding"] = layout.padding
    return data


def _serialize_line_endpoints(endpoints: LineEndpoints) -> dict[str, Any]:
    return {
        "from": {"x": endpoints.start.x, "y": endpoints.start.y},
        "to": {"x": endpoints.end.x, "y": endpoints.end.y},
    }


def _serialize_arc_path(arc: ArcPath, *, include_mbs_extensions: bool) -> dict[str, Any]:
    data: dict[str, Any] = {
        "from": {"x": arc.start.x, "y": arc.start.y},
        "to": {"x": arc.end.x, "y": arc.end.y},
        "curve": arc.curve,
    }
    if include_mbs_extensions:
        if arc.shift is not None:
            data["shift"] = arc.shift
        if arc.large_arc:
            data["large_arc"] = True
        if arc.rx is not None:
            data["rx"] = arc.rx
        if arc.ry is not None:
            data["ry"] = arc.ry
    return data


def _serialize_arrow_ends(
    arrow_ends: ArrowEnds,
    *,
    include_mbs_extensions: bool,
) -> dict[str, Any] | None:
    data: dict[str, Any] = {}
    if arrow_ends.head_end is not None and arrow_ends.head_end != "none":
        data["headEnd"] = arrow_ends.head_end
    if arrow_ends.tail_end is not None and arrow_ends.tail_end != "none":
        data["tailEnd"] = arrow_ends.tail_end
    if include_mbs_extensions and arrow_ends.head_size is not None:
        data["head_size"] = arrow_ends.head_size
    return data or None


def _serialize_stroke(
    stroke: StrokeSpec,
    *,
    include_mbs_extensions: bool,
) -> dict[str, Any] | None:
    data: dict[str, Any] = {}
    if stroke.width is not None:
        data["width"] = stroke.width

    color_hex, color_token = _resolve_color_and_token(
        stroke.color,
        stroke.color_value,
        role="stroke",
        include_mbs_extensions=include_mbs_extensions,
    )
    if color_hex is not None:
        data["color"] = color_hex

    theme_color = stroke.theme_color or (
        stroke.color_value.theme_color if stroke.color_value is not None else None
    )
    if theme_color is not None and color_hex is None:
        data["theme_color"] = theme_color

    if stroke.dash is not None:
        data["dash"] = stroke.dash

    if color_hex is None and theme_color is None and stroke.dash is None:
        return None

    if include_mbs_extensions:
        if stroke.linecap is not None:
            data["linecap"] = stroke.linecap
        if stroke.linejoin is not None:
            data["linejoin"] = stroke.linejoin
        if color_token is not None:
            data["color_token"] = color_token

    return data or None


def _serialize_rect_stroke(
    rect_stroke: RectStroke,
    *,
    include_mbs_extensions: bool,
) -> dict[str, Any] | None:
    data: dict[str, Any] = {}
    if rect_stroke.width is not None:
        data["width"] = rect_stroke.width
    color_hex, color_token = _resolve_color_and_token(
        rect_stroke.color,
        rect_stroke.color_value,
        role="stroke",
        include_mbs_extensions=include_mbs_extensions,
    )
    if color_hex is not None:
        data["color"] = color_hex
    if include_mbs_extensions and color_token is not None:
        data["color_token"] = color_token
    if rect_stroke.dash is not None:
        data["dash"] = rect_stroke.dash
    if rect_stroke.linecap is not None:
        data["linecap"] = rect_stroke.linecap
    if rect_stroke.linejoin is not None:
        data["linejoin"] = rect_stroke.linejoin
    for side in ("top", "right", "bottom", "left"):
        side_spec = getattr(rect_stroke, side)
        if side_spec is not None:
            serialized_side = _serialize_stroke(
                side_spec,
                include_mbs_extensions=include_mbs_extensions,
            )
            if serialized_side:
                data[side] = serialized_side
    return data or None


def _serialize_circle_marker(marker: CircleMarker) -> dict[str, Any]:
    data: dict[str, Any] = {"radius": marker.radius}
    if marker.fill is not None:
        data["fill"] = marker.fill
    return data


def _serialize_font(
    font: FontSpec,
    *,
    include_mbs_extensions: bool,
) -> dict[str, Any] | None:
    data: dict[str, Any] = {}
    if font.v_align is not None:
        data["v_align"] = font.v_align
    if font.align is not None:
        data["align"] = font.align
    if font.font_name is not None:
        data["font_name"] = font.font_name
    if font.font_size is not None:
        data["font_size"] = font.font_size
    if font.bold is not None:
        data["bold"] = font.bold
    if font.italic is not None:
        data["italic"] = font.italic
    if font.underline is not None:
        data["underline"] = font.underline

    color_hex, color_token = _resolve_color_and_token(
        font.color,
        font.color_value,
        role="text",
        include_mbs_extensions=include_mbs_extensions,
    )
    if color_hex is not None:
        data["color"] = color_hex
    theme_color = font.theme_color or (
        font.color_value.theme_color if font.color_value is not None else None
    )
    if theme_color is not None and color_hex is None:
        data["theme_color"] = theme_color
    if font.wrap is not None:
        data["wrap"] = font.wrap
    if include_mbs_extensions and font.word_wrap is False:
        data["word_wrap"] = False
    if include_mbs_extensions and color_token is not None:
        data["color_token"] = color_token

    return data or None


def _serialize_hyperlink(
    hyperlink: Hyperlink,
    *,
    include_mbs_extensions: bool,
) -> dict[str, Any] | None:
    if not include_mbs_extensions and hyperlink.type == "url":
        return None
    data: dict[str, Any] = {"type": hyperlink.type}
    if hyperlink.id is not None:
        data["id"] = hyperlink.id
    if hyperlink.name is not None:
        data["name"] = hyperlink.name
    if hyperlink.slide_number is not None:
        data["slide_number"] = hyperlink.slide_number
    if hyperlink.r_id is not None:
        data["r_id"] = hyperlink.r_id
    if hyperlink.action is not None:
        data["action"] = hyperlink.action
    if include_mbs_extensions and hyperlink.url is not None:
        data["url"] = hyperlink.url

    if include_mbs_extensions:
        if hyperlink.drill_to is not None:
            data["drill_to"] = hyperlink.drill_to
        if hyperlink.click_to is not None:
            data["click_to"] = hyperlink.click_to
        if hyperlink.return_here:
            data["return_here"] = True
        if hyperlink.auto_drill:
            data["auto_drill"] = True

    return data


def _serialize_pen_span(pen: PenSpan) -> dict[str, Any]:
    data: dict[str, Any] = {}
    if pen.text is not None:
        data["text"] = pen.text
    if pen.start_offset is not None:
        data["start_offset"] = pen.start_offset
    if pen.end_offset is not None:
        data["end_offset"] = pen.end_offset
    if pen.step is not None:
        data["step"] = pen.step
    if pen.exit_step is not None:
        data["exit_step"] = pen.exit_step
    data["highlight"] = pen.highlight
    if pen.underline is not False:
        data["underline"] = pen.underline
    if pen.bold:
        data["bold"] = True
    if pen.italic:
        data["italic"] = True
    if pen.color is not None:
        data["color"] = pen.color
    return data


def _serialize_scripture_meta(scripture: ScriptureMeta) -> dict[str, Any] | None:
    data: dict[str, Any] = {}
    if scripture.title is not None:
        data["title"] = scripture.title
    if scripture.version is not None:
        data["version"] = scripture.version
    if scripture.scale is not None:
        data["scale"] = scripture.scale
    if scripture.inline:
        data["inline"] = True
    if scripture.overlay_hint is not None:
        hint: dict[str, Any] = {"role": scripture.overlay_hint.role}
        if scripture.overlay_hint.paired_shape_id is not None:
            hint["paired_shape_id"] = scripture.overlay_hint.paired_shape_id
        if scripture.overlay_hint.paired_shape_name is not None:
            hint["paired_shape_name"] = scripture.overlay_hint.paired_shape_name
        if scripture.overlay_hint.added_tags:
            hint["added_tags"] = list(scripture.overlay_hint.added_tags)
        data["overlay_hint"] = hint
    if scripture.pens:
        data["pens"] = [_serialize_pen_span(pen) for pen in scripture.pens]
    return data or None


def _serialize_keyframe(kf: KeyframeSpec) -> dict[str, Any]:
    data: dict[str, Any] = {"step": kf.step}
    for field_name in (
        "x",
        "y",
        "width",
        "height",
        "rotation",
        "opacity",
        "color",
        "duration",
        "easing",
    ):
        value = getattr(kf, field_name)
        if value is not None:
            data[field_name] = value
    return data


def _attach_animation_fields(
    entry: dict[str, Any],
    anim: AnimationSpec | None,
    *,
    is_static: bool,
    include_mbs_extensions: bool,
) -> None:
    """Attach baseline timing, motion_path, and additive MBS animation fields to an entry."""
    if anim is None:
        return

    if not is_static and "timing" not in entry:
        entry["timing"] = anim.timing
        if anim.delay > 0:
            entry["delay"] = anim.delay

    if anim.motion_path is not None:
        mp_data: dict[str, Any] = {
            "dx": anim.motion_path.dx,
            "dy": anim.motion_path.dy,
            "duration": anim.motion_path.duration,
        }
        if include_mbs_extensions:
            if anim.motion_path.easing is not None:
                mp_data["easing"] = anim.motion_path.easing
            if anim.motion_path.path_edit_mode is not None:
                mp_data["path_edit_mode"] = anim.motion_path.path_edit_mode
        entry["motion_path"] = mp_data

    if not include_mbs_extensions:
        return

    if anim.entrance_effect is not None:
        entry["entrance_effect"] = anim.entrance_effect
    if anim.entrance_preset_id is not None:
        entry["entrance_preset_id"] = anim.entrance_preset_id
    if anim.entrance_preset_subtype is not None:
        entry["entrance_preset_subtype"] = anim.entrance_preset_subtype
    if anim.duration is not None:
        entry["entrance_duration"] = anim.duration
    if anim.easing is not None:
        entry["entrance_easing"] = anim.easing
    if anim.exit_step is not None:
        entry["exit_step"] = anim.exit_step
    if anim.exit_effect is not None:
        entry["exit_effect"] = anim.exit_effect
    if anim.keyframes:
        entry["keyframes"] = [_serialize_keyframe(kf) for kf in anim.keyframes]
    if anim.transition is not None:
        tr_data: dict[str, Any] = {}
        if anim.transition.duration is not None:
            tr_data["duration"] = anim.transition.duration
        if anim.transition.easing is not None:
            tr_data["easing"] = anim.transition.easing
        if tr_data:
            entry["transition"] = tr_data


def _serialize_cell_borders(
    borders: CellBorders,
    *,
    include_mbs_extensions: bool,
) -> dict[str, Any] | None:
    data: dict[str, Any] = {}
    for side in ("left", "right", "top", "bottom"):
        side_spec = getattr(borders, side)
        if side_spec is not None:
            serialized = _serialize_stroke(
                side_spec,
                include_mbs_extensions=include_mbs_extensions,
            )
            if serialized:
                data[side] = serialized
    return data or None


def _serialize_table_cell(
    cell: TableCell,
    *,
    include_mbs_extensions: bool,
) -> dict[str, Any]:
    data: dict[str, Any] = {}
    has_text = bool(cell.text)
    if has_text and cell.text is not None:
        data["text"] = cell.text
        if cell.font is not None:
            serialized_font = _serialize_font(
                cell.font,
                include_mbs_extensions=include_mbs_extensions,
            )
            if serialized_font:
                data["font"] = serialized_font

    fill_hex, fill_token = _resolve_color_and_token(
        cell.fill,
        cell.fill_color,
        role="bg",
        include_mbs_extensions=include_mbs_extensions,
    )
    if fill_hex is not None:
        data["fill"] = fill_hex
    if include_mbs_extensions and fill_token is not None:
        data["fill_token"] = fill_token

    if cell.borders is not None:
        serialized_borders = _serialize_cell_borders(
            cell.borders,
            include_mbs_extensions=include_mbs_extensions,
        )
        if serialized_borders:
            data["borders"] = serialized_borders

    if cell.col_span is not None and cell.col_span > 1:
        data["col_span"] = cell.col_span
    if cell.row_span is not None and cell.row_span > 1:
        data["row_span"] = cell.row_span
    if cell.h_merge:
        data["h_merge"] = True
    if cell.v_merge:
        data["v_merge"] = True
    return data


def _serialize_table_data(
    table: TableData,
    *,
    include_mbs_extensions: bool,
) -> dict[str, Any]:
    return {
        "rows": table.rows,
        "cols": table.cols,
        "col_widths": list(table.col_widths),
        "row_heights": list(table.row_heights),
        "cells": [
            [
                _serialize_table_cell(cell, include_mbs_extensions=include_mbs_extensions)
                for cell in row
            ]
            for row in table.cells
        ],
    }


def _serialize_text_run(run: TextRun) -> dict[str, Any]:
    data: dict[str, Any] = {"text": run.text}
    if run.font_size is not None:
        data["font_size"] = run.font_size
    if run.font_name is not None:
        data["font_name"] = run.font_name
    if run.bold is not None:
        data["bold"] = run.bold
    if run.italic is not None:
        data["italic"] = run.italic
    if run.underline is not None:
        data["underline"] = run.underline
    if run.superscript is not None:
        data["superscript"] = run.superscript
    if run.subscript is not None:
        data["subscript"] = run.subscript
    if run.color is not None:
        data["color"] = run.color
    return data


def _serialize_text_paragraph(para: TextParagraph) -> dict[str, Any]:
    data: dict[str, Any] = {}
    if para.align is not None:
        data["align"] = para.align
    data["runs"] = [_serialize_text_run(run) for run in para.runs]
    return data


def _serialize_exit_event(event: ExitEvent) -> dict[str, Any]:
    data: dict[str, Any] = {
        "sequence": event.sequence,
        "kind": "exit",
    }
    if event.shape_id is not None:
        data["shape_id"] = event.shape_id
    data["shape_name"] = event.shape_name
    data["timing"] = event.timing
    data["exit_effect"] = event.exit_effect
    if event.delay > 0:
        data["delay"] = event.delay
    if event.exit_preset_id is not None:
        data["exit_preset_id"] = event.exit_preset_id
    if event.exit_preset_subtype is not None:
        data["exit_preset_subtype"] = event.exit_preset_subtype
    return data


def _serialize_shape_element(
    elem: ShapeElement,
    *,
    is_static: bool,
    include_mbs_extensions: bool,
) -> dict[str, Any]:
    entry: dict[str, Any] = {}
    if not is_static and elem.animation is not None and elem.animation.sequence is not None:
        entry["sequence"] = elem.animation.sequence

    if include_mbs_extensions and elem.shape_id is not None:
        entry["shape_id"] = elem.shape_id
    entry["shape_name"] = elem.shape_name

    if is_static:
        entry["static"] = True

    has_text = bool(elem.text)
    if has_text and elem.text is not None:
        entry["text"] = elem.text

    if not is_static and elem.animation is not None:
        entry["timing"] = elem.animation.timing
        if elem.animation.delay > 0:
            entry["delay"] = elem.animation.delay

    if elem.z_index is not None:
        entry["z_index"] = elem.z_index
    if elem.shape_type is not None:
        entry["shape_type"] = elem.shape_type
    if include_mbs_extensions and elem.preset_geometry is not None:
        entry["preset_geometry"] = elem.preset_geometry
    if elem.group_id is not None:
        entry["group_id"] = elem.group_id

    if elem.layout is not None:
        entry["layout"] = _serialize_layout(elem.layout)

    fill_hex, fill_token = _resolve_color_and_token(
        elem.fill,
        elem.fill_color,
        role="bg",
        include_mbs_extensions=include_mbs_extensions,
    )
    if fill_hex is not None:
        entry["fill"] = fill_hex
    if include_mbs_extensions and fill_token is not None:
        entry["fill_token"] = fill_token

    if elem.line is not None:
        serialized_line = _serialize_stroke(
            elem.line,
            include_mbs_extensions=include_mbs_extensions,
        )
        if serialized_line:
            entry["line"] = serialized_line

    if include_mbs_extensions and elem.rect_stroke is not None:
        serialized_rect_stroke = _serialize_rect_stroke(
            elem.rect_stroke,
            include_mbs_extensions=include_mbs_extensions,
        )
        if serialized_rect_stroke:
            entry["rect_stroke"] = serialized_rect_stroke

    if include_mbs_extensions and elem.corner_radius is not None:
        entry["corner_radius"] = elem.corner_radius

    if has_text and elem.font is not None:
        serialized_font = _serialize_font(
            elem.font,
            include_mbs_extensions=include_mbs_extensions,
        )
        if serialized_font:
            entry["font"] = serialized_font

    if include_mbs_extensions and has_text and elem.paragraphs:
        entry["paragraphs"] = [_serialize_text_paragraph(p) for p in elem.paragraphs]

    if elem.line_endpoints is not None:
        entry["line_endpoints"] = _serialize_line_endpoints(elem.line_endpoints)

    if elem.arrow_ends is not None:
        serialized_arrow_ends = _serialize_arrow_ends(
            elem.arrow_ends,
            include_mbs_extensions=include_mbs_extensions,
        )
        if serialized_arrow_ends:
            entry["arrow_ends"] = serialized_arrow_ends

    if elem.arc_path is not None:
        entry["arc_path"] = _serialize_arc_path(
            elem.arc_path,
            include_mbs_extensions=include_mbs_extensions,
        )

    if include_mbs_extensions:
        if elem.start_marker is not None:
            entry["start_marker"] = _serialize_circle_marker(elem.start_marker)
        if elem.end_marker is not None:
            entry["end_marker"] = _serialize_circle_marker(elem.end_marker)
        if elem.svg_path is not None:
            entry["svg_path"] = elem.svg_path
        if elem.polygon_points is not None:
            entry["polygon_points"] = [{"x": pt.x, "y": pt.y} for pt in elem.polygon_points]

    if elem.hyperlink is not None:
        serialized_hlink = _serialize_hyperlink(
            elem.hyperlink,
            include_mbs_extensions=include_mbs_extensions,
        )
        if serialized_hlink is not None:
            entry["hyperlink"] = serialized_hlink

    if elem.is_scripture:
        entry["is_scripture"] = True

    if include_mbs_extensions and elem.scripture is not None:
        serialized_scripture = _serialize_scripture_meta(elem.scripture)
        if serialized_scripture:
            entry["scripture"] = serialized_scripture

    _attach_animation_fields(
        entry,
        elem.animation,
        is_static=is_static,
        include_mbs_extensions=include_mbs_extensions,
    )
    return entry


def _serialize_picture_element(
    elem: PictureElement,
    *,
    is_static: bool,
    include_mbs_extensions: bool,
) -> dict[str, Any]:
    entry: dict[str, Any] = {}
    if not is_static and elem.animation is not None and elem.animation.sequence is not None:
        entry["sequence"] = elem.animation.sequence

    if include_mbs_extensions and elem.shape_id is not None:
        entry["shape_id"] = elem.shape_id
    entry["shape_name"] = elem.shape_name
    entry["shape_type"] = "picture"
    entry["image"] = elem.image

    if is_static:
        entry["static"] = True
    elif elem.animation is not None:
        entry["timing"] = elem.animation.timing
        if elem.animation.delay > 0:
            entry["delay"] = elem.animation.delay

    if elem.description:
        entry["description"] = elem.description
    if include_mbs_extensions and elem.fit is not None:
        entry["fit"] = elem.fit
    if elem.z_index is not None:
        entry["z_index"] = elem.z_index
    if elem.group_id is not None:
        entry["group_id"] = elem.group_id
    if elem.layout is not None:
        entry["layout"] = _serialize_layout(elem.layout)
    if elem.line is not None:
        serialized_line = _serialize_stroke(
            elem.line,
            include_mbs_extensions=include_mbs_extensions,
        )
        if serialized_line:
            entry["line"] = serialized_line
    if elem.hyperlink is not None:
        serialized_hlink = _serialize_hyperlink(
            elem.hyperlink,
            include_mbs_extensions=include_mbs_extensions,
        )
        if serialized_hlink is not None:
            entry["hyperlink"] = serialized_hlink

    _attach_animation_fields(
        entry,
        elem.animation,
        is_static=is_static,
        include_mbs_extensions=include_mbs_extensions,
    )
    return entry


def _serialize_table_element(
    elem: TableElement,
    *,
    is_static: bool,
    include_mbs_extensions: bool,
) -> dict[str, Any]:
    entry: dict[str, Any] = {}
    if not is_static and elem.animation is not None and elem.animation.sequence is not None:
        entry["sequence"] = elem.animation.sequence

    if include_mbs_extensions and elem.shape_id is not None:
        entry["shape_id"] = elem.shape_id
    entry["shape_name"] = elem.shape_name
    entry["shape_type"] = "table"

    if is_static:
        entry["static"] = True
    elif elem.animation is not None:
        entry["timing"] = elem.animation.timing
        if elem.animation.delay > 0:
            entry["delay"] = elem.animation.delay

    if elem.z_index is not None:
        entry["z_index"] = elem.z_index
    if elem.group_id is not None:
        entry["group_id"] = elem.group_id
    if elem.layout is not None:
        entry["layout"] = _serialize_layout(elem.layout)

    entry["table"] = _serialize_table_data(
        elem.table,
        include_mbs_extensions=include_mbs_extensions,
    )

    _attach_animation_fields(
        entry,
        elem.animation,
        is_static=is_static,
        include_mbs_extensions=include_mbs_extensions,
    )
    return entry


def _serialize_element(
    elem: SlideElement,
    *,
    is_static: bool,
    include_mbs_extensions: bool,
) -> dict[str, Any]:
    if isinstance(elem, ExitEvent):
        return _serialize_exit_event(elem)
    if isinstance(elem, PictureElement):
        return _serialize_picture_element(
            elem,
            is_static=is_static,
            include_mbs_extensions=include_mbs_extensions,
        )
    if isinstance(elem, TableElement):
        return _serialize_table_element(
            elem,
            is_static=is_static,
            include_mbs_extensions=include_mbs_extensions,
        )
    return _serialize_shape_element(
        elem,
        is_static=is_static,
        include_mbs_extensions=include_mbs_extensions,
    )


def _serialize_slide_transition(transition: SlideTransition) -> dict[str, Any]:
    data: dict[str, Any] = {"effect": transition.effect}
    if transition.raw_type is not None:
        data["raw_type"] = transition.raw_type
    if transition.direction is not None:
        data["direction"] = transition.direction
    if transition.duration_ms is not None:
        data["duration_ms"] = transition.duration_ms
    if transition.advance_on_click is not None:
        data["advance_on_click"] = transition.advance_on_click
    return data


def _serialize_slide_background(
    background: SlideBackground,
    *,
    include_mbs_extensions: bool,
) -> dict[str, Any] | None:
    data: dict[str, Any] = {}
    fill_hex, fill_token = _resolve_color_and_token(
        background.fill,
        background.fill_color,
        role="bg",
        include_mbs_extensions=include_mbs_extensions,
    )
    if fill_hex is not None:
        data["fill"] = fill_hex
    if include_mbs_extensions and fill_token is not None:
        data["fill_token"] = fill_token

    image_name = background.image or (
        background.image_ref.filename if background.image_ref is not None else None
    )
    if image_name is not None:
        data["image"] = image_name
    if background.alt is not None:
        data["alt"] = background.alt
    if image_name is not None or background.fit != "cover":
        data["fit"] = background.fit
    if background.transition is not None:
        data["transition"] = _serialize_slide_transition(background.transition)
    if background.elements:
        data["elements"] = [
            _serialize_element(
                elem,
                is_static=isinstance(elem, (ShapeElement, PictureElement, TableElement))
                and elem.static,
                include_mbs_extensions=include_mbs_extensions,
            )
            for elem in background.elements
        ]
    return data or None


def _serialize_slide(
    slide: SlideNode,
    *,
    include_mbs_extensions: bool,
) -> dict[str, Any]:
    if slide.error is not None and not slide.animation_sequence and not slide.static_content:
        return {
            "slide_number": slide.slide_number,
            "error": slide.error,
        }

    data: dict[str, Any] = {"slide_number": slide.slide_number}

    if include_mbs_extensions:
        if slide.title is not None:
            data["title"] = slide.title
        if slide.background is not None:
            serialized_bg = _serialize_slide_background(
                slide.background,
                include_mbs_extensions=include_mbs_extensions,
            )
            if serialized_bg:
                data["background"] = serialized_bg
        if slide.transition is not None:
            data["transition"] = _serialize_slide_transition(slide.transition)

    data["animation_sequence"] = [
        _serialize_element(
            elem,
            is_static=False,
            include_mbs_extensions=include_mbs_extensions,
        )
        for elem in slide.animation_sequence
    ]

    if slide.static_content:
        data["static_content"] = [
            _serialize_element(
                elem,
                is_static=True,
                include_mbs_extensions=include_mbs_extensions,
            )
            for elem in slide.static_content
        ]

    if slide.error is not None:
        data["error"] = slide.error

    return data


def _assert_json_safe(value: Any, path: str = "$") -> None:
    """Verify no raw bytes or non-JSON primitive types are present in serialized output."""
    if value is None or isinstance(value, (str, int, float, bool)):
        return
    if isinstance(value, dict):
        for key, item in value.items():
            if not isinstance(key, str):
                raise TypeError(f"Non-string JSON object key at {path}: {type(key).__name__}")
            _assert_json_safe(item, f"{path}.{key}")
        return
    if isinstance(value, list):
        for idx, item in enumerate(value):
            _assert_json_safe(item, f"{path}[{idx}]")
        return
    raise TypeError(f"Non-JSON-serializable value at {path}: {type(value).__name__}")


def _numeric_key_sort(item: tuple[str, Any]) -> tuple[int, int | str]:
    key = item[0]
    if key.isdigit():
        return (0, int(key))
    return (1, key)


def serialize_mbs_json(
    doc: DeckDocument,
    *,
    include_mbs_extensions: bool = True,
) -> dict[str, Any]:
    """Serialize a ``DeckDocument`` IR into an MBS Extractor JSON dictionary.

    Produces canonical 960x540 coordinates, preserves home-relative ``~/...`` paths for
    file-backed decks, omits empty ``static_content`` and textless ``font`` keys, and
    includes optional additive MBS fields when ``include_mbs_extensions`` is enabled.
    """
    payload: dict[str, Any] = {}

    display_path = format_display_file_path(doc.file_path)
    if display_path is not None:
        payload["file_path"] = display_path

    payload["file_name"] = doc.file_name
    payload["images_folder"] = doc.images_folder
    payload["total_slides"] = doc.total_slides
    payload["total_custom_shows"] = doc.total_custom_shows or len(doc.custom_shows)
    payload["total_linked_slides"] = doc.total_linked_slides or len(doc.linked_slides)
    payload["source_dimensions"] = {
        "width": doc.source_dimensions.width,
        "height": doc.source_dimensions.height,
    }
    payload["target_canvas"] = {
        "width": doc.target_canvas.width,
        "height": doc.target_canvas.height,
    }
    payload["scale_factor"] = round(doc.scale_factor, 3)

    if doc.theme_colors or include_mbs_extensions:
        payload["theme_colors"] = dict(doc.theme_colors)

    payload["custom_shows"] = {
        str(key): {
            "name": show.name,
            "id": show.id,
            "slide_numbers": list(show.slide_numbers),
        }
        for key, show in sorted(doc.custom_shows.items(), key=_numeric_key_sort)
    }

    payload["linked_slides"] = {
        str(key): _serialize_slide(
            slide,
            include_mbs_extensions=include_mbs_extensions,
        )
        for key, slide in sorted(doc.linked_slides.items(), key=_numeric_key_sort)
    }

    payload["slides"] = [
        _serialize_slide(
            slide,
            include_mbs_extensions=include_mbs_extensions,
        )
        for slide in doc.slides
    ]

    _assert_json_safe(payload)
    return payload


def write_mbs_json(
    doc: DeckDocument,
    output_path: Path,
    *,
    include_mbs_extensions: bool = True,
    indent: int = 2,
) -> Path:
    """Serialize a ``DeckDocument`` to MBS Extractor JSON and write it to ``output_path``."""
    payload = serialize_mbs_json(doc, include_mbs_extensions=include_mbs_extensions)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    text = json.dumps(payload, indent=indent, ensure_ascii=False) + "\n"
    output_path.write_text(text, encoding="utf-8")
    return output_path


__all__ = [
    "format_display_file_path",
    "serialize_mbs_json",
    "write_mbs_json",
]
