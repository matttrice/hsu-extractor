"""Quarantined python-pptx presentation and shape adapter with unified font scaling."""

from __future__ import annotations

import io
from collections.abc import Iterator
from dataclasses import dataclass
from pathlib import Path
from typing import Any, cast

from pptx import Presentation
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER

from hsu_extractor.domain.elements import TextParagraph
from hsu_extractor.domain.geometry import ArcPath, BoundingBox, LineEndpoints, Number
from hsu_extractor.domain.styles import (
    ArrowEnds,
    CircleMarker,
    ColorValue,
    FontSpec,
    StrokeSpec,
)
from hsu_extractor.pptx.archive import PptxArchive
from hsu_extractor.pptx.geometry import (
    CanvasTransform,
    GroupTransform,
    compute_canvas_transform,
    emu_to_px,
    normalize_degrees,
)
from hsu_extractor.pptx.namespaces import XmlElement, elem_find_child, find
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
from hsu_extractor.pptx.text import (
    _SCHEME_COLOR_TO_MSO_KEY,
    extract_font_from_shape_xml,
    extract_styled_paragraphs_from_shape_xml,
)
from hsu_extractor.pptx.theme import ThemeColorMap, resolve_shape_fill_color

# MBS default fonts (rendered via bundled Arimo); omitted unless an explicit display font.
DEFAULT_SLIDE_FONT_NAMES: frozenset[str] = frozenset(
    {
        "arial",
        "arial bold",
        "helvetica",
        "helvetica neue",
        "+mj-lt",
        "+mn-lt",
        "+mj-ea",
        "+mn-ea",
        "+mj-cs",
        "+mn-cs",
    }
)

_DASH_STYLE_MAP: dict[Any, str | None] = {
    MSO_LINE_DASH_STYLE.SOLID: None,
    MSO_LINE_DASH_STYLE.DASH: "dash",
    MSO_LINE_DASH_STYLE.DASH_DOT: "dashDot",
    MSO_LINE_DASH_STYLE.DASH_DOT_DOT: "dashDotDot",
    MSO_LINE_DASH_STYLE.LONG_DASH: "lgDash",
    MSO_LINE_DASH_STYLE.LONG_DASH_DOT: "lgDashDot",
    MSO_LINE_DASH_STYLE.ROUND_DOT: "dot",
    MSO_LINE_DASH_STYLE.SQUARE_DOT: "sysDash",
}


def normalize_font_name(raw_name: str | None) -> str | None:
    """Return an explicit non-default font name, omitting MBS default slide and theme fonts."""
    if not raw_name:
        return None
    stripped = raw_name.strip()
    if not stripped:
        return None
    lowered = stripped.lower()
    if lowered in DEFAULT_SLIDE_FONT_NAMES or lowered.startswith(("+mj-", "+mn-")):
        return None
    return stripped


def _format_rgb_hex(rgb_color: Any) -> str | None:
    """Format a python-pptx RGBColor into uppercase '#RRGGBB'."""
    if rgb_color is None:
        return None
    try:
        return f"#{rgb_color}".upper()
    except Exception:
        return None


def _resolve_color_format(
    color_format: Any,
    theme_map: ThemeColorMap | None,
) -> ColorValue | None:
    """Read RGB or theme color from a python-pptx ColorFormat object."""
    try:
        if color_format.type is None:
            return None
    except Exception:
        return None

    try:
        rgb = color_format.rgb
        if rgb is not None:
            hex_val = _format_rgb_hex(rgb)
            if hex_val:
                return ColorValue(hex=hex_val)
    except Exception:
        pass

    try:
        theme_enum = color_format.theme_color
        if theme_enum is not None:
            theme_str = str(theme_enum)
            if theme_map is not None:
                resolved = theme_map.resolve_or_default(theme_str, default="#000000")
                return ColorValue(hex=resolved, theme_color=theme_str)
            return ColorValue(theme_color=theme_str)
    except Exception:
        pass

    return None


def _get_shape_type_name(shape: Any) -> str:
    """Return a normalized shape type string matching MBS/extractor conventions."""
    try:
        shape_type = shape.shape_type
        if shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
            try:
                auto_type = shape.auto_shape_type
                auto_str = str(auto_type).replace("MSO_AUTO_SHAPE_TYPE.", "").lower()
                if "arrow" in auto_str:
                    return "arrow"
                return auto_str
            except Exception:
                return "auto_shape"
        if shape_type == MSO_SHAPE_TYPE.LINE:
            return "connector"
        if shape_type == MSO_SHAPE_TYPE.TEXT_BOX:
            return "text_box"
        if shape_type == MSO_SHAPE_TYPE.PICTURE:
            return "picture"
        if shape_type == MSO_SHAPE_TYPE.GROUP:
            return "group"
        if shape_type == MSO_SHAPE_TYPE.FREEFORM:
            return "freeform"
        if shape_type == MSO_SHAPE_TYPE.TABLE:
            return "table"
        return str(shape_type).replace("MSO_SHAPE_TYPE.", "").lower()
    except Exception:
        return "unknown"


@dataclass(frozen=True)
class ShapeVisualProperties:
    """Aggregated geometry, stroke, fill, typography, and path properties for a slide shape."""

    shape_id: str
    shape_name: str
    shape_type: str
    preset_geometry: str | None
    z_index: int
    group_id: str | None = None
    layout: BoundingBox | None = None
    fill: str | None = None
    fill_color: ColorValue | None = None
    line: StrokeSpec | None = None
    font: FontSpec | None = None
    paragraphs: tuple[TextParagraph, ...] = ()
    arrow_ends: ArrowEnds | None = None
    line_endpoints: LineEndpoints | None = None
    arc_path: ArcPath | None = None
    start_marker: CircleMarker | None = None
    end_marker: CircleMarker | None = None
    svg_path: str | None = None


class AdaptedShape:
    """Typed wrapper around a single python-pptx shape with z-index and group membership."""

    def __init__(
        self,
        raw_shape: Any,
        *,
        z_index: int,
        group_id: str | None = None,
    ) -> None:
        self._shape = raw_shape
        self.z_index = z_index
        self.group_id = group_id
        self.shape_id = str(raw_shape.shape_id)
        self.shape_name = str(raw_shape.name or "")
        self.shape_type = _get_shape_type_name(raw_shape)
        self.element: XmlElement = cast(XmlElement, raw_shape.element)
        self.preset_geometry = get_preset_geometry(self.element)

    @property
    def raw_left_emu(self) -> int:
        """Raw local X offset in EMU reported by python-pptx."""
        return int(self._shape.left or 0)

    @property
    def raw_top_emu(self) -> int:
        """Raw local Y offset in EMU reported by python-pptx."""
        return int(self._shape.top or 0)

    @property
    def raw_width_emu(self) -> int:
        """Raw local width in EMU reported by python-pptx."""
        return int(self._shape.width or 0)

    @property
    def raw_height_emu(self) -> int:
        """Raw local height in EMU reported by python-pptx."""
        return int(self._shape.height or 0)

    @property
    def rotation(self) -> Number:
        """Normalized shape rotation in degrees."""
        try:
            rot = self._shape.rotation
            return normalize_degrees(float(rot)) if rot else 0
        except Exception:
            return 0

    @property
    def has_text_frame(self) -> bool:
        """Return True if this shape contains a text frame."""
        try:
            return bool(self._shape.has_text_frame)
        except Exception:
            return False

    @property
    def is_placeholder(self) -> bool:
        """Return True if this shape is a PowerPoint slide placeholder."""
        try:
            return bool(self._shape.is_placeholder)
        except Exception:
            return False

    @property
    def is_title_placeholder(self) -> bool:
        """Return True if this shape is a TITLE placeholder."""
        if not self.is_placeholder:
            return False
        try:
            return bool(self._shape.placeholder_format.type == PP_PLACEHOLDER.TITLE)
        except Exception:
            return False

    def extract_layout(
        self,
        canvas: CanvasTransform,
        *,
        group_transform: GroupTransform | None = None,
    ) -> BoundingBox | None:
        """Extract scaled 960x540 BoundingBox with group affine transform applied."""
        try:
            x_emu = float(self.raw_left_emu)
            y_emu = float(self.raw_top_emu)
            w_emu = float(self.raw_width_emu)
            h_emu = float(self.raw_height_emu)
            rot: int | float = self.rotation

            if group_transform is not None:
                x_emu, y_emu, w_emu, h_emu, rot = group_transform.apply_emu_box(
                    x_emu,
                    y_emu,
                    w_emu,
                    h_emu,
                    rotation_deg=float(rot),
                )

            return canvas.map_emu_box(x_emu, y_emu, w_emu, h_emu, rotation=rot)
        except Exception:
            return None

    def extract_fill(
        self,
        theme_map: ThemeColorMap | None = None,
    ) -> ColorValue | None:
        """Extract solid fill ColorValue (RGB, resolved theme color, or p:style/a:fillRef)."""
        try:
            if hasattr(self._shape, "fill"):
                fill = self._shape.fill
                if fill.type is not None:
                    resolved = _resolve_color_format(fill.fore_color, theme_map)
                    if resolved is not None:
                        return resolved
        except Exception:
            pass
        return resolve_shape_fill_color(self.element, theme_map)

    def extract_line(
        self,
        theme_map: ThemeColorMap | None = None,
        *,
        respect_no_fill: bool = True,
    ) -> StrokeSpec | None:
        """Extract StrokeSpec from python-pptx line properties plus OOXML cap/join metadata."""
        xml_stroke = extract_stroke_from_shape(
            self.element,
            theme_map,
            ignore_no_fill=respect_no_fill,
        )
        if respect_no_fill:
            ln = find(self.element, "p:spPr/a:ln")
            if ln is not None and elem_find_child(ln, "a:noFill") is not None:
                return None

        try:
            if not hasattr(self._shape, "line"):
                return xml_stroke
            line = self._shape.line

            width_px: int | None = None
            if line.width:
                width_px = emu_to_px(int(line.width))

            color_val = _resolve_color_format(line.color, theme_map)
            color_hex = color_val.hex if color_val is not None else None
            theme_color = color_val.theme_color if color_val is not None else None

            dash: str | None = None
            try:
                if line.dash_style is not None:
                    dash = _DASH_STYLE_MAP.get(line.dash_style)
            except Exception:
                dash = xml_stroke.dash if xml_stroke is not None else None

            linecap = xml_stroke.linecap if xml_stroke is not None else None
            linejoin = xml_stroke.linejoin if xml_stroke is not None else None

            if color_hex is None and theme_color is None and dash is None:
                return None

            return StrokeSpec(
                width=width_px,
                color=color_hex,
                color_value=color_val,
                theme_color=theme_color,
                dash=dash,
                linecap=linecap,
                linejoin=linejoin,
            )
        except Exception:
            return xml_stroke

    def extract_font(
        self,
        canvas: CanvasTransform,
        theme_map: ThemeColorMap | None = None,
        *,
        layout_root: XmlElement | None = None,
        master_root: XmlElement | None = None,
        presentation_root: XmlElement | None = None,
    ) -> FontSpec | None:
        """Extract block-level FontSpec with unified 96/72 scaling and ECMA-376 inheritance."""
        if not self.has_text_frame:
            return None

        theme_dict = theme_map.to_mso_dict() if theme_map is not None else None
        font = extract_font_from_shape_xml(
            self.element,
            scale_factor=canvas.scale,
            theme_colors=theme_dict,
            layout_root=layout_root,
            master_root=master_root,
            presentation_root=presentation_root,
            infer_wrap_from_text=False,
        )
        if font is None:
            return None

        # Normalize unresolved scheme color keys to MSO theme labels when no theme_map is given.
        if theme_map is None and font.theme_color is not None:
            mso_key = _SCHEME_COLOR_TO_MSO_KEY.get(font.theme_color.lower())
            if mso_key is not None:
                updated_cv = (
                    font.color_value.model_copy(update={"theme_color": mso_key})
                    if font.color_value is not None
                    else ColorValue(theme_color=mso_key)
                )
                font = font.model_copy(
                    update={"theme_color": mso_key, "color_value": updated_cv}
                )
        return font

    def extract_paragraphs(
        self,
        canvas: CanvasTransform,
        theme_map: ThemeColorMap | None = None,
        *,
        layout_root: XmlElement | None = None,
        master_root: XmlElement | None = None,
        presentation_root: XmlElement | None = None,
    ) -> tuple[TextParagraph, ...]:
        """Extract mixed-format paragraphs and runs using ECMA-376 style inheritance."""
        if not self.has_text_frame:
            return ()
        theme_dict = theme_map.to_mso_dict() if theme_map is not None else None
        return tuple(
            extract_styled_paragraphs_from_shape_xml(
                self.element,
                scale_factor=canvas.scale,
                theme_colors=theme_dict,
                layout_root=layout_root,
                master_root=master_root,
                presentation_root=presentation_root,
            )
        )

    def extract_visual_properties(
        self,
        canvas: CanvasTransform,
        *,
        theme_map: ThemeColorMap | None = None,
        group_transform: GroupTransform | None = None,
        respect_no_fill: bool = True,
        layout_root: XmlElement | None = None,
        master_root: XmlElement | None = None,
        presentation_root: XmlElement | None = None,
    ) -> ShapeVisualProperties:
        """Extract all typed visual, geometry, line, arc, and font properties for this shape."""
        layout = self.extract_layout(canvas, group_transform=group_transform)
        fill_color = self.extract_fill(theme_map)
        fill_hex = fill_color.hex if fill_color is not None else None
        line = self.extract_line(theme_map, respect_no_fill=respect_no_fill)
        font = self.extract_font(
            canvas,
            theme_map,
            layout_root=layout_root,
            master_root=master_root,
            presentation_root=presentation_root,
        )
        paragraphs = self.extract_paragraphs(
            canvas,
            theme_map,
            layout_root=layout_root,
            master_root=master_root,
            presentation_root=presentation_root,
        )

        arrow_ends = extract_arrow_ends(self.element)
        start_marker, end_marker = extract_endpoint_markers(self.element, stroke=line)

        line_endpoints: LineEndpoints | None = None
        arc_path: ArcPath | None = None
        svg_path: str | None = None

        if layout is not None:
            preset = self.preset_geometry
            if preset in BLOCK_ARROW_PRESETS:
                block = extract_block_arrow_geometry(
                    self.element,
                    layout,
                    group_transform=group_transform,
                )
                if block is not None:
                    line_endpoints = block.line_endpoints
                    arc_path = block.arc_path
                    if arrow_ends is None and block.arrow_ends is not None:
                        arrow_ends = block.arrow_ends
            elif preset in CONNECTOR_LINE_PRESETS or self.shape_type in ("connector", "line"):
                line_endpoints = extract_line_endpoints(
                    self.element,
                    layout,
                    group_transform=group_transform,
                )

            if arc_path is None and (
                preset == "arc"
                or preset in CURVED_BLOCK_ARROWS
                or preset == "curvedConnector3"
                or self.shape_type == "freeform"
            ):
                arc_path = extract_arc_path(
                    self.element,
                    layout,
                    group_transform=group_transform,
                )

            if self.shape_type == "freeform":
                svg_path = extract_svg_path_from_cust_geom(
                    self.element,
                    layout,
                    group_transform=group_transform,
                )

        return ShapeVisualProperties(
            shape_id=self.shape_id,
            shape_name=self.shape_name,
            shape_type=self.shape_type,
            preset_geometry=self.preset_geometry,
            z_index=self.z_index,
            group_id=self.group_id,
            layout=layout,
            fill=fill_hex,
            fill_color=fill_color,
            line=line,
            font=font,
            paragraphs=paragraphs,
            arrow_ends=arrow_ends,
            line_endpoints=line_endpoints,
            arc_path=arc_path,
            start_marker=start_marker,
            end_marker=end_marker,
            svg_path=svg_path,
        )


def _iter_shapes_recursive(
    shapes: Any,
    z_index_start: int = 0,
    parent_group_id: str | None = None,
) -> Iterator[AdaptedShape]:
    """Recursively yield AdaptedShape wrappers in z-index order, flattening groups."""
    z_idx = z_index_start
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            group_id = str(shape.shape_id)
            yield from _iter_shapes_recursive(shape.shapes, z_idx, group_id)
            z_idx += len(list(shape.shapes))
        else:
            yield AdaptedShape(shape, z_index=z_idx, group_id=parent_group_id)
            z_idx += 1


class AdaptedSlide:
    """Typed slide wrapper exposing shapes in z-index order and lookup by shape_id."""

    def __init__(self, slide_number: int, raw_slide: Any) -> None:
        self.slide_number = slide_number
        self._slide = raw_slide
        self.shapes: tuple[AdaptedShape, ...] = tuple(_iter_shapes_recursive(raw_slide.shapes))
        self.shapes_by_id: dict[str, AdaptedShape] = {
            shape.shape_id: shape for shape in self.shapes
        }
        self.z_indices_by_id: dict[str, int] = {
            shape.shape_id: shape.z_index for shape in self.shapes
        }

    def get_shape(self, shape_id: str) -> AdaptedShape | None:
        """Look up an AdaptedShape by string shape ID."""
        return self.shapes_by_id.get(str(shape_id))


class PptxPresentationAdapter:
    """Quarantined python-pptx adapter opened from a PptxArchive, bytes buffer, or path."""

    def __init__(self, presentation: Any) -> None:
        self._prs = presentation
        self.slide_width_emu = int(presentation.slide_width or 9144000)
        self.slide_height_emu = int(presentation.slide_height or 6858000)
        self.canvas = compute_canvas_transform(self.slide_width_emu, self.slide_height_emu)
        self._slides: list[AdaptedSlide] = [
            AdaptedSlide(idx, raw_slide)
            for idx, raw_slide in enumerate(presentation.slides, start=1)
        ]

    @classmethod
    def from_archive(cls, archive: PptxArchive) -> PptxPresentationAdapter:
        """Open a python-pptx Presentation from `archive.raw_bytes` in memory."""
        return cls(Presentation(io.BytesIO(archive.raw_bytes)))

    @classmethod
    def from_bytes(cls, data: bytes) -> PptxPresentationAdapter:
        """Open a python-pptx Presentation from raw PPTX bytes."""
        return cls(Presentation(io.BytesIO(data)))

    @classmethod
    def from_path(cls, path: Path | str) -> PptxPresentationAdapter:
        """Open a python-pptx Presentation from a file path."""
        return cls(Presentation(str(path)))

    @property
    def slide_count(self) -> int:
        """Total number of slides in the presentation."""
        return len(self._slides)

    @property
    def slides(self) -> tuple[AdaptedSlide, ...]:
        """All slides in 1-indexed presentation order."""
        return tuple(self._slides)

    def get_slide(self, slide_number: int) -> AdaptedSlide:
        """Return the AdaptedSlide for a 1-indexed slide number."""
        if slide_number < 1 or slide_number > len(self._slides):
            raise IndexError(f"Slide number {slide_number} out of range 1..{len(self._slides)}")
        return self._slides[slide_number - 1]
