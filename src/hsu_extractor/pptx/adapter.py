"""Quarantined python-pptx presentation and shape adapter with unified font scaling."""

from __future__ import annotations

import contextlib
import io
from collections.abc import Iterator
from dataclasses import dataclass
from pathlib import Path
from typing import Any, cast

from pptx import Presentation
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from hsu_extractor.domain.geometry import ArcPath, BoundingBox, LineEndpoints, Number
from hsu_extractor.domain.styles import (
    ArrowEnds,
    CircleMarker,
    ColorValue,
    FontSpec,
    StrokeSpec,
    TextAlign,
    VerticalAlign,
)
from hsu_extractor.pptx.archive import PptxArchive
from hsu_extractor.pptx.geometry import (
    CanvasTransform,
    GroupTransform,
    centipt_to_scaled_px,
    compute_canvas_transform,
    emu_to_px,
    normalize_degrees,
    pt_to_scaled_px,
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
from hsu_extractor.pptx.theme import ThemeColorMap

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

_V_ALIGN_MAP: dict[Any, VerticalAlign] = {
    MSO_ANCHOR.TOP: "top",
    MSO_ANCHOR.MIDDLE: "middle",
    MSO_ANCHOR.BOTTOM: "bottom",
}

_H_ALIGN_MAP: dict[Any, TextAlign] = {
    PP_ALIGN.LEFT: "left",
    PP_ALIGN.CENTER: "center",
    PP_ALIGN.RIGHT: "right",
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
class AdaptedRun:
    """Typed snapshot of a single python-pptx text run."""

    text: str
    raw_font_name: str | None
    font_name: str | None
    font_size_pt: float | None
    font_size_px: float | None
    bold: bool | None
    italic: bool | None
    underline: bool | None
    color_value: ColorValue | None


@dataclass(frozen=True)
class AdaptedParagraph:
    """Typed snapshot of a python-pptx paragraph with alignment and runs."""

    text: str
    align: TextAlign | None
    default_bold: bool
    default_italic: bool
    default_underline: bool
    runs: tuple[AdaptedRun, ...]
    default_font_name: str | None = None
    default_raw_font_name: str | None = None
    default_font_size_px: float | None = None


@dataclass(frozen=True)
class AdaptedTextFrame:
    """Typed snapshot of a python-pptx text frame."""

    text: str
    v_align: VerticalAlign | None
    word_wrap: bool | None
    paragraphs: tuple[AdaptedParagraph, ...]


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
        """Extract solid fill ColorValue (RGB or resolved theme color)."""
        try:
            if not hasattr(self._shape, "fill"):
                return None
            fill = self._shape.fill
            if fill.type is None:
                return None
            return _resolve_color_format(fill.fore_color, theme_map)
        except Exception:
            return None

    def extract_line(
        self,
        theme_map: ThemeColorMap | None = None,
        *,
        respect_no_fill: bool = False,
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

            if (
                width_px is None
                and color_hex is None
                and theme_color is None
                and dash is None
                and linecap is None
                and linejoin is None
            ):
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

    def read_text_frame(
        self,
        canvas: CanvasTransform,
        theme_map: ThemeColorMap | None = None,
    ) -> AdaptedTextFrame | None:
        """Read structured paragraphs and runs with unified 96/72 scaled font sizes."""
        if not self.has_text_frame:
            return None
        try:
            tf = self._shape.text_frame
        except Exception:
            return None
        if not tf.paragraphs:
            return None

        v_align: VerticalAlign | None = None
        with contextlib.suppress(Exception):
            v_align = _V_ALIGN_MAP.get(tf.vertical_anchor)

        word_wrap: bool | None = None
        try:
            raw_wrap = tf.word_wrap
            if isinstance(raw_wrap, bool):
                word_wrap = raw_wrap
        except Exception:
            pass

        paragraphs: list[AdaptedParagraph] = []
        for para in tf.paragraphs:
            align = _H_ALIGN_MAP.get(para.alignment) if para.alignment else None
            def_bold = False
            def_italic = False
            def_underline = False
            def_raw_font_name: str | None = None
            def_font_name: str | None = None
            def_font_size_px: float | None = None
            with contextlib.suppress(Exception):
                para_xml = cast(XmlElement, para._element)
                p_pr = elem_find_child(para_xml, "a:pPr")
                def_rpr = elem_find_child(p_pr, "a:defRPr") if p_pr is not None else None
                if def_rpr is not None:
                    def_bold = def_rpr.get("b") == "1"
                    def_italic = def_rpr.get("i") == "1"
                    u_attr = def_rpr.get("u")
                    def_underline = bool(u_attr and u_attr != "none")
                    sz_attr = def_rpr.get("sz")
                    if sz_attr:
                        def_font_size_px = centipt_to_scaled_px(int(sz_attr), canvas.scale)
                    latin = elem_find_child(def_rpr, "a:latin")
                    if latin is not None:
                        def_raw_font_name = latin.get("typeface")
                        def_font_name = normalize_font_name(def_raw_font_name)

            runs: list[AdaptedRun] = []
            for run in para.runs:
                font = run.font
                raw_name = font.name
                norm_name = normalize_font_name(raw_name)
                size_pt: float | None = None
                size_px: float | None = None
                if font.size is not None:
                    size_pt = float(font.size.pt)
                    size_px = pt_to_scaled_px(size_pt, canvas.scale)
                color_val = _resolve_color_format(font.color, theme_map)
                runs.append(
                    AdaptedRun(
                        text=str(run.text or ""),
                        raw_font_name=raw_name,
                        font_name=norm_name,
                        font_size_pt=size_pt,
                        font_size_px=size_px,
                        bold=font.bold,
                        italic=font.italic,
                        underline=bool(font.underline)
                        if isinstance(font.underline, bool)
                        else None,
                        color_value=color_val,
                    )
                )

            paragraphs.append(
                AdaptedParagraph(
                    text=str(para.text or ""),
                    align=align,
                    default_bold=def_bold,
                    default_italic=def_italic,
                    default_underline=def_underline,
                    runs=tuple(runs),
                    default_font_name=def_font_name,
                    default_raw_font_name=def_raw_font_name,
                    default_font_size_px=def_font_size_px,
                )
            )

        return AdaptedTextFrame(
            text=str(tf.text or ""),
            v_align=v_align,
            word_wrap=word_wrap,
            paragraphs=tuple(paragraphs),
        )

    def extract_font(
        self,
        canvas: CanvasTransform,
        theme_map: ThemeColorMap | None = None,
    ) -> FontSpec | None:
        """Extract block-level FontSpec with unified 96/72 scaling and explicit font_name."""
        tf = self.read_text_frame(canvas, theme_map)
        if tf is None or not tf.paragraphs:
            return None

        first_para = tf.paragraphs[0]
        font_name: str | None = first_para.default_font_name
        font_size: float | None = first_para.default_font_size_px
        bold: bool | None = (
            True
            if (
                first_para.default_bold
                or (
                    first_para.default_raw_font_name
                    and "bold" in first_para.default_raw_font_name.lower()
                )
            )
            else None
        )
        italic: bool | None = True if first_para.default_italic else None
        underline: bool | None = True if first_para.default_underline else None
        color: str | None = None
        color_value: ColorValue | None = None
        theme_color: str | None = None
        wrap: bool | None = True if tf.word_wrap else None

        is_title = self.is_title_placeholder

        found_run: AdaptedRun | None = None
        for para in tf.paragraphs:
            for run in para.runs:
                if run.text.strip():
                    found_run = run
                    break
            if found_run is not None:
                break

        if found_run is not None:
            if found_run.raw_font_name is not None:
                if "bold" in found_run.raw_font_name.lower():
                    bold = True
                font_name = found_run.font_name
            if found_run.font_size_px is not None:
                font_size = found_run.font_size_px

            if found_run.bold is True:
                bold = True
            elif found_run.bold is False:
                bold = None
            elif found_run.bold is None and is_title and bold is None:
                bold = True

            if found_run.italic is True:
                italic = True
            elif found_run.italic is False:
                italic = None

            if found_run.underline is True:
                underline = True
            elif found_run.underline is False:
                underline = None

            if found_run.color_value is not None:
                color_value = found_run.color_value
                if found_run.color_value.hex is not None:
                    color = found_run.color_value.hex
                elif found_run.color_value.theme_color is not None:
                    theme_color = found_run.color_value.theme_color

        if (
            font_name is None
            and font_size is None
            and bold is None
            and italic is None
            and underline is None
            and color is None
            and theme_color is None
            and first_para.align is None
            and tf.v_align is None
            and wrap is None
        ):
            return None

        return FontSpec(
            font_name=font_name,
            font_size=font_size,
            bold=bold,
            italic=italic,
            underline=underline,
            color=color,
            color_value=color_value,
            theme_color=theme_color,
            align=first_para.align,
            v_align=tf.v_align,
            wrap=wrap,
        )

    def extract_visual_properties(
        self,
        canvas: CanvasTransform,
        *,
        theme_map: ThemeColorMap | None = None,
        group_transform: GroupTransform | None = None,
        respect_no_fill: bool = False,
    ) -> ShapeVisualProperties:
        """Extract all typed visual, geometry, line, arc, and font properties for this shape."""
        layout = self.extract_layout(canvas, group_transform=group_transform)
        fill_color = self.extract_fill(theme_map)
        fill_hex = fill_color.hex if fill_color is not None else None
        line = self.extract_line(theme_map, respect_no_fill=respect_no_fill)
        font = self.extract_font(canvas, theme_map)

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
