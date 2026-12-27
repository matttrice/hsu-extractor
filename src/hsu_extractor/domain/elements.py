"""Slide element, hyperlink, scripture, pen, table, and exit-event IR models."""

from __future__ import annotations

from typing import Annotated, Literal

from pydantic import BaseModel, ConfigDict, Field

from hsu_extractor.domain.assets import AssetRef
from hsu_extractor.domain.geometry import (
    ArcPath,
    BoundingBox,
    LineEndpoints,
    Number,
    Point2D,
)
from hsu_extractor.domain.styles import (
    AnimationPreset,
    AnimationSpec,
    ArrowEnds,
    CellBorders,
    CircleMarker,
    ColorValue,
    FontSpec,
    RectStroke,
    StrokeSpec,
    TextAlign,
    TimingMode,
)

HyperlinkType = Literal["customshow", "slide", "action", "url"]
ScriptureScale = Literal["sm", "md", "lg"]
PictureFit = Literal["cover", "contain", "fill"]


class Hyperlink(BaseModel):
    """Typed navigation hyperlink supporting PPTX actions and MBS drill targets."""

    type: HyperlinkType
    id: int | None = None
    name: str | None = None
    slide_number: int | None = None
    r_id: str | None = None
    action: str | None = None
    url: str | None = None
    drill_to: str | None = None
    click_to: str | None = None
    return_here: bool = False
    auto_drill: bool = False


class PenSpan(BaseModel):
    """Inline step-aware highlight, underline, or emphasis span matching MBS Pen."""

    text: str | None = None
    start_offset: int | None = None
    end_offset: int | None = None
    step: Number | None = None
    exit_step: Number | None = None
    highlight: bool | str = True
    underline: bool | str = False
    bold: bool = False
    italic: bool = False
    color: str | None = None


class ScriptureOverlayHint(BaseModel):
    """Detected base/overlay relationship between stacked PowerPoint scripture text boxes."""

    role: Literal["base", "overlay"]
    paired_shape_id: str | None = None
    paired_shape_name: str | None = None
    added_tags: list[str] = Field(default_factory=list)


class ScriptureMeta(BaseModel):
    """Structured scripture metadata matching MBS ScriptureBlock and nested Pen tags."""

    is_scripture: bool = True
    title: str | None = None
    version: str | None = None
    scale: ScriptureScale | None = None
    inline: bool = False
    overlay_hint: ScriptureOverlayHint | None = None
    pens: list[PenSpan] = Field(default_factory=list)


class TableCell(BaseModel):
    """Single cell inside a PowerPoint or MBS grid table."""

    text: str | None = None
    font: FontSpec | None = None
    fill: str | None = None
    fill_color: ColorValue | None = None
    borders: CellBorders | None = None
    col_span: int | None = None
    row_span: int | None = None
    h_merge: bool = False
    v_merge: bool = False


class TableData(BaseModel):
    """Grid geometry and cell contents for a table element."""

    rows: int
    cols: int
    col_widths: list[int | None] = Field(default_factory=list)
    row_heights: list[int | None] = Field(default_factory=list)
    cells: list[list[TableCell]] = Field(default_factory=list)


class TextRun(BaseModel):
    """Single styled text run within a mixed-format paragraph."""

    model_config = ConfigDict(extra="forbid")

    text: str
    font_size: Number | None = None
    font_name: str | None = None
    bold: bool | None = None
    italic: bool | None = None
    underline: bool | None = None
    superscript: bool | None = None
    subscript: bool | None = None
    color: str | None = None


class TextParagraph(BaseModel):
    """Paragraph containing ordered styled runs and optional horizontal alignment."""

    model_config = ConfigDict(extra="forbid")

    align: TextAlign | None = None
    runs: list[TextRun] = Field(default_factory=list)


class ShapeElement(BaseModel):
    """Text box, rectangle, ellipse, connector, arrow, arc, path, or freeform shape."""

    kind: Literal["shape"] = "shape"
    shape_id: str | None = None
    shape_name: str
    shape_type: str | None = None
    preset_geometry: str | None = None
    static: bool = False
    z_index: int | None = None
    group_id: str | None = None
    layout: BoundingBox | None = None
    text: str | None = None
    font: FontSpec | None = None
    paragraphs: list[TextParagraph] = Field(default_factory=list)
    fill: str | None = None
    fill_color: ColorValue | None = None
    line: StrokeSpec | None = None
    rect_stroke: RectStroke | None = None
    corner_radius: Number | None = None
    arrow_ends: ArrowEnds | None = None
    line_endpoints: LineEndpoints | None = None
    arc_path: ArcPath | None = None
    start_marker: CircleMarker | None = None
    end_marker: CircleMarker | None = None
    svg_path: str | None = None
    polygon_points: list[Point2D] | None = None
    hyperlink: Hyperlink | None = None
    is_scripture: bool = False
    scripture: ScriptureMeta | None = None
    animation: AnimationSpec | None = None


class PictureElement(BaseModel):
    """Image element positioned on the 960x540 slide canvas."""

    kind: Literal["picture"] = "picture"
    shape_id: str | None = None
    shape_name: str
    shape_type: Literal["picture"] = "picture"
    image: str
    asset_ref: AssetRef | None = None
    description: str | None = None
    fit: PictureFit | None = None
    static: bool = False
    z_index: int | None = None
    group_id: str | None = None
    layout: BoundingBox | None = None
    line: StrokeSpec | None = None
    hyperlink: Hyperlink | None = None
    animation: AnimationSpec | None = None


class TableElement(BaseModel):
    """Table grid element positioned on the 960x540 slide canvas."""

    kind: Literal["table"] = "table"
    shape_id: str | None = None
    shape_name: str
    shape_type: Literal["table"] = "table"
    static: bool = False
    z_index: int | None = None
    group_id: str | None = None
    layout: BoundingBox | None = None
    table: TableData
    animation: AnimationSpec | None = None


class ExitEvent(BaseModel):
    """Inline animation exit event tied to an existing slide element."""

    kind: Literal["exit"] = "exit"
    shape_id: str | None = None
    shape_name: str
    sequence: int
    timing: TimingMode = "click"
    delay: int = 0
    exit_effect: AnimationPreset = "fade"
    exit_preset_id: str | None = None
    exit_preset_subtype: str | None = None


AnimatedElement = Annotated[
    ShapeElement | PictureElement | TableElement | ExitEvent,
    Field(discriminator="kind"),
]
StaticElement = Annotated[
    ShapeElement | PictureElement | TableElement,
    Field(discriminator="kind"),
]
SlideElement = AnimatedElement
