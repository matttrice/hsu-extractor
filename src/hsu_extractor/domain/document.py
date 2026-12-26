"""Root DeckDocument IR, SlideNode, SlideBackground, and CustomShowDef models."""

from __future__ import annotations

from typing import Literal

from pydantic import BaseModel, Field

from hsu_extractor.domain.assets import AssetRef
from hsu_extractor.domain.diagnostics import Diagnostic
from hsu_extractor.domain.elements import AnimatedElement, SlideElement, StaticElement
from hsu_extractor.domain.geometry import Dimensions
from hsu_extractor.domain.styles import ColorValue, SlideTransition

TARGET_CANVAS_WIDTH = 960
TARGET_CANVAS_HEIGHT = 540
SCHEMA_VERSION = "1.0.0"

BackgroundFit = Literal["cover", "contain"]


class SlideBackground(BaseModel):
    """Stage background layer matching MBS SlideBg and OOXML p:bg."""

    fill: str | None = None
    fill_color: ColorValue | None = None
    image: str | None = None
    image_ref: AssetRef | None = None
    alt: str | None = None
    fit: BackgroundFit = "cover"
    transition: SlideTransition | None = None
    elements: list[SlideElement] = Field(default_factory=list)


class CustomShowDef(BaseModel):
    """Named PowerPoint custom show metadata referencing linked slide numbers."""

    id: int
    name: str
    slide_numbers: list[int] = Field(default_factory=list)


class SlideNode(BaseModel):
    """Single presentation or linked slide in canonical 960x540 canvas coordinates."""

    slide_number: int
    title: str | None = None
    hidden: bool = False
    background: SlideBackground | None = None
    transition: SlideTransition | None = None
    animation_sequence: list[AnimatedElement] = Field(default_factory=list)
    static_content: list[StaticElement] = Field(default_factory=list)
    error: str | None = None


class DeckDocument(BaseModel):
    """Language-agnostic, JSON-serializable presentation deck IR on the 960x540 canvas."""

    schema_version: str = SCHEMA_VERSION
    deck_id: str | None = None
    title: str | None = None
    file_path: str | None = None
    file_name: str
    images_folder: str
    total_slides: int
    total_custom_shows: int = 0
    total_linked_slides: int = 0
    source_dimensions: Dimensions
    target_canvas: Dimensions = Field(
        default_factory=lambda: Dimensions(
            width=TARGET_CANVAS_WIDTH,
            height=TARGET_CANVAS_HEIGHT,
        )
    )
    scale_factor: float
    theme_colors: dict[str, str] = Field(default_factory=dict)
    custom_shows: dict[str, CustomShowDef] = Field(default_factory=dict)
    linked_slides: dict[str, SlideNode] = Field(default_factory=dict)
    slides: list[SlideNode] = Field(default_factory=list)
    assets: list[AssetRef] = Field(default_factory=list)
    diagnostics: list[Diagnostic] = Field(default_factory=list)
