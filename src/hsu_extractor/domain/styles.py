"""Typography, color, stroke, border, transition, and animation specifications."""

from __future__ import annotations

from typing import Literal

from pydantic import BaseModel, Field

from hsu_extractor.domain.geometry import KeyframeSpec, MotionPath, Number

TextAlign = Literal["left", "center", "right"]
VerticalAlign = Literal["top", "middle", "bottom"]
StrokeLineCap = Literal["butt", "round", "square"]
StrokeLineJoin = Literal["miter", "round", "bevel"]
TimingMode = Literal["click", "with", "after"]
ArrowEndType = Literal["none", "triangle", "stealth", "diamond", "oval", "arrow"]
AnimationPreset = Literal[
    "fade",
    "fly-up",
    "fly-down",
    "fly-left",
    "fly-right",
    "scale",
    "wipe",
    "wipe-up",
    "wipe-down",
    "wipe-left",
    "wipe-right",
    "draw",
    "none",
]


class ColorValue(BaseModel):
    """Color value carrying resolved hex, source theme color, and optional MBS palette token."""

    hex: str | None = None
    theme_color: str | None = None
    mbs_token: str | None = None
    opacity: float | None = None


class FontSpec(BaseModel):
    """Block-level typography and text-box alignment settings."""

    font_name: str | None = None
    font_size: Number | None = None
    bold: bool | None = None
    italic: bool | None = None
    underline: bool | None = None
    color: str | None = None
    color_value: ColorValue | None = None
    theme_color: str | None = None
    align: TextAlign | None = None
    v_align: VerticalAlign | None = None
    wrap: bool | None = None
    word_wrap: bool | None = None


class CircleMarker(BaseModel):
    """Endpoint circle marker matching MBS Line startMarker and endMarker props."""

    radius: Number
    fill: str | None = None


class StrokeSpec(BaseModel):
    """Uniform stroke specification for lines, arrows, arcs, borders, and shapes."""

    width: Number | None = None
    color: str | None = None
    color_value: ColorValue | None = None
    theme_color: str | None = None
    dash: str | None = None
    linecap: StrokeLineCap | None = None
    linejoin: StrokeLineJoin | None = None


class RectStroke(BaseModel):
    """Rectangle stroke specification supporting optional per-side overrides."""

    width: Number | None = None
    color: str | None = None
    color_value: ColorValue | None = None
    dash: str | None = None
    linecap: StrokeLineCap | None = None
    linejoin: StrokeLineJoin | None = None
    top: StrokeSpec | None = None
    right: StrokeSpec | None = None
    bottom: StrokeSpec | None = None
    left: StrokeSpec | None = None


class ArrowEnds(BaseModel):
    """Arrowhead configuration at the start (head) and end (tail) of a connector or arc."""

    head_end: str | None = None
    tail_end: str | None = None
    head_size: Number | None = None


class CellBorders(BaseModel):
    """Per-side stroke definitions for a table cell."""

    left: StrokeSpec | None = None
    right: StrokeSpec | None = None
    top: StrokeSpec | None = None
    bottom: StrokeSpec | None = None


class TransitionSpec(BaseModel):
    """Duration and easing configuration matching MBS Fragment TransitionConfig."""

    duration: int | None = None
    easing: str | None = None


class SlideTransition(BaseModel):
    """Slide-entry transition extracted from OOXML p:transition or MBS SlideBg."""

    effect: AnimationPreset = "none"
    raw_type: str | None = None
    direction: str | None = None
    duration_ms: int | None = None
    advance_on_click: bool | None = None


class AnimationSpec(BaseModel):
    """Timing, entrance/exit effect, motion path, and keyframe metadata for an element."""

    sequence: int | None = None
    step: Number | None = None
    timing: TimingMode = "click"
    delay: int = 0
    entrance_effect: AnimationPreset | None = None
    entrance_preset_id: str | None = None
    entrance_preset_subtype: str | None = None
    duration: int | None = None
    easing: str | None = None
    exit_step: Number | None = None
    exit_effect: AnimationPreset | None = None
    exit_preset_id: str | None = None
    exit_preset_subtype: str | None = None
    motion_path: MotionPath | None = None
    keyframes: list[KeyframeSpec] = Field(default_factory=list)
    transition: TransitionSpec | None = None
