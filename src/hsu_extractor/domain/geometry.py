"""Canvas geometry, path, and motion primitives for the 960x540 MBS canvas."""

from __future__ import annotations

from pydantic import BaseModel

Number = int | float


class Dimensions(BaseModel):
    """Width and height dimensions in pixels."""

    width: int
    height: int


class Point2D(BaseModel):
    """2D coordinate point in 960x540 canvas pixel space."""

    x: Number
    y: Number


class BoundingBox(BaseModel):
    """Absolute position, size, rotation, and optional padding on the 960x540 canvas."""

    x: Number
    y: Number
    width: Number
    height: Number
    rotation: Number = 0
    padding: str | Number | None = None


class LineEndpoints(BaseModel):
    """Resolved start and end points of a line or connector in 960x540 canvas pixels."""

    start: Point2D
    end: Point2D


class ArcPath(BaseModel):
    """Arc geometry matching MBS Arc props (quadratic bezier or SVG elliptical arc)."""

    start: Point2D
    end: Point2D
    curve: Number = 0
    shift: Number | None = None
    large_arc: bool = False
    rx: Number | None = None
    ry: Number | None = None


class MotionPath(BaseModel):
    """Forward translation delta in 960x540 canvas pixels relative to starting layout."""

    dx: Number
    dy: Number
    duration: int = 500
    easing: str | None = None
    path_edit_mode: str | None = None


class KeyframeSpec(BaseModel):
    """Step-triggered additive transform or style keyframe matching MBS Fragment keyframes."""

    step: Number
    x: Number | None = None
    y: Number | None = None
    width: Number | None = None
    height: Number | None = None
    rotation: Number | None = None
    opacity: float | None = None
    color: str | None = None
    duration: int | None = None
    easing: str | None = None
