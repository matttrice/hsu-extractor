"""Pure lxml line/connector endpoints, strokes, arrowheads, cubic-bezier arcs, and block arrows."""

from __future__ import annotations

import math
import re
from dataclasses import dataclass
from typing import Literal

from hsu_extractor.domain.geometry import ArcPath, BoundingBox, LineEndpoints, Point2D
from hsu_extractor.domain.styles import (
    ArrowEnds,
    CircleMarker,
    StrokeLineCap,
    StrokeLineJoin,
    StrokeSpec,
)
from hsu_extractor.pptx.geometry import (
    GroupTransform,
    emu_to_px,
    get_xfrm_flips,
    rotate_point,
)
from hsu_extractor.pptx.namespaces import XmlElement, elem_find_child, find, findall, local_name
from hsu_extractor.pptx.theme import ThemeColorMap, resolve_fill_color

CONNECTOR_LINE_PRESETS: frozenset[str] = frozenset({"line", "straightConnector1"})

STRAIGHT_BLOCK_ARROWS: frozenset[str] = frozenset(
    {
        "upArrow",
        "downArrow",
        "leftArrow",
        "rightArrow",
        "leftRightArrow",
        "upDownArrow",
    }
)

CURVED_BLOCK_ARROWS: frozenset[str] = frozenset(
    {
        "curvedUpArrow",
        "curvedDownArrow",
        "curvedLeftArrow",
        "curvedRightArrow",
    }
)

BLOCK_ARROW_PRESETS: frozenset[str] = STRAIGHT_BLOCK_ARROWS | CURVED_BLOCK_ARROWS

BlockArrowDirection = Literal["up", "down", "left", "right", "left-right", "up-down"]

_PRST_DASH_MAP: dict[str, str | None] = {
    "solid": None,
    "dash": "dash",
    "dashDot": "dashDot",
    "lgDash": "lgDash",
    "lgDashDot": "lgDashDot",
    "lgDashDotDot": "dashDotDot",
    "sysDash": "sysDash",
    "sysDot": "dot",
    "sysDashDot": "dashDot",
    "sysDashDotDot": "dashDotDot",
    "dot": "dot",
}

_LINECAP_MAP: dict[str, StrokeLineCap] = {
    "flat": "butt",
    "rnd": "round",
    "sq": "square",
}

_VAL_RE = re.compile(r"^val\s+(-?\d+)$")

_ARROW_HEAD_SIZE_BY_DIM: dict[str, int] = {
    "sm": 2,
    "med": 3,
    "lg": 4,
}

_MARKER_RADIUS_FACTOR: dict[str, float] = {
    "sm": 1.0,
    "med": 1.5,
    "lg": 2.25,
}

_CUBIC_SAMPLES_PER_SEGMENT = 32


@dataclass(frozen=True)
class BlockArrowGeometry:
    """Extracted directional endpoints or arc path for a preset block arrow shape."""

    preset: str
    direction: BlockArrowDirection
    curved: bool
    line_endpoints: LineEndpoints | None = None
    arc_path: ArcPath | None = None
    arrow_ends: ArrowEnds | None = None


def get_preset_geometry(shape_elem: XmlElement) -> str | None:
    """Return the `a:prstGeom@prst` preset geometry name for a shape element, if any."""
    prst_geom = find(shape_elem, "p:spPr/a:prstGeom")
    if prst_geom is None:
        return None
    return prst_geom.get("prst")


def _parse_av_lst(prst_geom: XmlElement) -> dict[str, int]:
    """Parse `a:avLst/a:gd` adjustment guide values (`fmla="val <int>"`) into a dict."""
    values: dict[str, int] = {}
    av_lst = elem_find_child(prst_geom, "a:avLst")
    if av_lst is None:
        return values
    for gd in findall(av_lst, "a:gd"):
        name = gd.get("name")
        fmla = gd.get("fmla", "").strip()
        if not name:
            continue
        match = _VAL_RE.match(fmla)
        if match:
            values[name] = int(match.group(1))
    return values


def _transform_box_point(
    local_x: float,
    local_y: float,
    layout: BoundingBox,
    *,
    flip_h: bool = False,
    flip_v: bool = False,
) -> tuple[float, float]:
    """Map a local box point in [0..w] x [0..h] to canvas coordinates with flip + rotation."""
    lx = float(layout.x)
    ly = float(layout.y)
    lw = float(layout.width)
    lh = float(layout.height)
    px = lw - local_x if flip_h else local_x
    py = lh - local_y if flip_v else local_y
    abs_x = lx + px
    abs_y = ly + py
    if layout.rotation:
        cx = lx + lw / 2.0
        cy = ly + lh / 2.0
        abs_x, abs_y = rotate_point(abs_x, abs_y, cx, cy, float(layout.rotation))
    return abs_x, abs_y


def _resolve_effective_flips(
    shape_elem: XmlElement,
    group_transform: GroupTransform | None = None,
) -> tuple[bool, bool]:
    """Return effective `(flip_h, flip_v)` combining shape xfrm flips and group flips."""
    flip_h, flip_v = get_xfrm_flips(shape_elem)
    if group_transform is not None:
        return group_transform.apply_flips(flip_h, flip_v)
    return flip_h, flip_v


def calculate_line_endpoints(
    layout: BoundingBox,
    *,
    flip_h: bool = False,
    flip_v: bool = False,
) -> LineEndpoints:
    """Compute exact start and end points for a line or straightConnector1 from its BoundingBox.

    In OOXML DrawingML, both `line` and `straightConnector1` span `(0, 0) -> (w, h)` before
    `flipH`/`flipV` mirroring around the bounding-box center and clockwise rotation.
    """
    lw = float(layout.width)
    lh = float(layout.height)
    sx, sy = _transform_box_point(0.0, 0.0, layout, flip_h=flip_h, flip_v=flip_v)
    ex, ey = _transform_box_point(lw, lh, layout, flip_h=flip_h, flip_v=flip_v)
    return LineEndpoints(
        start=Point2D(x=round(sx), y=round(sy)),
        end=Point2D(x=round(ex), y=round(ey)),
    )


def extract_line_endpoints(
    shape_elem: XmlElement,
    layout: BoundingBox,
    *,
    group_transform: GroupTransform | None = None,
) -> LineEndpoints | None:
    """Extract canvas LineEndpoints for a line, straightConnector1, or straight block arrow."""
    preset = get_preset_geometry(shape_elem)
    if preset in STRAIGHT_BLOCK_ARROWS:
        block = extract_block_arrow_geometry(shape_elem, layout, group_transform=group_transform)
        return block.line_endpoints if block is not None else None

    is_cxn = local_name(shape_elem) == "cxnSp"
    if preset in CONNECTOR_LINE_PRESETS or (is_cxn and preset is None):
        flip_h, flip_v = _resolve_effective_flips(shape_elem, group_transform)
        return calculate_line_endpoints(layout, flip_h=flip_h, flip_v=flip_v)
    return None


def extract_stroke_from_ln(
    ln_elem: XmlElement | None,
    theme_map: ThemeColorMap | dict[str, str] | None = None,
    *,
    apply_modifiers: bool = True,
    ignore_no_fill: bool = True,
) -> StrokeSpec | None:
    """Extract a typed StrokeSpec from an OOXML `a:ln` element."""
    if ln_elem is None:
        return None
    if ignore_no_fill and elem_find_child(ln_elem, "a:noFill") is not None:
        return None

    width_px: int | None = None
    raw_w = ln_elem.get("w")
    if raw_w:
        try:
            w_int = int(raw_w)
            if w_int > 0:
                width_px = emu_to_px(w_int)
        except ValueError:
            pass

    color_hex: str | None = None
    theme_color: str | None = None
    color_value = None
    solid_fill = elem_find_child(ln_elem, "a:solidFill")
    if solid_fill is not None:
        color_value = resolve_fill_color(
            solid_fill,
            theme_map,
            apply_modifiers=apply_modifiers,
        )
        if color_value is not None:
            color_hex = color_value.hex
            theme_color = color_value.theme_color

    dash: str | None = None
    prst_dash = elem_find_child(ln_elem, "a:prstDash")
    if prst_dash is not None:
        raw_dash = prst_dash.get("val")
        if raw_dash:
            dash = _PRST_DASH_MAP.get(raw_dash, raw_dash if raw_dash != "solid" else None)

    linecap: StrokeLineCap | None = None
    cap_attr = ln_elem.get("cap")
    if cap_attr in _LINECAP_MAP:
        linecap = _LINECAP_MAP[cap_attr]

    linejoin: StrokeLineJoin | None = None
    if elem_find_child(ln_elem, "a:round") is not None:
        linejoin = "round"
    elif elem_find_child(ln_elem, "a:bevel") is not None:
        linejoin = "bevel"
    elif elem_find_child(ln_elem, "a:miter") is not None:
        linejoin = "miter"

    if ignore_no_fill and color_hex is None and theme_color is None and dash is None:
        return None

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
        color_value=color_value,
        theme_color=theme_color,
        dash=dash,
        linecap=linecap,
        linejoin=linejoin,
    )


def extract_stroke_from_shape(
    shape_elem: XmlElement,
    theme_map: ThemeColorMap | dict[str, str] | None = None,
    *,
    apply_modifiers: bool = True,
    ignore_no_fill: bool = True,
) -> StrokeSpec | None:
    """Extract StrokeSpec from a shape's `p:spPr/a:ln` element."""
    ln = find(shape_elem, "p:spPr/a:ln")
    return extract_stroke_from_ln(
        ln,
        theme_map,
        apply_modifiers=apply_modifiers,
        ignore_no_fill=ignore_no_fill,
    )


def _derive_head_size(end_elem: XmlElement) -> int | None:
    """Map OOXML arrow end `w`/`len` attributes to a non-default MBS head_size."""
    w_attr = end_elem.get("w")
    len_attr = end_elem.get("len")
    if not w_attr and not len_attr:
        return None
    w_size = _ARROW_HEAD_SIZE_BY_DIM.get(w_attr or "med", 3)
    len_size = _ARROW_HEAD_SIZE_BY_DIM.get(len_attr or "med", 3)
    if w_size == 4 or len_size == 4:
        return 4
    if w_size == 2 and len_size == 2:
        return 2
    return None


def extract_arrow_ends_from_ln(ln_elem: XmlElement | None) -> ArrowEnds | None:
    """Extract `ArrowEnds` (`head_end`, `tail_end`, optional `head_size`) from `a:ln`."""
    if ln_elem is None:
        return None

    head_end_val: str | None = None
    tail_end_val: str | None = None
    head_size: int | None = None

    head_el = elem_find_child(ln_elem, "a:headEnd")
    if head_el is not None:
        h_type = head_el.get("type", "none")
        if h_type and h_type != "none":
            head_end_val = h_type
            head_size = _derive_head_size(head_el)

    tail_el = elem_find_child(ln_elem, "a:tailEnd")
    if tail_el is not None:
        t_type = tail_el.get("type", "none")
        if t_type and t_type != "none":
            tail_end_val = t_type
            tail_size = _derive_head_size(tail_el)
            if tail_size is not None:
                head_size = max(head_size, tail_size) if head_size is not None else tail_size

    if head_end_val is None and tail_end_val is None:
        return None

    return ArrowEnds(head_end=head_end_val, tail_end=tail_end_val, head_size=head_size)


def extract_arrow_ends(shape_elem: XmlElement) -> ArrowEnds | None:
    """Extract `ArrowEnds` from a shape element's `p:spPr/a:ln`."""
    return extract_arrow_ends_from_ln(find(shape_elem, "p:spPr/a:ln"))


def extract_endpoint_markers_from_ln(
    ln_elem: XmlElement | None,
    stroke: StrokeSpec | None = None,
) -> tuple[CircleMarker | None, CircleMarker | None]:
    """Extract `(start_marker, end_marker)` CircleMarkers for `oval` line ends."""
    if ln_elem is None:
        return None, None

    stroke_w = float(stroke.width) if stroke is not None and stroke.width else 4.0
    fill = stroke.color if stroke is not None else None

    def _marker_for(tag: str) -> CircleMarker | None:
        el = elem_find_child(ln_elem, tag)
        if el is None or el.get("type") != "oval":
            return None
        dim_key = el.get("w") or el.get("len") or "med"
        factor = _MARKER_RADIUS_FACTOR.get(dim_key, 1.5)
        radius = max(4, round(stroke_w * factor))
        return CircleMarker(radius=radius, fill=fill)

    return _marker_for("a:headEnd"), _marker_for("a:tailEnd")


def extract_endpoint_markers(
    shape_elem: XmlElement,
    stroke: StrokeSpec | None = None,
) -> tuple[CircleMarker | None, CircleMarker | None]:
    """Extract `(start_marker, end_marker)` CircleMarkers from a shape element's `a:ln`."""
    return extract_endpoint_markers_from_ln(find(shape_elem, "p:spPr/a:ln"), stroke)


def _eval_cubic(
    p0: tuple[float, float],
    cp1: tuple[float, float],
    cp2: tuple[float, float],
    p3: tuple[float, float],
    t: float,
) -> tuple[float, float]:
    """Evaluate a 2D cubic Bezier curve at parameter t in [0, 1]."""
    mt = 1.0 - t
    mt2 = mt * mt
    t2 = t * t
    return (
        mt2 * mt * p0[0] + 3.0 * mt2 * t * cp1[0] + 3.0 * mt * t2 * cp2[0] + t2 * t * p3[0],
        mt2 * mt * p0[1] + 3.0 * mt2 * t * cp1[1] + 3.0 * mt * t2 * cp2[1] + t2 * t * p3[1],
    )


def _select_stroke_path(cust_geom: XmlElement) -> XmlElement | None:
    """Select the primary stroke path (`fill="none"`) or first path from `a:custGeom`."""
    path_lst = elem_find_child(cust_geom, "a:pathLst")
    if path_lst is None:
        return None
    paths = findall(path_lst, "a:path")
    if not paths:
        return None
    for path in paths:
        if path.get("fill") == "none":
            return path
    return paths[0]


def _quad_curve_and_shift(
    start: tuple[float, float],
    end: tuple[float, float],
    peak: tuple[float, float],
) -> tuple[int, int | None]:
    """Compute MBS Arc `curve` and optional `shift` matching peak deviation from chord.

    In MBS `Arc.svelte`, `computeQuadControlPoint` offsets the quadratic control point by
    `perp * curve + par * shift` where `perp = (-dy/len, dx/len)` and `par = (dx/len, dy/len)`.
    Because the quadratic Bezier midpoint Q(0.5) reaches `0.5 * (perp * curve + par * shift)`,
    exact peak matching sets `curve = 2 * sagitta` and `shift = 2 * parallel_offset`.
    """
    dx = end[0] - start[0]
    dy = end[1] - start[1]
    chord = math.hypot(dx, dy)
    if chord < 1e-6:
        return 0, None
    perp_x = -dy / chord
    perp_y = dx / chord
    par_x = dx / chord
    par_y = dy / chord
    mid_x = (start[0] + end[0]) / 2.0
    mid_y = (start[1] + end[1]) / 2.0
    vx = peak[0] - mid_x
    vy = peak[1] - mid_y
    sagitta = vx * perp_x + vy * perp_y
    par_offset = vx * par_x + vy * par_y
    curve = round(2.0 * sagitta)
    raw_shift = round(2.0 * par_offset)
    shift = raw_shift if abs(raw_shift) >= 2 else None
    return curve, shift


def extract_arc_path_from_cust_geom(
    shape_elem: XmlElement,
    layout: BoundingBox,
    *,
    group_transform: GroupTransform | None = None,
) -> ArcPath | None:
    """Extract an MBS-calibrated `ArcPath` from an OOXML `a:custGeom` cubic-bezier path."""
    cust_geom = find(shape_elem, "p:spPr/a:custGeom")
    if cust_geom is None:
        return None
    stroke_path = _select_stroke_path(cust_geom)
    if stroke_path is None:
        return None

    path_w = int(stroke_path.get("w", "21600")) or 21600
    path_h = int(stroke_path.get("h", "21600")) or 21600
    lw = float(layout.width)
    lh = float(layout.height)
    flip_h, flip_v = _resolve_effective_flips(shape_elem, group_transform)

    def _map_pt(px: int, py: int) -> tuple[float, float]:
        local_x = (px / path_w) * lw
        local_y = (py / path_h) * lh
        return _transform_box_point(local_x, local_y, layout, flip_h=flip_h, flip_v=flip_v)

    start: tuple[float, float] | None = None
    cur: tuple[float, float] | None = None
    samples: list[tuple[float, float]] = []
    has_cubic = False
    is_closed = False

    for child in stroke_path:
        tag = local_name(child)
        if tag == "moveTo":
            pt = elem_find_child(child, "a:pt")
            if pt is not None:
                cur = _map_pt(int(pt.get("x", "0")), int(pt.get("y", "0")))
                if start is None:
                    start = cur
                samples.append(cur)
        elif tag == "cubicBezTo" and cur is not None:
            pts = findall(child, "a:pt")
            if len(pts) >= 3:
                has_cubic = True
                cp1 = _map_pt(int(pts[0].get("x", "0")), int(pts[0].get("y", "0")))
                cp2 = _map_pt(int(pts[1].get("x", "0")), int(pts[1].get("y", "0")))
                end_pt = _map_pt(int(pts[2].get("x", "0")), int(pts[2].get("y", "0")))
                for step in range(1, _CUBIC_SAMPLES_PER_SEGMENT + 1):
                    samples.append(
                        _eval_cubic(cur, cp1, cp2, end_pt, step / _CUBIC_SAMPLES_PER_SEGMENT)
                    )
                cur = end_pt
        elif tag == "quadBezTo" and cur is not None:
            pts = findall(child, "a:pt")
            if len(pts) >= 2:
                has_cubic = True
                cp = _map_pt(int(pts[0].get("x", "0")), int(pts[0].get("y", "0")))
                end_pt = _map_pt(int(pts[1].get("x", "0")), int(pts[1].get("y", "0")))
                for step in range(1, _CUBIC_SAMPLES_PER_SEGMENT + 1):
                    t = step / _CUBIC_SAMPLES_PER_SEGMENT
                    mt = 1.0 - t
                    samples.append(
                        (
                            mt * mt * cur[0] + 2.0 * mt * t * cp[0] + t * t * end_pt[0],
                            mt * mt * cur[1] + 2.0 * mt * t * cp[1] + t * t * end_pt[1],
                        )
                    )
                cur = end_pt
        elif tag == "lnTo" and cur is not None:
            pt = elem_find_child(child, "a:pt")
            if pt is not None:
                cur = _map_pt(int(pt.get("x", "0")), int(pt.get("y", "0")))
                samples.append(cur)
        elif tag == "close":
            is_closed = True

    if not has_cubic or start is None or cur is None:
        return None

    chord = math.hypot(cur[0] - start[0], cur[1] - start[1])
    # Closed filled shapes whose path returns to start are silhouettes, not open arcs.
    if is_closed and stroke_path.get("fill") != "none" and chord < 2.0:
        return None
    if chord < 1e-6:
        return None

    dx = cur[0] - start[0]
    dy = cur[1] - start[1]
    perp_x = -dy / chord
    perp_y = dx / chord
    mid_x = (start[0] + cur[0]) / 2.0
    mid_y = (start[1] + cur[1]) / 2.0

    best_peak = start
    best_abs_sag = -1.0
    for pt in samples:
        sag = abs((pt[0] - mid_x) * perp_x + (pt[1] - mid_y) * perp_y)
        if sag > best_abs_sag:
            best_abs_sag = sag
            best_peak = pt

    curve, shift = _quad_curve_and_shift(start, cur, best_peak)
    return ArcPath(
        start=Point2D(x=round(start[0]), y=round(start[1])),
        end=Point2D(x=round(cur[0]), y=round(cur[1])),
        curve=curve,
        shift=shift,
    )


def extract_svg_path_from_cust_geom(
    shape_elem: XmlElement,
    layout: BoundingBox,
    *,
    group_transform: GroupTransform | None = None,
) -> str | None:
    """Serialize an OOXML `a:custGeom` path into an SVG path `d` string in local layout coords."""
    cust_geom = find(shape_elem, "p:spPr/a:custGeom")
    if cust_geom is None:
        return None
    stroke_path = _select_stroke_path(cust_geom)
    if stroke_path is None:
        return None

    path_w = int(stroke_path.get("w", "21600")) or 21600
    path_h = int(stroke_path.get("h", "21600")) or 21600
    lw = float(layout.width)
    lh = float(layout.height)
    flip_h, flip_v = _resolve_effective_flips(shape_elem, group_transform)

    def _local(px: int, py: int) -> tuple[float, float]:
        x = (px / path_w) * lw
        y = (py / path_h) * lh
        if flip_h:
            x = lw - x
        if flip_v:
            y = lh - y
        return round(x, 2), round(y, 2)

    commands: list[str] = []
    for child in stroke_path:
        tag = local_name(child)
        if tag == "moveTo":
            pt = elem_find_child(child, "a:pt")
            if pt is not None:
                x, y = _local(int(pt.get("x", "0")), int(pt.get("y", "0")))
                commands.append(f"M {x:g},{y:g}")
        elif tag == "lnTo":
            pt = elem_find_child(child, "a:pt")
            if pt is not None:
                x, y = _local(int(pt.get("x", "0")), int(pt.get("y", "0")))
                commands.append(f"L {x:g},{y:g}")
        elif tag == "cubicBezTo":
            pts = findall(child, "a:pt")
            if len(pts) >= 3:
                p1 = _local(int(pts[0].get("x", "0")), int(pts[0].get("y", "0")))
                p2 = _local(int(pts[1].get("x", "0")), int(pts[1].get("y", "0")))
                p3 = _local(int(pts[2].get("x", "0")), int(pts[2].get("y", "0")))
                commands.append(f"C {p1[0]:g},{p1[1]:g} {p2[0]:g},{p2[1]:g} {p3[0]:g},{p3[1]:g}")
        elif tag == "quadBezTo":
            pts = findall(child, "a:pt")
            if len(pts) >= 2:
                p1 = _local(int(pts[0].get("x", "0")), int(pts[0].get("y", "0")))
                p2 = _local(int(pts[1].get("x", "0")), int(pts[1].get("y", "0")))
                commands.append(f"Q {p1[0]:g},{p1[1]:g} {p2[0]:g},{p2[1]:g}")
        elif tag == "close":
            commands.append("Z")

    return " ".join(commands) if commands else None


def _ellipse_param_angle(ray_deg: float, rx: float, ry: float) -> float:
    """Convert an ECMA-376 visual ray angle (degrees) into parametric ellipse angle (radians)."""
    rad = math.radians(ray_deg)
    if rx <= 0.0 or ry <= 0.0:
        return rad
    return math.atan2(rx * math.sin(rad), ry * math.cos(rad))


def extract_arc_path_from_preset_arc(
    shape_elem: XmlElement,
    layout: BoundingBox,
    *,
    group_transform: GroupTransform | None = None,
) -> ArcPath | None:
    """Extract an `ArcPath` from an OOXML preset `prst="arc"` shape using `adj1`/`adj2`."""
    prst_geom = find(shape_elem, "p:spPr/a:prstGeom")
    if prst_geom is None or prst_geom.get("prst") != "arc":
        return None

    av = _parse_av_lst(prst_geom)
    # ECMA-376 defaults: adj1 = 270 deg (16200000), adj2 = 0 deg (0).
    adj1 = av.get("adj1", 16200000)
    adj2 = av.get("adj2", 0)
    st_deg = (adj1 / 60000.0) % 360.0
    en_deg = (adj2 / 60000.0) % 360.0
    sw_deg = (en_deg - st_deg) % 360.0
    if sw_deg == 0.0 and adj1 != adj2:
        sw_deg = 360.0

    lw = float(layout.width)
    lh = float(layout.height)
    rx = lw / 2.0
    ry = lh / 2.0
    if rx <= 0.0 and ry <= 0.0:
        return None

    phi1 = _ellipse_param_angle(st_deg, rx, ry)
    phi2 = _ellipse_param_angle(en_deg, rx, ry)
    phi_mid = _ellipse_param_angle((st_deg + sw_deg / 2.0) % 360.0, rx, ry)

    flip_h, flip_v = _resolve_effective_flips(shape_elem, group_transform)
    p_start = _transform_box_point(
        rx + rx * math.cos(phi1),
        ry + ry * math.sin(phi1),
        layout,
        flip_h=flip_h,
        flip_v=flip_v,
    )
    p_end = _transform_box_point(
        rx + rx * math.cos(phi2),
        ry + ry * math.sin(phi2),
        layout,
        flip_h=flip_h,
        flip_v=flip_v,
    )
    p_mid = _transform_box_point(
        rx + rx * math.cos(phi_mid),
        ry + ry * math.sin(phi_mid),
        layout,
        flip_h=flip_h,
        flip_v=flip_v,
    )

    large_arc = sw_deg > 180.0
    # Unflipped OOXML preset arc sweeps clockwise; single-axis flip reverses sweep direction.
    is_cw = not (flip_h ^ flip_v)

    rot_mod = abs(float(layout.rotation)) % 180.0
    eff_rx, eff_ry = (ry, rx) if 45.0 < rot_mod < 135.0 else (rx, ry)

    if large_arc:
        mid_chord_x = (p_start[0] + p_end[0]) / 2.0
        mid_chord_y = (p_start[1] + p_end[1]) / 2.0
        sag_mag = math.hypot(p_mid[0] - mid_chord_x, p_mid[1] - mid_chord_y)
        # In MBS Arc.svelte largeArc mode: curve >= 0 => sweep=1 (CW), curve < 0 => sweep=0 (CCW).
        sign = 1 if is_cw else -1
        curve = sign * max(1, round(sag_mag))
        return ArcPath(
            start=Point2D(x=round(p_start[0]), y=round(p_start[1])),
            end=Point2D(x=round(p_end[0]), y=round(p_end[1])),
            curve=curve,
            large_arc=True,
            rx=round(eff_rx),
            ry=round(eff_ry),
        )

    curve, shift = _quad_curve_and_shift(p_start, p_end, p_mid)
    return ArcPath(
        start=Point2D(x=round(p_start[0]), y=round(p_start[1])),
        end=Point2D(x=round(p_end[0]), y=round(p_end[1])),
        curve=curve,
        shift=shift,
        large_arc=False,
        rx=round(eff_rx),
        ry=round(eff_ry),
    )


def _curved_connector_arc(
    shape_elem: XmlElement,
    layout: BoundingBox,
    *,
    group_transform: GroupTransform | None = None,
) -> ArcPath | None:
    """Extract an `ArcPath` approximation for OOXML `curvedConnector3` connectors."""
    prst_geom = find(shape_elem, "p:spPr/a:prstGeom")
    if prst_geom is None or prst_geom.get("prst") != "curvedConnector3":
        return None
    lw = float(layout.width)
    lh = float(layout.height)
    flip_h, flip_v = _resolve_effective_flips(shape_elem, group_transform)
    p_start = _transform_box_point(0.0, 0.0, layout, flip_h=flip_h, flip_v=flip_v)
    p_end = _transform_box_point(lw, lh, layout, flip_h=flip_h, flip_v=flip_v)
    av = _parse_av_lst(prst_geom)
    # adj1 controls horizontal bend offset in 1/100000 of width (default 50000 = centered).
    adj1 = av.get("adj1", 50000) / 100000.0
    p_mid = _transform_box_point(lw * adj1, lh * 0.5, layout, flip_h=flip_h, flip_v=flip_v)
    curve, shift = _quad_curve_and_shift(p_start, p_end, p_mid)
    return ArcPath(
        start=Point2D(x=round(p_start[0]), y=round(p_start[1])),
        end=Point2D(x=round(p_end[0]), y=round(p_end[1])),
        curve=curve,
        shift=shift,
    )


def extract_block_arrow_geometry(
    shape_elem: XmlElement,
    layout: BoundingBox,
    *,
    group_transform: GroupTransform | None = None,
) -> BlockArrowGeometry | None:
    """Extract directional endpoints or arc path for straight and curved preset block arrows."""
    preset = get_preset_geometry(shape_elem)
    if preset not in BLOCK_ARROW_PRESETS:
        return None

    lw = float(layout.width)
    lh = float(layout.height)
    flip_h, flip_v = _resolve_effective_flips(shape_elem, group_transform)

    if preset in STRAIGHT_BLOCK_ARROWS:
        straight_specs: dict[
            str,
            tuple[BlockArrowDirection, tuple[float, float], tuple[float, float], ArrowEnds],
        ] = {
            "rightArrow": (
                "right",
                (0.0, lh / 2.0),
                (lw, lh / 2.0),
                ArrowEnds(tail_end="triangle"),
            ),
            "leftArrow": (
                "left",
                (lw, lh / 2.0),
                (0.0, lh / 2.0),
                ArrowEnds(tail_end="triangle"),
            ),
            "downArrow": (
                "down",
                (lw / 2.0, 0.0),
                (lw / 2.0, lh),
                ArrowEnds(tail_end="triangle"),
            ),
            "upArrow": (
                "up",
                (lw / 2.0, lh),
                (lw / 2.0, 0.0),
                ArrowEnds(tail_end="triangle"),
            ),
            "leftRightArrow": (
                "left-right",
                (0.0, lh / 2.0),
                (lw, lh / 2.0),
                ArrowEnds(head_end="triangle", tail_end="triangle"),
            ),
            "upDownArrow": (
                "up-down",
                (lw / 2.0, 0.0),
                (lw / 2.0, lh),
                ArrowEnds(head_end="triangle", tail_end="triangle"),
            ),
        }
        direction, local_start, local_end, arrow_ends = straight_specs[preset]
        sx, sy = _transform_box_point(
            local_start[0], local_start[1], layout, flip_h=flip_h, flip_v=flip_v
        )
        ex, ey = _transform_box_point(
            local_end[0], local_end[1], layout, flip_h=flip_h, flip_v=flip_v
        )
        return BlockArrowGeometry(
            preset=preset,
            direction=direction,
            curved=False,
            line_endpoints=LineEndpoints(
                start=Point2D(x=round(sx), y=round(sy)),
                end=Point2D(x=round(ex), y=round(ey)),
            ),
            arrow_ends=arrow_ends,
        )

    # Curved block arrows: (direction, tail_local, mid_bulge_local, head_local) in ECMA-376 box.
    curved_specs: dict[
        str,
        tuple[BlockArrowDirection, tuple[float, float], tuple[float, float], tuple[float, float]],
    ] = {
        "curvedRightArrow": ("right", (lw, 0.0), (0.0, lh / 2.0), (lw, lh)),
        "curvedLeftArrow": ("left", (0.0, 0.0), (lw, lh / 2.0), (0.0, lh)),
        "curvedUpArrow": ("up", (lw, 0.0), (lw / 2.0, lh), (0.0, 0.0)),
        "curvedDownArrow": ("down", (lw, lh), (lw / 2.0, 0.0), (0.0, lh)),
    }
    direction, local_start, local_bulge, local_end = curved_specs[preset]
    p_start = _transform_box_point(
        local_start[0], local_start[1], layout, flip_h=flip_h, flip_v=flip_v
    )
    p_bulge = _transform_box_point(
        local_bulge[0], local_bulge[1], layout, flip_h=flip_h, flip_v=flip_v
    )
    p_end = _transform_box_point(local_end[0], local_end[1], layout, flip_h=flip_h, flip_v=flip_v)
    curve, shift = _quad_curve_and_shift(p_start, p_end, p_bulge)

    return BlockArrowGeometry(
        preset=preset,
        direction=direction,
        curved=True,
        arc_path=ArcPath(
            start=Point2D(x=round(p_start[0]), y=round(p_start[1])),
            end=Point2D(x=round(p_end[0]), y=round(p_end[1])),
            curve=curve,
            shift=shift,
        ),
        arrow_ends=ArrowEnds(tail_end="triangle"),
    )


def extract_arc_path(
    shape_elem: XmlElement,
    layout: BoundingBox,
    *,
    group_transform: GroupTransform | None = None,
) -> ArcPath | None:
    """Unified arc extractor for custGeom, preset arc, curved arrows, and curved connectors."""
    preset = get_preset_geometry(shape_elem)
    if preset == "arc":
        return extract_arc_path_from_preset_arc(
            shape_elem,
            layout,
            group_transform=group_transform,
        )
    if preset in CURVED_BLOCK_ARROWS:
        block = extract_block_arrow_geometry(shape_elem, layout, group_transform=group_transform)
        return block.arc_path if block is not None else None
    if preset == "curvedConnector3":
        return _curved_connector_arc(shape_elem, layout, group_transform=group_transform)
    return extract_arc_path_from_cust_geom(
        shape_elem,
        layout,
        group_transform=group_transform,
    )
