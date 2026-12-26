"""Pure lxml PowerPoint table (p:graphicFrame / a:tbl) parser with group transforms."""

from __future__ import annotations

from collections.abc import Callable, Mapping

from hsu_extractor.domain.document import TARGET_CANVAS_HEIGHT, TARGET_CANVAS_WIDTH
from hsu_extractor.domain.elements import TableCell, TableData, TableElement
from hsu_extractor.domain.geometry import BoundingBox
from hsu_extractor.domain.styles import CellBorders, FontSpec, StrokeSpec, VerticalAlign
from hsu_extractor.pptx.namespaces import (
    XmlElement,
    find,
    findall,
    get_cnvpr,
    get_shape_id,
    get_shape_name,
    local_name,
)
from hsu_extractor.pptx.text import (
    extract_color_from_solid_fill,
    extract_font_from_txbody,
    extract_text_and_markup_from_txbody,
    postprocess_text_and_font,
)

# EMU to pixels conversion at 96 DPI.
EMU_PER_PIXEL = 9525

# Affine transform mapping local child EMU coordinates to slide-absolute EMU coordinates:
# (off_x_emu, off_y_emu, sx, sy)
GroupTransform = tuple[float, float, float, float]
LayoutResolver = Callable[[XmlElement, str | None], BoundingBox | None]

IDENTITY_GROUP_TRANSFORM: GroupTransform = (0.0, 0.0, 1.0, 1.0)

_CELL_ANCHOR_MAP: dict[str, VerticalAlign] = {
    "t": "top",
    "ctr": "middle",
    "b": "bottom",
}

_BORDER_SIDE_MAP: tuple[tuple[str, str], ...] = (
    ("lnL", "left"),
    ("lnR", "right"),
    ("lnT", "top"),
    ("lnB", "bottom"),
)

_DASH_MAP: dict[str, str] = {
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


def emu_to_px_rounded(emu: int | float) -> int:
    """Convert EMU to rounded pixels at 96 DPI."""
    return round(emu / EMU_PER_PIXEL)


def get_canvas_transform(
    slide_width: float | None,
    slide_height: float | None = None,
) -> tuple[float, float, float]:
    """Compute uniform-fit (contain) transform (scale, offset_x, offset_y) to 960x540 canvas."""
    if not slide_width:
        return (1.0, 0.0, 0.0)
    if not slide_height:
        return (TARGET_CANVAS_WIDTH / slide_width, 0.0, 0.0)
    sx = TARGET_CANVAS_WIDTH / slide_width
    sy = TARGET_CANVAS_HEIGHT / slide_height
    scale = min(sx, sy)
    offset_x = (TARGET_CANVAS_WIDTH - slide_width * scale) / 2.0
    offset_y = (TARGET_CANVAS_HEIGHT - slide_height * scale) / 2.0
    return (scale, offset_x, offset_y)


def _read_group_xfrm_emu(xfrm: XmlElement) -> tuple[int, int, int, int, int, int, int, int]:
    """Read off, ext, chOff, and chExt EMU values from a group a:xfrm element."""
    off = find(xfrm, "a:off")
    ext = find(xfrm, "a:ext")
    ch_off = find(xfrm, "a:chOff")
    ch_ext = find(xfrm, "a:chExt")

    off_x = int(off.get("x", "0")) if off is not None else 0
    off_y = int(off.get("y", "0")) if off is not None else 0
    ext_cx = int(ext.get("cx", "0")) if ext is not None else 0
    ext_cy = int(ext.get("cy", "0")) if ext is not None else 0
    ch_off_x = int(ch_off.get("x", "0")) if ch_off is not None else 0
    ch_off_y = int(ch_off.get("y", "0")) if ch_off is not None else 0
    ch_ext_cx = int(ch_ext.get("cx", "0")) if ch_ext is not None else 0
    ch_ext_cy = int(ch_ext.get("cy", "0")) if ch_ext is not None else 0
    return (off_x, off_y, ext_cx, ext_cy, ch_off_x, ch_off_y, ch_ext_cx, ch_ext_cy)


def get_enclosing_group_id(elem: XmlElement) -> str | None:
    """Return the shape ID of the nearest enclosing p:grpSp ancestor, or None."""
    parent = elem.getparent()
    while parent is not None:
        if local_name(parent) == "grpSp":
            return get_shape_id(parent)
        parent = parent.getparent()
    return None


def compute_ancestor_group_transform(elem: XmlElement) -> GroupTransform:
    """Compose enclosing p:grpSp affine transforms from outermost to innermost ancestor."""
    ancestors: list[XmlElement] = []
    parent = elem.getparent()
    while parent is not None:
        if local_name(parent) == "grpSp":
            ancestors.append(parent)
        parent = parent.getparent()

    if not ancestors:
        return IDENTITY_GROUP_TRANSFORM

    off_x, off_y, sx, sy = IDENTITY_GROUP_TRANSFORM
    for grp in reversed(ancestors):
        grp_sp_pr = find(grp, "p:grpSpPr")
        xfrm = find(grp_sp_pr, "a:xfrm") if grp_sp_pr is not None else None
        if xfrm is None:
            continue
        g_off_x, g_off_y, g_ext_cx, g_ext_cy, ch_off_x, ch_off_y, ch_ext_cx, ch_ext_cy = (
            _read_group_xfrm_emu(xfrm)
        )
        if not ch_ext_cx:
            ch_ext_cx = g_ext_cx if g_ext_cx else 1
        if not ch_ext_cy:
            ch_ext_cy = g_ext_cy if g_ext_cy else 1

        local_sx = g_ext_cx / ch_ext_cx if ch_ext_cx else 1.0
        local_sy = g_ext_cy / ch_ext_cy if ch_ext_cy else 1.0
        local_off_x = g_off_x - ch_off_x * local_sx
        local_off_y = g_off_y - ch_off_y * local_sy

        off_x = off_x + sx * local_off_x
        off_y = off_y + sy * local_off_y
        sx = sx * local_sx
        sy = sy * local_sy

    return (off_x, off_y, sx, sy)


def apply_group_transform_to_emu(
    x_emu: float,
    y_emu: float,
    w_emu: float,
    h_emu: float,
    group_xform: GroupTransform | None,
) -> tuple[float, float, float, float]:
    """Map local EMU coordinates through an affine group transform to slide-absolute EMU."""
    if group_xform is None:
        return (x_emu, y_emu, w_emu, h_emu)
    off_x, off_y, sx, sy = group_xform
    return (
        off_x + sx * x_emu,
        off_y + sy * y_emu,
        sx * w_emu,
        sy * h_emu,
    )


def extract_layout_from_xfrm(
    xfrm: XmlElement | None,
    *,
    slide_width: float | None = None,
    slide_height: float | None = None,
    group_xform: GroupTransform | None = None,
) -> BoundingBox | None:
    """Convert an OOXML a:xfrm or p:xfrm element into a 960x540 canvas BoundingBox."""
    if xfrm is None:
        return None
    off = find(xfrm, "a:off")
    ext = find(xfrm, "a:ext")
    if off is None or ext is None:
        return None

    x_emu = float(int(off.get("x", "0")))
    y_emu = float(int(off.get("y", "0")))
    w_emu = float(int(ext.get("cx", "0")))
    h_emu = float(int(ext.get("cy", "0")))
    rot_attr = xfrm.get("rot")
    rotation: int | float = int(rot_attr) / 60000.0 if rot_attr else 0

    x_emu, y_emu, w_emu, h_emu = apply_group_transform_to_emu(
        x_emu, y_emu, w_emu, h_emu, group_xform
    )

    x_px = x_emu / EMU_PER_PIXEL
    y_px = y_emu / EMU_PER_PIXEL
    w_px = w_emu / EMU_PER_PIXEL
    h_px = h_emu / EMU_PER_PIXEL

    if slide_width is not None:
        scale, ox, oy = get_canvas_transform(slide_width, slide_height)
        return BoundingBox(
            x=round(x_px * scale + ox),
            y=round(y_px * scale + oy),
            width=round(w_px * scale),
            height=round(h_px * scale),
            rotation=rotation,
        )

    return BoundingBox(
        x=round(x_px),
        y=round(y_px),
        width=round(w_px),
        height=round(h_px),
        rotation=rotation,
    )


def _extract_table_cell_font(
    tc: XmlElement,
    *,
    scale_factor: float = 1.0,
    theme_colors: Mapping[str, str] | None = None,
    omit_default_fonts: bool = True,
    cell_text: str | None = None,
) -> FontSpec | None:
    """Extract block-level FontSpec for a table cell from a:tcPr and a:txBody."""
    tc_pr = find(tc, "a:tcPr")
    v_align: VerticalAlign | None = None
    if tc_pr is not None:
        anchor = tc_pr.get("anchor")
        if anchor in _CELL_ANCHOR_MAP:
            v_align = _CELL_ANCHOR_MAP[anchor]

    tx_body = find(tc, "a:txBody")
    font = extract_font_from_txbody(
        tx_body,
        scale_factor=scale_factor,
        theme_colors=theme_colors,
        omit_default_fonts=omit_default_fonts,
        text_override=cell_text,
    )

    if v_align is not None:
        if font is None:
            font = FontSpec(v_align=v_align)
        else:
            font = font.model_copy(update={"v_align": v_align})

    return font


def _extract_table_cell_borders(
    tc: XmlElement,
    theme_colors: Mapping[str, str] | None = None,
) -> CellBorders | None:
    """Extract per-side CellBorders from a table cell's a:tcPr element."""
    tc_pr = find(tc, "a:tcPr")
    if tc_pr is None:
        return None

    sides: dict[str, StrokeSpec] = {}
    for tag, side_name in _BORDER_SIDE_MAP:
        ln = find(tc_pr, f"a:{tag}")
        if ln is None:
            continue
        if find(ln, "a:noFill") is not None:
            continue

        width: int | None = None
        w_attr = ln.get("w")
        if w_attr:
            width = emu_to_px_rounded(int(w_attr))

        color: str | None = None
        color_value = extract_color_from_solid_fill(
            find(ln, "a:solidFill"),
            theme_colors,
            scheme_fallback="#000000",
        )
        theme_color: str | None = None
        if color_value is not None:
            color = color_value.hex
            theme_color = color_value.theme_color

        dash: str | None = None
        prst_dash = find(ln, "a:prstDash")
        if prst_dash is not None:
            dash_val = prst_dash.get("val")
            if dash_val and dash_val != "solid":
                dash = _DASH_MAP.get(dash_val, dash_val)

        if width is not None or color is not None or dash is not None:
            sides[side_name] = StrokeSpec(
                width=width,
                color=color,
                color_value=color_value,
                theme_color=theme_color,
                dash=dash,
            )

    if not sides:
        return None
    return CellBorders(
        left=sides.get("left"),
        right=sides.get("right"),
        top=sides.get("top"),
        bottom=sides.get("bottom"),
    )


def _parse_table_cell(
    tc: XmlElement,
    *,
    scale_factor: float = 1.0,
    theme_colors: Mapping[str, str] | None = None,
    omit_default_fonts: bool = True,
) -> TableCell:
    """Parse a single OOXML a:tc table cell element into a TableCell model."""
    tx_body = find(tc, "a:txBody")
    raw_text, _ = extract_text_and_markup_from_txbody(tx_body, scripture_mode=False)

    cell_text: str | None = None
    cell_font: FontSpec | None = None
    if raw_text:
        extracted_font = _extract_table_cell_font(
            tc,
            scale_factor=scale_factor,
            theme_colors=theme_colors,
            omit_default_fonts=omit_default_fonts,
        )
        cell_text, cell_font = postprocess_text_and_font(
            raw_text,
            extracted_font,
            is_scripture=False,
        )

    tc_pr = find(tc, "a:tcPr")
    fill_color = (
        extract_color_from_solid_fill(
            find(tc_pr, "a:solidFill"),
            theme_colors,
            scheme_fallback="#000000",
        )
        if tc_pr is not None
        else None
    )
    fill_hex = fill_color.hex if fill_color is not None else None
    borders = _extract_table_cell_borders(tc, theme_colors=theme_colors)

    col_span: int | None = None
    gs = tc.get("gridSpan")
    if gs and gs.isdigit() and int(gs) > 1:
        col_span = int(gs)

    row_span: int | None = None
    rs = tc.get("rowSpan")
    if rs and rs.isdigit() and int(rs) > 1:
        row_span = int(rs)

    h_merge = tc.get("hMerge") == "1"
    v_merge = tc.get("vMerge") == "1"

    return TableCell(
        text=cell_text,
        font=cell_font,
        fill=fill_hex,
        fill_color=fill_color,
        borders=borders,
        col_span=col_span,
        row_span=row_span,
        h_merge=h_merge,
        v_merge=v_merge,
    )


def parse_table_element(
    graphic_frame: XmlElement,
    *,
    slide_width: float | None = None,
    slide_height: float | None = None,
    scale_factor: float | None = None,
    theme_colors: Mapping[str, str] | None = None,
    group_transforms: Mapping[str, GroupTransform] | None = None,
    layout_resolver: LayoutResolver | None = None,
    z_index: int | None = None,
    omit_default_fonts: bool = True,
) -> TableElement | None:
    """Parse a single p:graphicFrame containing an a:tbl into a TableElement."""
    tbl = find(graphic_frame, ".//a:tbl")
    if tbl is None:
        return None

    cnvpr = get_cnvpr(graphic_frame)
    if cnvpr is None:
        return None
    shape_id = cnvpr.get("id")
    if not shape_id:
        return None
    shape_name = get_shape_name(graphic_frame)

    # Resolve enclosing group transform (supplied map or pure-lxml ancestor traversal).
    if group_transforms is not None and shape_id in group_transforms:
        group_xform = group_transforms[shape_id]
    else:
        group_xform = compute_ancestor_group_transform(graphic_frame)

    if scale_factor is not None:
        canvas_scale = scale_factor
    elif slide_width is not None:
        canvas_scale, _, _ = get_canvas_transform(slide_width, slide_height)
    else:
        canvas_scale = 1.0

    # Resolve canvas layout via custom resolver or p:xfrm + group transform.
    if layout_resolver is not None:
        layout = layout_resolver(graphic_frame, shape_id)
    else:
        xfrm = find(graphic_frame, "p:xfrm")
        layout = extract_layout_from_xfrm(
            xfrm,
            slide_width=slide_width,
            slide_height=slide_height,
            group_xform=group_xform,
        )

    _, _, grp_sx, grp_sy = group_xform

    # Column widths (scaled by both group horizontal scale and canvas scale).
    grid = find(tbl, "a:tblGrid")
    col_widths: list[int | None] = []
    if grid is not None:
        for col in findall(grid, "a:gridCol"):
            w_attr = col.get("w")
            if w_attr:
                col_widths.append(round((int(w_attr) * grp_sx / EMU_PER_PIXEL) * canvas_scale))
            else:
                col_widths.append(None)

    # Row heights and cell matrix.
    rows = findall(tbl, "a:tr")
    row_heights: list[int | None] = []
    cells: list[list[TableCell]] = []
    font_scale = canvas_scale * min(grp_sx, grp_sy)

    for tr in rows:
        h_attr = tr.get("h")
        if h_attr:
            row_heights.append(round((int(h_attr) * grp_sy / EMU_PER_PIXEL) * canvas_scale))
        else:
            row_heights.append(None)

        row_cells = [
            _parse_table_cell(
                tc,
                scale_factor=font_scale,
                theme_colors=theme_colors,
                omit_default_fonts=omit_default_fonts,
            )
            for tc in findall(tr, "a:tc")
        ]
        cells.append(row_cells)

    group_id = get_enclosing_group_id(graphic_frame)

    return TableElement(
        shape_id=shape_id,
        shape_name=shape_name,
        z_index=z_index,
        group_id=group_id,
        layout=layout,
        table=TableData(
            rows=len(rows),
            cols=len(col_widths),
            col_widths=col_widths,
            row_heights=row_heights,
            cells=cells,
        ),
    )


def parse_tables_from_slide(
    slide_root: XmlElement,
    *,
    slide_width: float | None = None,
    slide_height: float | None = None,
    scale_factor: float | None = None,
    shape_z_indices: Mapping[str, int] | None = None,
    theme_colors: Mapping[str, str] | None = None,
    group_transforms: Mapping[str, GroupTransform] | None = None,
    layout_resolver: LayoutResolver | None = None,
    omit_default_fonts: bool = True,
) -> dict[str, TableElement]:
    """Parse all table elements (p:graphicFrame > a:tbl) on a slide XML root."""
    tables: dict[str, TableElement] = {}
    for graphic_frame in findall(slide_root, ".//p:graphicFrame"):
        sid = get_shape_id(graphic_frame)
        z_idx = shape_z_indices.get(sid) if (shape_z_indices and sid) else None
        parsed = parse_table_element(
            graphic_frame,
            slide_width=slide_width,
            slide_height=slide_height,
            scale_factor=scale_factor,
            theme_colors=theme_colors,
            group_transforms=group_transforms,
            layout_resolver=layout_resolver,
            z_index=z_idx,
            omit_default_fonts=omit_default_fonts,
        )
        if parsed is not None and parsed.shape_id is not None:
            tables[parsed.shape_id] = parsed
    return tables
