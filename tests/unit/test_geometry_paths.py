"""Unit tests for pure lxml geometry, group transforms, connectors, strokes, and arcs."""

from __future__ import annotations

import ast
import math
from pathlib import Path

import pytest
from lxml import etree

from hsu_extractor.domain.geometry import BoundingBox, Point2D
from hsu_extractor.pptx.archive import PptxArchive
from hsu_extractor.pptx.geometry import (
    EMU_PER_INCH,
    EMU_PER_PIXEL,
    PX_PER_INCH,
    GroupTransform,
    centipt_to_scaled_px,
    compute_canvas_transform,
    compute_group_membership,
    compute_group_transforms,
    compute_scale_factor,
    emu_to_px,
    emu_to_px_float,
    extract_layout_from_element,
    normalize_rotation_deg,
    pt_to_scaled_px,
    px_to_emu,
    rotate_point,
)
from hsu_extractor.pptx.namespaces import (
    A_NS,
    P_NS,
    R_NS,
    XmlElement,
    find,
    findall,
    get_shape_id,
    get_shape_name,
)
from hsu_extractor.pptx.paths import (
    calculate_line_endpoints,
    extract_arc_path,
    extract_arc_path_from_cust_geom,
    extract_arc_path_from_preset_arc,
    extract_arrow_ends,
    extract_block_arrow_geometry,
    extract_endpoint_markers,
    extract_line_endpoints,
    extract_stroke_from_shape,
    extract_svg_path_from_cust_geom,
    get_preset_geometry,
)
from hsu_extractor.pptx.theme import ThemeColorMap

XML_NS = f'xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}"'


def _xml(fragment: str) -> XmlElement:
    return etree.fromstring(fragment.encode("utf-8"))


# ---------------------------------------------------------------------------
# Architecture boundary: zero python-pptx imports in pure lxml modules
# ---------------------------------------------------------------------------


def test_pure_lxml_modules_have_zero_pptx_imports() -> None:
    """geometry.py, paths.py, and theme.py must never import python-pptx."""
    pkg_dir = Path(__file__).resolve().parents[2] / "src" / "hsu_extractor" / "pptx"
    for filename in ("geometry.py", "paths.py", "theme.py"):
        source = (pkg_dir / filename).read_text(encoding="utf-8")
        tree = ast.parse(source, filename=filename)
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    assert not alias.name.startswith("pptx"), (
                        f"Forbidden import '{alias.name}' in {filename}"
                    )
            elif isinstance(node, ast.ImportFrom):
                module = node.module or ""
                assert not module.startswith("pptx"), (
                    f"Forbidden from-import '{module}' in {filename}"
                )


# ---------------------------------------------------------------------------
# EMU / px / contain scaling & UNIFIED_FONT_SCALE
# ---------------------------------------------------------------------------


def test_emu_px_and_canvas_contain_scaling() -> None:
    """Verify exact 96 DPI EMU/px conversion and 960x540 contain scaling across aspect ratios."""
    assert EMU_PER_INCH == 914400
    assert PX_PER_INCH == 96.0
    assert EMU_PER_PIXEL == 9525
    assert emu_to_px(None) is None
    assert emu_to_px(914400) == 96
    assert px_to_emu(96) == 914400
    assert math.isclose(emu_to_px_float(9525 * 10), 10.0)

    # 16:9 widescreen (1536x864) -> scale 0.625, zero offsets
    c169 = compute_canvas_transform(14630400, 8229600)
    assert c169.source_width_px == 1536
    assert c169.source_height_px == 864
    assert c169.source_dimensions.width == 1536
    assert c169.source_dimensions.height == 864
    assert c169.target_dimensions.width == 960
    assert c169.target_dimensions.height == 540
    assert math.isclose(c169.scale, 0.625)
    assert c169.offset_x == 0.0
    assert c169.offset_y == 0.0
    assert math.isclose(compute_scale_factor(14630400, 8229600), 0.625)

    # 14:9 slide (1344x864, e.g. 14-Exodus.pptx) -> pillarboxed with offset_x = 60
    c149 = compute_canvas_transform(12801600, 8229600)
    assert math.isclose(c149.scale, 0.625)
    assert math.isclose(c149.offset_x, 60.0)
    assert c149.offset_y == 0.0
    assert c149.map_point(0.0, 0.0) == Point2D(x=60, y=0)
    assert c149.map_point(1344.0, 864.0) == Point2D(x=900, y=540)

    # 4:3 slide (960x720) -> scale 0.75, pillarboxed with offset_x = 120
    c43 = compute_canvas_transform(9144000, 6858000)
    assert math.isclose(c43.scale, 0.75)
    assert math.isclose(c43.offset_x, 120.0)
    assert c43.offset_y == 0.0

    # Degenerate zero dimensions safely default to identity
    c0 = compute_canvas_transform(0, 0)
    assert c0.scale == 1.0


def test_unified_font_scale_eliminates_1333_drift() -> None:
    """Category UNIFIED_FONT_SCALE: exact 96/72 * scale_factor without 1.333 drift."""
    assert pt_to_scaled_px(44, 0.625) == 36.7
    assert pt_to_scaled_px(28, 0.625) == 23.3
    assert pt_to_scaled_px(20, 0.625) == 16.7
    assert pt_to_scaled_px(18, 0.625) == 15.0
    assert pt_to_scaled_px(300, 1.0) == 400.0  # 1.333 would yield 399.9
    assert centipt_to_scaled_px(2400, 0.625) == 20.0
    assert compute_canvas_transform(14630400, 8229600).scale_pt(36) == 30.0


def test_rotation_normalization_and_point_rotation() -> None:
    """Verify OOXML 60000th-degree rotation normalization and clockwise screen rotation."""
    assert normalize_rotation_deg(0) == 0
    assert normalize_rotation_deg(None) == 0
    assert normalize_rotation_deg(21600000) == 0
    assert normalize_rotation_deg(5400000) == 90.0
    assert math.isclose(float(normalize_rotation_deg(-5400000)), 270.0)
    rx, ry = rotate_point(10.0, 0.0, 0.0, 0.0, 90.0)
    assert math.isclose(rx, 0.0, abs_tol=1e-9)
    assert math.isclose(ry, 10.0, abs_tol=1e-9)


# ---------------------------------------------------------------------------
# GROUP_TABLE_TRANSFORM: nested p:grpSp affine math for shapes & tables
# ---------------------------------------------------------------------------


def test_group_transforms_apply_to_nested_shapes_pictures_and_tables() -> None:
    """Category GROUP_TABLE_TRANSFORM: nested groups transform shapes, pics, and tables."""
    slide_root = _xml(
        f"""
        <p:sld {XML_NS}>
          <p:cSld>
            <p:spTree>
              <p:grpSp>
                <p:nvGrpSpPr><p:cNvPr id="10" name="OuterGroup"/></p:nvGrpSpPr>
                <p:grpSpPr>
                  <a:xfrm>
                    <a:off x="{px_to_emu(100)}" y="{px_to_emu(50)}"/>
                    <a:ext cx="{px_to_emu(400)}" cy="{px_to_emu(200)}"/>
                    <a:chOff x="{px_to_emu(0)}" y="{px_to_emu(0)}"/>
                    <a:chExt cx="{px_to_emu(200)}" cy="{px_to_emu(100)}"/>
                  </a:xfrm>
                </p:grpSpPr>
                <p:grpSp>
                  <p:nvGrpSpPr><p:cNvPr id="11" name="InnerGroup"/></p:nvGrpSpPr>
                  <p:grpSpPr>
                    <a:xfrm>
                      <a:off x="{px_to_emu(20)}" y="{px_to_emu(10)}"/>
                      <a:ext cx="{px_to_emu(100)}" cy="{px_to_emu(50)}"/>
                      <a:chOff x="{px_to_emu(10)}" y="{px_to_emu(5)}"/>
                      <a:chExt cx="{px_to_emu(100)}" cy="{px_to_emu(50)}"/>
                    </a:xfrm>
                  </p:grpSpPr>
                  <p:graphicFrame>
                    <p:nvGraphicFramePr><p:cNvPr id="12" name="Grouped Table"/></p:nvGraphicFramePr>
                    <p:xfrm>
                      <a:off x="{px_to_emu(20)}" y="{px_to_emu(15)}"/>
                      <a:ext cx="{px_to_emu(50)}" cy="{px_to_emu(20)}"/>
                    </p:xfrm>
                    <a:graphic><a:graphicData><a:tbl/></a:graphicData></a:graphic>
                  </p:graphicFrame>
                  <p:pic>
                    <p:nvPicPr><p:cNvPr id="13" name="Grouped Pic"/></p:nvPicPr>
                    <p:spPr>
                      <a:xfrm>
                        <a:off x="{px_to_emu(10)}" y="{px_to_emu(5)}"/>
                        <a:ext cx="{px_to_emu(40)}" cy="{px_to_emu(25)}"/>
                      </a:xfrm>
                    </p:spPr>
                  </p:pic>
                </p:grpSp>
              </p:grpSp>
            </p:spTree>
          </p:cSld>
        </p:sld>
        """
    )

    canvas = compute_canvas_transform(px_to_emu(960), px_to_emu(540))
    transforms = compute_group_transforms(slide_root)
    membership = compute_group_membership(slide_root)

    assert transforms["10"].is_identity
    assert membership == {"11": "10", "12": "11", "13": "11"}

    # Inner table: local (20,15,50,20) -> InnerGroup (+10,+5,1x) = (30,20,50,20)
    # -> OuterGroup (off=100,50, 2x scale) = (100 + 60, 50 + 40, 100, 40) = (160, 90, 100, 40)
    gf = find(slide_root, ".//p:graphicFrame")
    assert gf is not None
    tbl_box = extract_layout_from_element(gf, canvas, group_transform=transforms["12"])
    assert tbl_box == BoundingBox(x=160, y=90, width=100, height=40, rotation=0)

    # Inner picture: local (10,5,40,25) -> InnerGroup = (20,10,40,25) -> OuterGroup = (140,70,80,50)
    pic = find(slide_root, ".//p:pic")
    assert pic is not None
    pic_box = extract_layout_from_element(pic, canvas, group_transform=transforms["13"])
    assert pic_box == BoundingBox(x=140, y=70, width=80, height=50, rotation=0)


def test_group_transform_with_flip_and_rotation() -> None:
    """GroupTransform accurately handles group flipH, flipV, and rotation."""
    xfrm_flip = _xml(
        f"""
        <a:xfrm {XML_NS} flipH="1">
          <a:off x="{px_to_emu(100)}" y="{px_to_emu(100)}"/>
          <a:ext cx="{px_to_emu(200)}" cy="{px_to_emu(100)}"/>
          <a:chOff x="{px_to_emu(0)}" y="{px_to_emu(0)}"/>
          <a:chExt cx="{px_to_emu(200)}" cy="{px_to_emu(100)}"/>
        </a:xfrm>
        """
    )
    gt_flip = GroupTransform.from_group_xfrm(xfrm_flip)
    # Child at x=[10, 30] in [0, 200] mirrors to [170, 190] -> shifted by +100 => [270, 290]
    ax, ay, aw, ah, rot = gt_flip.apply_emu_box(
        px_to_emu(10), px_to_emu(20), px_to_emu(20), px_to_emu(30), rotation_deg=30.0
    )
    assert emu_to_px(ax) == 270
    assert emu_to_px(ay) == 120
    assert emu_to_px(aw) == 20
    assert emu_to_px(ah) == 30
    assert math.isclose(float(rot), 330.0)
    assert gt_flip.apply_flips(False, True) == (True, True)

    xfrm_rot = _xml(
        f"""
        <a:xfrm {XML_NS} rot="5400000">
          <a:off x="{px_to_emu(0)}" y="{px_to_emu(0)}"/>
          <a:ext cx="{px_to_emu(100)}" cy="{px_to_emu(100)}"/>
          <a:chOff x="{px_to_emu(0)}" y="{px_to_emu(0)}"/>
          <a:chExt cx="{px_to_emu(100)}" cy="{px_to_emu(100)}"/>
        </a:xfrm>
        """
    )
    gt_rot = GroupTransform.from_group_xfrm(xfrm_rot)
    # Point at top-center (50, 0) rotated 90 deg CW around (50, 50) -> (100, 50)
    rx, ry = gt_rot.apply_point(px_to_emu(50), px_to_emu(0))
    assert emu_to_px(rx) == 100
    assert emu_to_px(ry) == 50

    # Identity fallback for None xfrm and vertical flip
    assert GroupTransform.from_group_xfrm(None).is_identity
    xfrm_fv = _xml(
        f"""
        <a:xfrm {XML_NS} flipV="1">
          <a:off x="{px_to_emu(0)}" y="{px_to_emu(0)}"/>
          <a:ext cx="{px_to_emu(100)}" cy="{px_to_emu(100)}"/>
          <a:chOff x="{px_to_emu(0)}" y="{px_to_emu(0)}"/>
          <a:chExt cx="{px_to_emu(100)}" cy="{px_to_emu(100)}"/>
        </a:xfrm>
        """
    )
    gt_fv = GroupTransform.from_group_xfrm(xfrm_fv)
    _, ay_fv, _, _, _ = gt_fv.apply_emu_box(
        px_to_emu(10), px_to_emu(10), px_to_emu(20), px_to_emu(20)
    )
    assert emu_to_px(ay_fv) == 70

    # Unscaled layout extraction (canvas=None) and missing xfrm
    sp_no_canvas = _xml(
        f"""
        <p:grpSp {XML_NS}>
          <p:nvGrpSpPr><p:cNvPr id="77" name="G"/></p:nvGrpSpPr>
          <p:grpSpPr>
            <a:xfrm>
              <a:off x="{px_to_emu(10)}" y="{px_to_emu(20)}"/>
              <a:ext cx="{px_to_emu(30)}" cy="{px_to_emu(40)}"/>
            </a:xfrm>
          </p:grpSpPr>
        </p:grpSp>
        """
    )
    assert extract_layout_from_element(sp_no_canvas) == BoundingBox(
        x=10, y=20, width=30, height=40, rotation=0
    )
    assert extract_layout_from_element(_xml(f"<p:sp {XML_NS}/>")) is None


# ---------------------------------------------------------------------------
# DIAGONAL_CONNECTOR_ENDPOINTS & DROP_DEAD_UNSCALED_PATH
# ---------------------------------------------------------------------------


def test_diagonal_and_straight_connector_endpoints() -> None:
    """Category DIAGONAL_CONNECTOR_ENDPOINTS: corner-to-corner endpoints with flips & rotation."""
    # Diagonal down-right (no flips)
    box = BoundingBox(x=100, y=200, width=80, height=40, rotation=0)
    ep = calculate_line_endpoints(box)
    assert ep.start == Point2D(x=100, y=200)
    assert ep.end == Point2D(x=180, y=240)

    # Diagonal up-right (flipV=True)
    ep_fv = calculate_line_endpoints(box, flip_v=True)
    assert ep_fv.start == Point2D(x=100, y=240)
    assert ep_fv.end == Point2D(x=180, y=200)

    # Diagonal down-left (flipH=True)
    ep_fh = calculate_line_endpoints(box, flip_h=True)
    assert ep_fh.start == Point2D(x=180, y=200)
    assert ep_fh.end == Point2D(x=100, y=240)

    # Diagonal up-left (flipH=True, flipV=True)
    ep_both = calculate_line_endpoints(box, flip_h=True, flip_v=True)
    assert ep_both.start == Point2D(x=180, y=240)
    assert ep_both.end == Point2D(x=100, y=200)

    # Pure horizontal line (width > 0, height = 0)
    horiz = BoundingBox(x=359, y=188, width=241, height=0, rotation=0)
    ep_h = calculate_line_endpoints(horiz)
    assert ep_h.start == Point2D(x=359, y=188)
    assert ep_h.end == Point2D(x=600, y=188)

    # Pure vertical line (width = 0, height > 0) with flipH=True and flipV=True points UP
    vert = BoundingBox(x=533, y=177, width=0, height=126, rotation=0)
    ep_v = calculate_line_endpoints(vert, flip_h=True, flip_v=True)
    assert ep_v.start == Point2D(x=533, y=303)
    assert ep_v.end == Point2D(x=533, y=177)

    # Vertical line flipped vertically then rotated 90 deg CW -> left-to-right horizontal
    rot90 = BoundingBox(x=460, y=60, width=0, height=400, rotation=90.0)
    ep_r = calculate_line_endpoints(rot90, flip_v=True)
    assert ep_r.start == Point2D(x=260, y=260)
    assert ep_r.end == Point2D(x=660, y=260)


def test_stroke_arrow_ends_and_circle_markers() -> None:
    """Verify a:ln stroke width, color, dash, linecap, linejoin, ArrowEnds, and oval markers."""
    theme = ThemeColorMap.from_mapping({"accent1": "#0000CC"})
    cxn = _xml(
        f"""
        <p:cxnSp {XML_NS}>
          <p:nvCxnSpPr><p:cNvPr id="5" name="Connector 5"/></p:nvCxnSpPr>
          <p:spPr>
            <a:xfrm flipH="1" flipV="1">
              <a:off x="{px_to_emu(100)}" y="{px_to_emu(200)}"/>
              <a:ext cx="{px_to_emu(200)}" cy="{px_to_emu(50)}"/>
            </a:xfrm>
            <a:prstGeom prst="straightConnector1"/>
            <a:ln w="{px_to_emu(6)}" cap="rnd">
              <a:solidFill><a:schemeClr val="accent1"/></a:solidFill>
              <a:prstDash val="sysDash"/>
              <a:round/>
              <a:headEnd type="oval" w="sm" len="sm"/>
              <a:tailEnd type="stealth" w="lg" len="lg"/>
            </a:ln>
          </p:spPr>
        </p:cxnSp>
        """
    )

    assert get_preset_geometry(cxn) == "straightConnector1"
    stroke = extract_stroke_from_shape(cxn, theme)
    assert stroke is not None
    assert stroke.width == 6
    assert stroke.color == "#0000CC"
    assert stroke.dash == "sysDash"
    assert stroke.linecap == "round"
    assert stroke.linejoin == "round"

    ends = extract_arrow_ends(cxn)
    assert ends is not None
    assert ends.head_end == "oval"
    assert ends.tail_end == "stealth"
    assert ends.head_size == 4

    start_m, end_m = extract_endpoint_markers(cxn, stroke=stroke)
    assert start_m is not None
    assert start_m.radius == 6
    assert start_m.fill == "#0000CC"
    assert end_m is None

    box = BoundingBox(x=100, y=200, width=200, height=50)
    le = extract_line_endpoints(cxn, box)
    assert le is not None
    assert le.start == Point2D(x=300, y=250)
    assert le.end == Point2D(x=100, y=200)

    # Test noFill, bevel/miter joins, flat/sq caps, solid dash, and small arrowheads
    sp_nofill = _xml(
        f"""
        <p:sp {XML_NS}>
          <p:nvSpPr><p:cNvPr id="6" name="Box"/></p:nvSpPr>
          <p:spPr>
            <a:ln w="{px_to_emu(2)}" cap="flat">
              <a:noFill/>
              <a:prstDash val="solid"/>
              <a:bevel/>
              <a:headEnd type="triangle" w="sm" len="sm"/>
            </a:ln>
          </p:spPr>
        </p:sp>
        """
    )
    assert extract_stroke_from_shape(sp_nofill, theme, ignore_no_fill=True) is None
    st_inc = extract_stroke_from_shape(sp_nofill, theme, ignore_no_fill=False)
    assert st_inc is not None
    assert st_inc.width == 2
    assert st_inc.dash is None
    assert st_inc.linecap == "butt"
    assert st_inc.linejoin == "bevel"
    ends_sm = extract_arrow_ends(sp_nofill)
    assert ends_sm is not None
    assert ends_sm.head_end == "triangle"
    assert ends_sm.head_size == 2

    sp_miter = _xml(
        f"""
        <p:sp {XML_NS}>
          <p:spPr>
            <a:ln cap="sq">
              <a:solidFill><a:srgbClr val="112233"/></a:solidFill>
              <a:miter/>
            </a:ln>
          </p:spPr>
        </p:sp>
        """
    )
    st_m = extract_stroke_from_shape(sp_miter)
    assert st_m is not None
    assert st_m.color == "#112233"
    assert st_m.linecap == "square"
    assert st_m.linejoin == "miter"

    # Ghost borderless line (width/join with no color, theme_color, or dash) returns None
    sp_ghost_line = _xml(
        f"""
        <p:sp {XML_NS}>
          <p:spPr><a:ln w="9525"><a:miter lim="800000"/></a:ln></p:spPr>
        </p:sp>
        """
    )
    assert extract_stroke_from_shape(sp_ghost_line) is None


# ---------------------------------------------------------------------------
# ARC_AND_BLOCK_ARROW_GEOM: cubic-bezier arcs, preset arc, and block arrows
# ---------------------------------------------------------------------------


def test_cubic_bezier_arc_sagitta_and_mbs_sign_convention() -> None:
    """Category ARC_AND_BLOCK_ARROW_GEOM: exact sagitta * 2 matching MBS Arc.svelte sign."""
    # Upward-bowing arch in box (100, 100, 200, 50):
    # start=(0, 21600) [bottom-left] -> apex=(10800, 0) [top-center] -> end=(21600, 21600)
    arch_xml = f"""
        <p:sp {XML_NS}>
          <p:nvSpPr><p:cNvPr id="20" name="Arc 20"/></p:nvSpPr>
          <p:spPr>
            <a:xfrm {{xfrm_attrs}}>
              <a:off x="0" y="0"/><a:ext cx="100" cy="100"/>
            </a:xfrm>
            <a:custGeom>
              <a:pathLst>
                <a:path w="21600" h="21600" fill="none">
                  <a:moveTo><a:pt x="0" y="21600"/></a:moveTo>
                  <a:cubicBezTo>
                    <a:pt x="0" y="9670"/>
                    <a:pt x="4835" y="0"/>
                    <a:pt x="10800" y="0"/>
                  </a:cubicBezTo>
                  <a:cubicBezTo>
                    <a:pt x="16765" y="0"/>
                    <a:pt x="21600" y="9670"/>
                    <a:pt x="21600" y="21600"/>
                  </a:cubicBezTo>
                </a:path>
              </a:pathLst>
            </a:custGeom>
          </p:spPr>
        </p:sp>
    """
    box = BoundingBox(x=100, y=100, width=200, height=50)

    # 1. Left-to-right curving UP: chord goes +X, perp is +Y (down), apex is -50px (up)
    #    sagitta = -50 -> MBS curve = 2 * (-50) = -100
    sp_lr_up = _xml(arch_xml.format(xfrm_attrs=""))
    arc_lr_up = extract_arc_path_from_cust_geom(sp_lr_up, box)
    assert arc_lr_up is not None
    assert arc_lr_up.start == Point2D(x=100, y=150)
    assert arc_lr_up.end == Point2D(x=300, y=150)
    assert arc_lr_up.curve == -100
    assert arc_lr_up.shift is None

    # 2. Right-to-left curving UP (flipH=1): chord goes -X, perp is -Y (up), apex is -50px (up)
    #    sagitta = +50 -> MBS curve = +100
    sp_rl_up = _xml(arch_xml.format(xfrm_attrs='flipH="1"'))
    arc_rl_up = extract_arc_path_from_cust_geom(sp_rl_up, box)
    assert arc_rl_up is not None
    assert arc_rl_up.start == Point2D(x=300, y=150)
    assert arc_rl_up.end == Point2D(x=100, y=150)
    assert arc_rl_up.curve == 100

    # 3. Left-to-right curving DOWN (flipV=1): chord goes +X, perp is +Y (down), apex is +50px
    #    sagitta = +50 -> MBS curve = +100
    sp_lr_down = _xml(arch_xml.format(xfrm_attrs='flipV="1"'))
    arc_lr_down = extract_arc_path_from_cust_geom(sp_lr_down, box)
    assert arc_lr_down is not None
    assert arc_lr_down.curve == 100

    # 4. Right-to-left curving DOWN (flipH=1, flipV=1): MBS curve = -100
    sp_rl_down = _xml(arch_xml.format(xfrm_attrs='flipH="1" flipV="1"'))
    arc_rl_down = extract_arc_path_from_cust_geom(sp_rl_down, box)
    assert arc_rl_down is not None
    assert arc_rl_down.curve == -100

    # SVG path serialization also works cleanly
    svg_d = extract_svg_path_from_cust_geom(sp_lr_up, box)
    assert svg_d is not None
    assert svg_d.startswith("M 0,50 C ")

    # quadBezTo + lnTo + closed filled silhouette returns None for arc_path but emits SVG path
    sp_closed = _xml(
        f"""
        <p:sp {XML_NS}>
          <p:nvSpPr><p:cNvPr id="21" name="Silhouette"/></p:nvSpPr>
          <p:spPr>
            <a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm>
            <a:custGeom>
              <a:pathLst>
                <a:path w="100" h="100">
                  <a:moveTo><a:pt x="50" y="0"/></a:moveTo>
                  <a:quadBezTo><a:pt x="100" y="50"/><a:pt x="50" y="100"/></a:quadBezTo>
                  <a:lnTo><a:pt x="50" y="0"/></a:lnTo>
                  <a:close/>
                </a:path>
              </a:pathLst>
            </a:custGeom>
          </p:spPr>
        </p:sp>
        """
    )
    assert extract_arc_path_from_cust_geom(sp_closed, box) is None
    closed_d = extract_svg_path_from_cust_geom(sp_closed, box)
    assert closed_d is not None
    assert "Q " in closed_d and "L " in closed_d and closed_d.endswith("Z")


def test_preset_arc_small_and_large_loop() -> None:
    """Category ARC_AND_BLOCK_ARROW_GEOM: prst='arc' handles small arcs and >180 deg loops."""
    # Large clockwise loop (>180 deg): adj1=214 deg, adj2=149 deg -> sweep ~295 deg
    sp_large = _xml(
        f"""
        <p:sp {XML_NS}>
          <p:nvSpPr><p:cNvPr id="98" name="Arc 98"/></p:nvSpPr>
          <p:spPr>
            <a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm>
            <a:prstGeom prst="arc">
              <a:avLst>
                <a:gd name="adj1" fmla="val 12849340"/>
                <a:gd name="adj2" fmla="val 8934606"/>
              </a:avLst>
            </a:prstGeom>
          </p:spPr>
        </p:sp>
        """
    )
    box = BoundingBox(x=137, y=336, width=64, height=114)
    arc = extract_arc_path_from_preset_arc(sp_large, box)
    assert arc is not None
    assert arc.large_arc is True
    assert arc.rx == 32
    assert arc.ry == 57
    assert arc.curve > 0  # CW sweep in MBS largeArc mode requires curve >= 0
    assert arc.start.y < arc.end.y  # upper-left to lower-left clockwise around right side

    # Small quarter-circle arc (default adj1=270 deg -> adj2=0 deg, 90 deg sweep)
    sp_small = _xml(
        f"""
        <p:sp {XML_NS}>
          <p:nvSpPr><p:cNvPr id="99" name="Arc Small"/></p:nvSpPr>
          <p:spPr>
            <a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm>
            <a:prstGeom prst="arc"/>
          </p:spPr>
        </p:sp>
        """
    )
    sq_box = BoundingBox(x=0, y=0, width=100, height=100)
    small_arc = extract_arc_path(sp_small, sq_box)
    assert small_arc is not None
    assert small_arc.large_arc is False
    assert small_arc.start == Point2D(x=50, y=0)
    assert small_arc.end == Point2D(x=100, y=50)
    assert small_arc.curve < 0  # bows up-right (left of chord from top to right)

    # Flipped large arc (flipH=1 -> CCW negative curve) + 90 deg rotation swaps rx/ry
    sp_large_flip = _xml(
        f"""
        <p:sp {XML_NS}>
          <p:nvSpPr><p:cNvPr id="100" name="Arc Flipped"/></p:nvSpPr>
          <p:spPr>
            <a:xfrm flipH="1" rot="5400000"><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm>
            <a:prstGeom prst="arc">
              <a:avLst>
                <a:gd name="adj1" fmla="val 12849340"/>
                <a:gd name="adj2" fmla="val 8934606"/>
              </a:avLst>
            </a:prstGeom>
          </p:spPr>
        </p:sp>
        """
    )
    rot_box = BoundingBox(x=137, y=336, width=64, height=114, rotation=90.0)
    arc_flip = extract_arc_path_from_preset_arc(sp_large_flip, rot_box)
    assert arc_flip is not None
    assert arc_flip.large_arc is True
    assert arc_flip.curve < 0
    assert arc_flip.rx == 57
    assert arc_flip.ry == 32


def test_preset_block_arrows_straight_and_curved() -> None:
    """Category ARC_AND_BLOCK_ARROW_GEOM: straight & curved preset block arrows with rotation."""
    for prst, expected_dir, expected_start, expected_end in [
        ("upArrow", "up", Point2D(x=120, y=300), Point2D(x=120, y=100)),
        ("downArrow", "down", Point2D(x=120, y=100), Point2D(x=120, y=300)),
        ("rightArrow", "right", Point2D(x=100, y=200), Point2D(x=140, y=200)),
        ("leftArrow", "left", Point2D(x=140, y=200), Point2D(x=100, y=200)),
    ]:
        sp = _xml(
            f"""
            <p:sp {XML_NS}>
              <p:nvSpPr><p:cNvPr id="1" name="{prst}"/></p:nvSpPr>
              <p:spPr>
                <a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm>
                <a:prstGeom prst="{prst}"/>
              </p:spPr>
            </p:sp>
            """
        )
        box = BoundingBox(x=100, y=100, width=40, height=200)
        geom = extract_block_arrow_geometry(sp, box)
        assert geom is not None
        assert geom.direction == expected_dir
        assert geom.curved is False
        assert geom.line_endpoints is not None
        assert geom.line_endpoints.start == expected_start
        assert geom.line_endpoints.end == expected_end
        assert geom.arrow_ends is not None
        assert geom.arrow_ends.tail_end == "triangle"

    # Rotated downArrow (180 deg) points UP
    sp_rot = _xml(
        f"""
        <p:sp {XML_NS}>
          <p:nvSpPr><p:cNvPr id="2" name="Down Arrow 47"/></p:nvSpPr>
          <p:spPr>
            <a:xfrm rot="10800000"><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm>
            <a:prstGeom prst="downArrow"/>
          </p:spPr>
        </p:sp>
        """
    )
    box_rot = BoundingBox(x=708, y=155, width=28, height=119, rotation=180.0)
    rot_geom = extract_block_arrow_geometry(sp_rot, box_rot)
    assert rot_geom is not None and rot_geom.line_endpoints is not None
    assert rot_geom.line_endpoints.start == Point2D(x=722, y=274)
    assert rot_geom.line_endpoints.end == Point2D(x=722, y=155)

    # Curved Up Arrow rotated +87.2 deg CW (matching 12-Jacobs_Name.pptx Arrow 38)
    sp_curved = _xml(
        f"""
        <p:sp {XML_NS}>
          <p:nvSpPr><p:cNvPr id="39" name="Curved Up Arrow 38"/></p:nvSpPr>
          <p:spPr>
            <a:xfrm rot="5232048"><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm>
            <a:prstGeom prst="curvedUpArrow"/>
          </p:spPr>
        </p:sp>
        """
    )
    curved_box = BoundingBox(x=442, y=182, width=118, height=72, rotation=87.2)
    c_geom = extract_block_arrow_geometry(sp_curved, curved_box)
    assert c_geom is not None
    assert c_geom.curved is True
    assert c_geom.arc_path is not None
    assert c_geom.arc_path.start.y > c_geom.arc_path.end.y  # goes bottom -> top
    assert c_geom.arc_path.curve < 0  # bulges left (negative curve in MBS Arc.svelte)

    # Bidirectional block arrows, other curved arrows, and curvedConnector3
    for prst in ("leftRightArrow", "upDownArrow"):
        sp_bi = _xml(
            f'<p:sp {XML_NS}><p:spPr><a:prstGeom prst="{prst}"/></p:spPr></p:sp>'
        )
        bi = extract_block_arrow_geometry(sp_bi, BoundingBox(x=0, y=0, width=100, height=50))
        assert bi is not None and bi.arrow_ends is not None
        assert bi.arrow_ends.head_end == "triangle"
        assert bi.arrow_ends.tail_end == "triangle"
        bi_box = BoundingBox(x=0, y=0, width=100, height=50)
        assert extract_line_endpoints(sp_bi, bi_box) is not None

    for prst in ("curvedRightArrow", "curvedLeftArrow", "curvedDownArrow"):
        sp_ca = _xml(
            f'<p:sp {XML_NS}><p:spPr><a:prstGeom prst="{prst}"/></p:spPr></p:sp>'
        )
        ca_arc = extract_arc_path(sp_ca, BoundingBox(x=100, y=100, width=80, height=120))
        assert ca_arc is not None
        assert ca_arc.curve != 0

    sp_cc3 = _xml(
        f"""
        <p:cxnSp {XML_NS}>
          <p:spPr>
            <a:xfrm flipH="1" flipV="1"><a:off x="0" y="0"/><a:ext cx="100" cy="200"/></a:xfrm>
            <a:prstGeom prst="curvedConnector3">
              <a:avLst><a:gd name="adj1" fmla="val -32611"/></a:avLst>
            </a:prstGeom>
          </p:spPr>
        </p:cxnSp>
        """
    )
    cc3_arc = extract_arc_path(sp_cc3, BoundingBox(x=803, y=69, width=66, height=225))
    assert cc3_arc is not None
    assert cc3_arc.start == Point2D(x=869, y=294)
    assert cc3_arc.end == Point2D(x=803, y=69)
    assert cc3_arc.curve != 0


# ---------------------------------------------------------------------------
# Calibration spot-checks on 14-Exodus.pptx & 02-Physical_Spiritual.pptx
# ---------------------------------------------------------------------------


def test_calibration_exodus_lines_and_block_arrows(exodus_pptx: Path) -> None:
    """Spot-check 14-Exodus.pptx Slides 1-3 geometry, connectors, and upArrows."""
    arch = PptxArchive.from_source(exodus_pptx, load_media_dimensions=False)
    canvas = compute_canvas_transform(arch.slide_width_emu, arch.slide_height_emu)
    assert math.isclose(canvas.scale, 0.625)
    assert math.isclose(canvas.offset_x, 60.0)

    # Slide 1: 5 horizontal arrows Line 20..24 span x=359 -> x=600 (not collapsed to center)
    s1 = arch.get_slide(1)
    line20 = next(sp for sp in findall(s1.root, ".//p:sp") if get_shape_name(sp) == "Line 20")
    box20 = extract_layout_from_element(line20, canvas)
    assert box20 is not None
    ep20 = extract_line_endpoints(line20, box20)
    assert ep20 is not None
    assert ep20.start == Point2D(x=359, y=142)
    assert ep20.end == Point2D(x=600, y=142)

    # Slide 2: Line 31 (flipV=1) vertical arrows point UP (start.x == end.x, start.y > end.y)
    s2 = arch.get_slide(2)
    lines31 = [sp for sp in findall(s2.root, ".//p:sp") if get_shape_name(sp) == "Line 31"]
    assert lines31
    for line31 in lines31:
        box31 = extract_layout_from_element(line31, canvas)
        assert box31 is not None
        ep31 = extract_line_endpoints(line31, box31)
        assert ep31 is not None
        assert ep31.start.x == ep31.end.x
        assert ep31.start.y > ep31.end.y

    # Slide 3: Straight Arrow Connector 2 spans full 510px width and Up Arrow 151 points UP
    s3 = arch.get_slide(3)
    cxn2 = next(
        c
        for c in findall(s3.root, ".//p:cxnSp")
        if get_shape_name(c) == "Straight Arrow Connector 2"
    )
    box_c2 = extract_layout_from_element(cxn2, canvas)
    assert box_c2 is not None
    ep_c2 = extract_line_endpoints(cxn2, box_c2)
    assert ep_c2 is not None
    assert ep_c2.start.x == 84
    assert ep_c2.end.x == 594

    up151 = next(sp for sp in findall(s3.root, ".//p:sp") if get_shape_name(sp) == "Up Arrow 151")
    box_u151 = extract_layout_from_element(up151, canvas)
    assert box_u151 is not None
    u151_geom = extract_block_arrow_geometry(up151, box_u151)
    assert u151_geom is not None and u151_geom.line_endpoints is not None
    assert u151_geom.direction == "up"
    assert u151_geom.line_endpoints.start == Point2D(x=796, y=467)
    assert u151_geom.line_endpoints.end == Point2D(x=796, y=4)


def test_calibration_physical_spiritual_diagonal_connectors(
    physical_spiritual_pptx: Path,
) -> None:
    """Spot-check 02-Physical_Spiritual.pptx Slide 1 diagonal arrows against Slide1.svelte."""
    arch = PptxArchive.from_source(physical_spiritual_pptx, load_media_dimensions=False)
    canvas = compute_canvas_transform(arch.slide_width_emu, arch.slide_height_emu)
    assert math.isclose(canvas.scale, 0.625)
    assert canvas.offset_x == 0.0

    s1 = arch.get_slide(1)
    all_s1_sps = findall(s1.root, ".//p:sp")
    by_name = {get_shape_name(sp): sp for sp in all_s1_sps}

    # Line 86 ("Forms of what?" -> "Causes"): select by (name, shape_id) for duplicate names
    line86_candidates = [sp for sp in all_s1_sps if get_shape_name(sp) == "Line 86"]
    assert line86_candidates
    line86_primary = next(
        (sp for sp in line86_candidates if get_shape_id(sp) == "7254"),
        line86_candidates[0],
    )
    l86_box = extract_layout_from_element(line86_primary, canvas)
    assert l86_box is not None
    ep86 = extract_line_endpoints(line86_primary, l86_box)
    assert ep86 is not None
    assert ep86.start.x < ep86.end.x
    assert ep86.start.y > ep86.end.y
    assert (ep86.start, ep86.end) == (Point2D(x=153, y=277), Point2D(x=220, y=252))

    # Line 90 ("What is effected?" -> "Matter"): diagonal UP-LEFT
    l90_box = extract_layout_from_element(by_name["Line 90"], canvas)
    assert l90_box is not None
    ep90 = extract_line_endpoints(by_name["Line 90"], l90_box)
    assert ep90 is not None
    assert ep90.start.x > ep90.end.x
    assert ep90.start.y > ep90.end.y

    # Line 103 ("What gives matter stability?" -> "c^2"): diagonal UP-LEFT matching Slide1.svelte
    l103_box = extract_layout_from_element(by_name["Line 103"], canvas)
    assert l103_box is not None
    ep103 = extract_line_endpoints(by_name["Line 103"], l103_box)
    assert ep103 is not None
    assert ep103.start == Point2D(x=754, y=379)
    assert ep103.end == Point2D(x=583, y=361)

    # Line 11: horizontal top divider (x=192 -> x=750, y=54)
    l11_box = extract_layout_from_element(by_name["Line 11"], canvas)
    assert l11_box is not None
    ep11 = extract_line_endpoints(by_name["Line 11"], l11_box)
    assert ep11 is not None
    assert ep11.start == Point2D(x=192, y=54)
    assert ep11.end == Point2D(x=750, y=54)


@pytest.mark.parametrize(
    ("deck_name", "slide_num", "shape_name", "expected_sign"),
    [
        ("01-Intro_Reasoning.pptx", 3, "Arc 192", 1),
        ("01-Intro_Reasoning.pptx", 3, "Arc 193", -1),
        ("01-Intro_Reasoning.pptx", 3, "Arc 265", 1),
        ("01-Intro_Reasoning.pptx", 3, "Arc 234", -1),
    ],
)
def test_calibration_cubic_bezier_arcs_in_corpus(
    corpus_dir: Path,
    deck_name: str,
    slide_num: int,
    shape_name: str,
    expected_sign: int,
) -> None:
    """Verify cubic-bezier arc_path sign matches MBS Arc.svelte on real corpus arcs."""
    deck_path = corpus_dir / deck_name
    if not deck_path.is_file():
        pytest.skip(f"Corpus deck not available: {deck_path}")
    arch = PptxArchive.from_source(deck_path, load_media_dimensions=False)
    canvas = compute_canvas_transform(arch.slide_width_emu, arch.slide_height_emu)
    slide = arch.get_slide(slide_num)
    target = next(sp for sp in findall(slide.root, ".//p:sp") if get_shape_name(sp) == shape_name)
    box = extract_layout_from_element(target, canvas)
    assert box is not None
    arc = extract_arc_path(target, box)
    assert arc is not None
    assert (1 if arc.curve > 0 else -1) == expected_sign
