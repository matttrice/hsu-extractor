"""Unit tests for pure lxml theme/background/transition extraction and python-pptx adapter."""

from __future__ import annotations

import io
import math
from pathlib import Path
from typing import Any, cast

import pytest
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE, MSO_THEME_COLOR
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from hsu_extractor.domain.assets import AssetRef
from hsu_extractor.pptx.adapter import (
    PptxPresentationAdapter,
    ShapeVisualProperties,
    normalize_font_name,
)
from hsu_extractor.pptx.archive import PptxArchive, SlideXmlContext
from hsu_extractor.pptx.geometry import compute_group_transforms
from hsu_extractor.pptx.namespaces import A_NS, MC_NS, P14_NS, P_NS, R_NS, XmlElement
from hsu_extractor.pptx.theme import (
    ThemeColorMap,
    apply_color_modifiers,
    extract_slide_background,
    extract_slide_transition,
    extract_theme_colors_from_archive,
    parse_theme_colors,
    resolve_color_element,
)

XML_NS = (
    f'xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}" '
    f'xmlns:p14="{P14_NS}" xmlns:mc="{MC_NS}"'
)


def _xml(fragment: str) -> XmlElement:
    return etree.fromstring(fragment.encode("utf-8"))


# ---------------------------------------------------------------------------
# theme.py: clrScheme, color modifiers, backgrounds, transitions
# ---------------------------------------------------------------------------


def test_parse_theme_colors_and_aliases() -> None:
    """Parse a:clrScheme srgbClr and sysClr entries into canonical scheme + MSO maps."""
    theme_root = _xml(
        f"""
        <a:theme {XML_NS}>
          <a:themeElements>
            <a:clrScheme name="MBS">
              <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
              <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
              <a:dk2><a:srgbClr val="1F497D"/></a:dk2>
              <a:lt2><a:srgbClr val="EEECE1"/></a:lt2>
              <a:accent1><a:srgbClr val="00AAFF"/></a:accent1>
              <a:accent2><a:srgbClr val="0000CC"/></a:accent2>
              <a:accent3><a:srgbClr val="FD8017"/></a:accent3>
              <a:hlink><a:srgbClr val="0000FF"/></a:hlink>
              <a:folHlink><a:srgbClr val="800080"/></a:folHlink>
            </a:clrScheme>
          </a:themeElements>
        </a:theme>
        """
    )

    tmap = parse_theme_colors(theme_root)
    assert tmap.resolve("dk1") == "#000000"
    assert tmap.resolve("tx1") == "#000000"
    assert tmap.resolve("TEXT_1 (13)") == "#000000"
    assert tmap.resolve("lt1") == "#FFFFFF"
    assert tmap.resolve("bg1") == "#FFFFFF"
    assert tmap.resolve("BACKGROUND_1 (14)") == "#FFFFFF"
    assert tmap.resolve("accent1") == "#00AAFF"
    assert tmap.resolve("ACCENT_1 (5)") == "#00AAFF"
    assert tmap.resolve("ACCENT_2 (6)") == "#0000CC"
    assert tmap.resolve("HYPERLINK (11)") == "#0000FF"
    assert tmap.resolve("FOLLOWED_HYPERLINK (12)") == "#800080"
    assert tmap.resolve("nonexistent") is None
    assert tmap.resolve_or_default("nonexistent") == "#000000"

    # p:clrMap swapping tx1 -> lt1, bg1 -> dk1
    clr_map = _xml(f'<p:clrMap {XML_NS} bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2"/>')
    swapped = parse_theme_colors(theme_root, clr_map_elem=clr_map)
    assert swapped.resolve("tx1") == "#FFFFFF"
    assert swapped.resolve("bg1") == "#000000"
    assert swapped.to_mso_dict()["TEXT_1 (13)"] == "#FFFFFF"

    # Empty theme root and MSO-keyed ThemeColorMap construction + sysClr fallback
    assert parse_theme_colors(None).scheme_colors == {}
    mso_tmap = ThemeColorMap.from_mapping({"TEXT_1 (13)": "112233", "BACKGROUND_1 (14)": "FFF"})
    assert mso_tmap.resolve("dk1") == "#112233"
    assert mso_tmap.resolve("bg1") == "#FFFFFF"
    sys_theme = _xml(
        f'<a:theme {XML_NS}><a:themeElements><a:clrScheme name="Sys">'
        '<a:dk1><a:sysClr val="windowText"/></a:dk1>'
        '<a:lt1><a:sysClr val="window"/></a:lt1>'
        "</a:clrScheme></a:themeElements></a:theme>"
    )
    sys_map = parse_theme_colors(sys_theme)
    assert sys_map.resolve("dk1") == "#000000"
    assert sys_map.resolve("lt1") == "#FFFFFF"


def test_color_nodes_and_modifiers() -> None:
    """Resolve srgbClr, schemeClr, prstClr with lumMod, lumOff, tint, shade, and alpha."""
    tmap = ThemeColorMap.from_mapping({"dk1": "#000000", "lt1": "#FFFFFF", "accent1": "#FF0000"})

    # lumMod + lumOff on black (#000000): L = 0*0.5 + 0.5 = 0.5 -> #808080
    c_lum = _xml(
        f"""
        <a:schemeClr {XML_NS} val="tx1">
          <a:lumMod val="50000"/>
          <a:lumOff val="50000"/>
        </a:schemeClr>
        """
    )
    cv_lum = resolve_color_element(c_lum, tmap)
    assert cv_lum is not None
    assert cv_lum.hex == "#808080"
    assert cv_lum.theme_color == "tx1"
    assert cv_lum.opacity is None

    # tint 50% on pure red -> (#FF8080)
    c_tint = _xml(f'<a:srgbClr {XML_NS} val="FF0000"><a:tint val="50000"/></a:srgbClr>')
    cv_tint = resolve_color_element(c_tint, tmap)
    assert cv_tint is not None
    assert cv_tint.hex == "#FF8080"

    # shade 50% on pure red -> (#800000)
    c_shade = _xml(f'<a:prstClr {XML_NS} val="red"><a:shade val="50000"/></a:prstClr>')
    cv_shade = resolve_color_element(c_shade, tmap)
    assert cv_shade is not None
    assert cv_shade.hex == "#800000"

    # alpha 75%
    c_alpha = _xml(f'<a:srgbClr {XML_NS} val="00AAFF"><a:alpha val="75000"/></a:srgbClr>')
    cv_alpha = resolve_color_element(c_alpha, tmap)
    assert cv_alpha is not None
    assert cv_alpha.hex == "#00AAFF"
    assert cv_alpha.opacity == 0.75

    # apply_modifiers=False preserves base scheme hex while retaining alpha
    cv_raw = resolve_color_element(c_lum, tmap, apply_modifiers=False)
    assert cv_raw is not None
    assert cv_raw.hex == "#000000"

    hex_out, op = apply_color_modifiers("#FFFFFF", [("lumMod", 0.9), ("alpha", 0.5)])
    assert hex_out == "#E6E6E6"
    assert op == 0.5

    # sysClr node, percentage syntax, and unrecognized node return None
    c_sys = _xml(
        f'<a:sysClr {XML_NS} val="windowText" lastClr="123456">'
        '<a:alpha val="50%"/>'
        "</a:sysClr>"
    )
    cv_sys = resolve_color_element(c_sys)
    assert cv_sys is not None and cv_sys.hex == "#123456" and cv_sys.opacity == 0.5
    assert resolve_color_element(_xml(f"<a:noFill {XML_NS}/>")) is None
    assert resolve_color_element(None) is None


def test_slide_background_solid_theme_blip_and_gradient() -> None:
    """Category ADDITIVE_MBS_FIELDS: extract p:bg solid, theme, blipFill, and gradFill."""
    tmap = ThemeColorMap.from_mapping({"dk1": "#000000", "lt1": "#E8E8E8", "accent6": "#0000CC"})

    # 1. Theme solidFill
    root_solid = _xml(
        f'<p:sld {XML_NS}><p:cSld><p:bg><p:bgPr>'
        f'<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>'
        f"</p:bgPr></p:bg></p:cSld></p:sld>"
    )
    ctx_solid = SlideXmlContext(
        slide_number=1,
        part_path="ppt/slides/slide1.xml",
        rels_path="ppt/slides/_rels/slide1.xml.rels",
        xml_bytes=b"",
        root=root_solid,
        hidden=False,
    )
    bg_solid = extract_slide_background(ctx_solid, tmap)
    assert bg_solid is not None
    assert bg_solid.fill == "#000000"
    assert bg_solid.fill_color is not None
    assert bg_solid.fill_color.theme_color == "tx1"

    # 2. Picture blipFill resolved via SlideXmlContext.image_rels + asset_lookup
    root_blip = _xml(
        f'<p:sld {XML_NS}><p:cSld><p:bg><p:bgPr>'
        f'<a:blipFill><a:blip r:embed="rId2"/><a:stretch/></a:blipFill>'
        f"</p:bgPr></p:bg></p:cSld></p:sld>"
    )
    asset = AssetRef(id="earth.png", filename="earth.png", media_path="media/earth.png")
    ctx_blip = SlideXmlContext(
        slide_number=2,
        part_path="ppt/slides/slide2.xml",
        rels_path="ppt/slides/_rels/slide2.xml.rels",
        xml_bytes=b"",
        root=root_blip,
        hidden=False,
        image_rels={"rId2": "earth.png"},
    )
    bg_blip = extract_slide_background(
        ctx_blip,
        tmap,
        asset_lookup=lambda fname: asset if fname == "earth.png" else None,
    )
    assert bg_blip is not None
    assert bg_blip.image == "earth.png"
    assert bg_blip.image_ref == asset
    assert bg_blip.fit == "cover"

    # 3. Gradient fill primary stop fallback
    root_grad = _xml(
        f'<p:sld {XML_NS}><p:cSld><p:bg><p:bgPr><a:gradFill><a:gsLst>'
        f'<a:gs pos="0"><a:srgbClr val="112233"/></a:gs>'
        f"</a:gsLst></a:gradFill></p:bgPr></p:bg></p:cSld></p:sld>"
    )
    ctx_grad = SlideXmlContext(
        slide_number=3,
        part_path="ppt/slides/slide3.xml",
        rels_path="ppt/slides/_rels/slide3.xml.rels",
        xml_bytes=b"",
        root=root_grad,
        hidden=False,
    )
    bg_grad = extract_slide_background(ctx_grad, tmap)
    assert bg_grad is not None
    assert bg_grad.fill == "#112233"

    # 4. p:bgRef and inherit_layout_master fallback from layout_root / master_root
    layout_bg_ref = _xml(
        f'<p:sldLayout {XML_NS}><p:cSld><p:bg><p:bgRef idx="1001">'
        '<a:schemeClr val="bg1"/>'
        "</p:bgRef></p:bg></p:cSld></p:sldLayout>"
    )
    empty_slide = _xml(f"<p:sld {XML_NS}><p:cSld/></p:sld>")
    ctx_inherit = SlideXmlContext(
        slide_number=4,
        part_path="ppt/slides/slide4.xml",
        rels_path="ppt/slides/_rels/slide4.xml.rels",
        xml_bytes=b"",
        root=empty_slide,
        hidden=False,
        layout_root=layout_bg_ref,
    )
    assert extract_slide_background(ctx_inherit, tmap) is None
    bg_inh = extract_slide_background(ctx_inherit, tmap, inherit_layout_master=True)
    assert bg_inh is not None and bg_inh.fill == "#E8E8E8"

    master_bg = _xml(
        f'<p:sldMaster {XML_NS}><p:cSld><p:bg><p:bgPr>'
        '<a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill>'
        "</p:bgPr></p:bg></p:cSld></p:sldMaster>"
    )
    ctx_master = SlideXmlContext(
        slide_number=5,
        part_path="ppt/slides/slide5.xml",
        rels_path="ppt/slides/_rels/slide5.xml.rels",
        xml_bytes=b"",
        root=empty_slide,
        hidden=False,
        master_root=master_bg,
    )
    bg_m = extract_slide_background(ctx_master, tmap, inherit_layout_master=True)
    assert bg_m is not None and bg_m.fill == "#ABCDEF"


def test_slide_transitions_including_alternate_content() -> None:
    """Category ADDITIVE_MBS_FIELDS: extract p:transition effect, direction, duration, advClick."""
    # Push up slow
    root_push = _xml(
        f'<p:sld {XML_NS}>'
        '<p:transition spd="slow" advClick="0"><p:push dir="u"/></p:transition>'
        "</p:sld>"
    )
    tr_push = extract_slide_transition(root_push)
    assert tr_push is not None
    assert tr_push.effect == "fly-up"
    assert tr_push.raw_type == "push"
    assert tr_push.direction == "u"
    assert tr_push.duration_ms == 1000
    assert tr_push.advance_on_click is False

    # mc:AlternateContent with p14:dur and wipe down
    root_mc = _xml(
        f"""
        <p:sld {XML_NS}>
          <mc:AlternateContent>
            <mc:Choice Requires="p14">
              <p:transition p14:dur="750" advClick="1"><p:wipe dir="d"/></p:transition>
            </mc:Choice>
          </mc:AlternateContent>
        </p:sld>
        """
    )
    tr_mc = extract_slide_transition(root_mc)
    assert tr_mc is not None
    assert tr_mc.effect == "wipe-down"
    assert tr_mc.duration_ms == 750
    assert tr_mc.advance_on_click is True

    # Slide without transition returns None
    assert extract_slide_transition(_xml(f"<p:sld {XML_NS}/>")) is None

    # Additional transition mappings: zoom, cut, wipe (no dir), dissolve, blinds
    for child_xml, expected_effect in [
        ("<p:zoom/>", "scale"),
        ("<p:cut/>", "none"),
        ("<p:wipe/>", "wipe"),
        ("<p:dissolve/>", "fade"),
        ("<p:blinds/>", "fade"),
    ]:
        root_t = _xml(
            f'<p:sld {XML_NS}><p:transition spd="fast">{child_xml}</p:transition></p:sld>'
        )
        tr = extract_slide_transition(root_t)
        assert tr is not None
        assert tr.effect == expected_effect
        assert tr.duration_ms == 300


# ---------------------------------------------------------------------------
# adapter.py: quarantined python-pptx reader, FONT_NAME_EMIT, UNIFIED_FONT_SCALE,
# DROP_DEAD_UNSCALED_PATH
# ---------------------------------------------------------------------------


def test_normalize_font_name_policy() -> None:
    """Category FONT_NAME_EMIT: omit MBS defaults, retain explicit display fonts."""
    assert normalize_font_name(None) is None
    assert normalize_font_name("") is None
    assert normalize_font_name("Arial") is None
    assert normalize_font_name("arial bold") is None
    assert normalize_font_name("Helvetica") is None
    assert normalize_font_name("+mj-lt") is None
    assert normalize_font_name("+mn-lt") is None
    assert normalize_font_name("Arial Black") == "Arial Black"
    assert normalize_font_name("Cooper Black") == "Cooper Black"
    assert normalize_font_name("Times New Roman") == "Times New Roman"


def _build_synthetic_pptx_bytes() -> bytes:
    """Build a synthetic 16:9 PPTX covering display fonts, scaling, groups, lines, and arrows."""
    prs = Presentation()
    prs.slide_width = Inches(16)  # 1536 px -> scale 0.625
    prs.slide_height = Inches(9)  # 864 px
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank layout

    # 1. Text box with explicit Arial Black display font at 36pt -> 30.0px at 0.625 scale
    tb = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
    tb.name = "Display Title"
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = "HEAVEN"
    run.font.name = "Arial Black"
    run.font.size = Pt(36)
    run.font.color.rgb = RGBColor(0x00, 0x00, 0xCC)

    # 2. Text box with default Arial font at 44pt -> 36.7px, font_name omitted
    tb2 = slide.shapes.add_textbox(Inches(1), Inches(3), Inches(4), Inches(1))
    tb2.name = "Body Label"
    r2 = tb2.text_frame.paragraphs[0].add_run()
    r2.text = "Spiritual"
    r2.font.name = "Arial"
    r2.font.size = Pt(44)
    r2.font.bold = True
    r2.font.italic = True
    r2.font.underline = True

    # 3. Filled & dashed rectangle using theme accent color
    rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6), Inches(1), Inches(3), Inches(2))
    rect.name = "Accent Box"
    rect.fill.solid()
    rect.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_1
    rect.line.color.rgb = RGBColor(0xFD, 0x80, 0x17)
    rect.line.width = Pt(3)
    rect.line.dash_style = MSO_LINE_DASH_STYLE.DASH

    # 4. Block arrow (UP_ARROW)
    arrow = slide.shapes.add_shape(MSO_SHAPE.UP_ARROW, Inches(10), Inches(2), Inches(1), Inches(4))
    arrow.name = "Up Arrow 1"
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = RGBColor(0x00, 0x00, 0xCC)

    # 5. Group containing a child shape
    grp = slide.shapes.add_group_shape()
    grp.name = "Group 1"
    child = grp.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1), Inches(5), Inches(2), Inches(2))
    child.name = "Grouped Oval"

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def test_adapter_synthetic_deck_scaling_fonts_groups_and_no_dead_path() -> None:
    """Verify PptxPresentationAdapter BytesIO loading, font scaling, font_name, and no path."""
    raw_bytes = _build_synthetic_pptx_bytes()
    archive = PptxArchive.from_source(raw_bytes, file_name="synthetic.pptx")
    adapter = PptxPresentationAdapter.from_archive(archive)
    theme_map = extract_theme_colors_from_archive(archive)

    assert adapter.slide_count == 1
    assert math.isclose(adapter.canvas.scale, 0.625)

    slide_adp = adapter.get_slide(1)
    slide_ctx = archive.get_slide(1)
    gxf = compute_group_transforms(slide_ctx.root)

    by_name = {sh.shape_name: sh for sh in slide_adp.shapes}
    assert set(by_name.keys()) == {
        "Display Title",
        "Body Label",
        "Accent Box",
        "Up Arrow 1",
        "Grouped Oval",
    }

    # Verify DROP_DEAD_UNSCALED_PATH: ShapeVisualProperties has no unscaled `path` field
    assert "path" not in ShapeVisualProperties.__dataclass_fields__

    # Display Title: FONT_NAME_EMIT retains "Arial Black" without bold; UNIFIED_FONT_SCALE=30.0
    vp_title = by_name["Display Title"].extract_visual_properties(
        adapter.canvas,
        theme_map=theme_map,
        group_transform=gxf.get(by_name["Display Title"].shape_id),
    )
    assert vp_title.font is not None
    assert vp_title.font.font_name == "Arial Black"
    assert vp_title.font.font_size == 30.0
    assert vp_title.font.bold is None
    assert vp_title.font.color == "#0000CC"
    assert vp_title.font.align == "center"
    assert vp_title.font.v_align == "middle"
    assert vp_title.font.wrap is True

    # Body Label: default Arial omitted; 44pt * 96/72 * 0.625 = 36.7
    vp_body = by_name["Body Label"].extract_visual_properties(
        adapter.canvas,
        theme_map=theme_map,
    )
    assert vp_body.font is not None
    assert vp_body.font.font_name is None
    assert vp_body.font.font_size == 36.7
    assert vp_body.font.bold is True
    assert vp_body.font.italic is True
    assert vp_body.font.underline is True

    # Accent Box: theme fill resolved to hex + dashed stroke
    vp_rect = by_name["Accent Box"].extract_visual_properties(
        adapter.canvas,
        theme_map=theme_map,
    )
    assert vp_rect.fill is not None and vp_rect.fill.startswith("#")
    assert vp_rect.fill_color is not None
    assert vp_rect.fill_color.theme_color == "ACCENT_1 (5)"
    assert vp_rect.line is not None
    assert vp_rect.line.color == "#FD8017"
    assert vp_rect.line.width == 4
    assert vp_rect.line.dash == "dash"

    # Up Arrow 1: block arrow line_endpoints & triangle tail_end
    vp_arrow = by_name["Up Arrow 1"].extract_visual_properties(
        adapter.canvas,
        theme_map=theme_map,
    )
    assert vp_arrow.shape_type == "arrow"
    assert vp_arrow.preset_geometry == "upArrow"
    assert vp_arrow.line_endpoints is not None
    assert vp_arrow.line_endpoints.start.y > vp_arrow.line_endpoints.end.y
    assert vp_arrow.arrow_ends is not None
    assert vp_arrow.arrow_ends.tail_end == "triangle"

    # Grouped Oval: flattened with group_id populated
    oval_shape = by_name["Grouped Oval"]
    assert oval_shape.group_id is not None
    assert slide_adp.get_shape(oval_shape.shape_id) is oval_shape
    assert slide_adp.z_indices_by_id[oval_shape.shape_id] == oval_shape.z_index

    # Verify alternate constructors from_bytes / .slides
    adp_bytes = PptxPresentationAdapter.from_bytes(raw_bytes)
    assert len(adp_bytes.slides) == 1
    assert adp_bytes.get_slide(1).get_shape("nonexistent") is None

    with pytest.raises(IndexError):
        adapter.get_slide(2)


def test_adapter_title_placeholder_and_from_path(tmp_path: Path) -> None:
    """Verify title placeholder bold inheritance, explicit false overrides, and from_path."""
    prs = Presentation()
    prs.slide_width = Inches(16)
    prs.slide_height = Inches(9)
    slide = prs.slides.add_slide(prs.slide_layouts[1])  # Title and Content layout
    title_shape = slide.shapes.title
    assert title_shape is not None
    title_shape.text = "Exodus"
    # Body placeholder explicitly sets bold=False, italic=False, underline=False + theme color
    sub: Any = slide.placeholders[1]
    para = sub.text_frame.paragraphs[0]
    run = para.add_run()
    run.text = "Subtitle"
    run.font.bold = False
    run.font.italic = False
    run.font.underline = False
    run.font.size = Pt(24)
    run.font.color.theme_color = MSO_THEME_COLOR.ACCENT_1

    # Add a connector, a table, and a shape with explicit noFill border
    cxn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(1), Inches(2), Inches(5), Inches(4)
    )
    cxn.name = "Diag Connector"
    tbl_shape = slide.shapes.add_table(2, 2, Inches(6), Inches(4), Inches(4), Inches(2))
    tbl_shape.name = "Grid Table"

    # Add a freeform shape via build_freeform
    fb = slide.shapes.build_freeform(Inches(2), Inches(5))
    fb.add_line_segments([(Inches(4), Inches(5)), (Inches(3), Inches(7))], close=False)
    ff = fb.convert_to_shape()
    ff.name = "Custom Freeform"

    # Add a shape with a:pPr/a:defRPr carrying bold, font size, and Arial Black
    tb_def = slide.shapes.add_textbox(Inches(1), Inches(6), Inches(3), Inches(1))
    tb_def.name = "Default RPr Box"
    p_def = tb_def.text_frame.paragraphs[0]
    p_def.text = "Inherited"
    p_el = cast(XmlElement, p_def._element)
    p_pr = etree.Element(f"{{{A_NS}}}pPr")
    def_rpr = etree.SubElement(p_pr, f"{{{A_NS}}}defRPr", b="1", i="1", u="sng", sz="3200")
    etree.SubElement(def_rpr, f"{{{A_NS}}}latin", typeface="Arial Black")
    p_el.insert(0, p_pr)
    # Attach explicit noFill line element to test respect_no_fill=True
    sp_pr = tb_def._element.find(f"{{{P_NS}}}spPr")
    assert sp_pr is not None
    ln_el = etree.SubElement(sp_pr, f"{{{A_NS}}}ln", w="12700")
    etree.SubElement(ln_el, f"{{{A_NS}}}noFill")

    out_path = tmp_path / "title_test.pptx"
    prs.save(str(out_path))

    adp = PptxPresentationAdapter.from_path(out_path)
    s1 = adp.get_slide(1)
    by_name = {sh.shape_name: sh for sh in s1.shapes}

    title_adp = next(sh for sh in s1.shapes if sh.is_title_placeholder)
    assert title_adp.is_placeholder is True
    font_title = title_adp.extract_font(adp.canvas)
    assert font_title is not None
    assert font_title.bold is True

    sub_adp = next(sh for sh in s1.shapes if sh.is_placeholder and not sh.is_title_placeholder)
    font_sub = sub_adp.extract_font(adp.canvas)  # without theme_map -> preserves theme_color
    assert font_sub is not None
    assert font_sub.bold is None
    assert font_sub.italic is None
    assert font_sub.underline is None
    assert font_sub.font_size == 20.0
    assert font_sub.theme_color == "ACCENT_1 (5)"

    # Connector, table, and freeform visual properties
    vp_cxn = by_name["Diag Connector"].extract_visual_properties(adp.canvas)
    assert vp_cxn.shape_type == "connector"
    assert vp_cxn.line_endpoints is not None
    assert vp_cxn.line_endpoints.start.x < vp_cxn.line_endpoints.end.x
    assert vp_cxn.line_endpoints.start.y < vp_cxn.line_endpoints.end.y

    assert by_name["Grid Table"].shape_type == "table"
    vp_ff = by_name["Custom Freeform"].extract_visual_properties(adp.canvas)
    assert vp_ff.shape_type == "freeform"
    assert vp_ff.svg_path is not None

    # Default RPr inheritance + default respect_no_fill=True suppresses ghost borderless lines
    def_sh = by_name["Default RPr Box"]
    font_def = def_sh.extract_font(adp.canvas)
    assert font_def is not None
    assert font_def.bold is True
    assert font_def.italic is True
    assert font_def.underline is True
    assert font_def.font_name == "Arial Black"
    assert font_def.font_size == 26.7
    assert def_sh.extract_line() is None
    assert def_sh.extract_line(respect_no_fill=True) is None


def test_resolve_shape_fill_color_fillref_and_nofill_guards() -> None:
    """resolve_shape_fill_color resolves p:style/a:fillRef and respects explicit spPr fills."""
    from hsu_extractor.pptx.theme import resolve_shape_fill_color

    theme = ThemeColorMap.from_mapping({"lt1": "#F4F4F4", "accent2": "#969696"})

    sp_fillref = etree.fromstring(
        f"""
        <p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
          <p:style><a:fillRef idx="1001"><a:schemeClr val="lt1"/></a:fillRef></p:style>
        </p:sp>
        """
    )
    cv = resolve_shape_fill_color(sp_fillref, theme)
    assert cv is not None
    assert cv.hex == "#F4F4F4"
    assert cv.theme_color == "lt1"

    # Explicit a:noFill blocks fallback even when p:style/a:fillRef has idx != 0
    sp_nofill = etree.fromstring(
        f"""
        <p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:spPr><a:noFill/></p:spPr>
          <p:style><a:fillRef idx="1001"><a:schemeClr val="lt1"/></a:fillRef></p:style>
        </p:sp>
        """
    )
    assert resolve_shape_fill_color(sp_nofill, theme) is None

    # idx="0" means no fill
    sp_idx0 = etree.fromstring(
        f"""
        <p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
          <p:style><a:fillRef idx="0"><a:schemeClr val="accent2"/></a:fillRef></p:style>
        </p:sp>
        """
    )
    assert resolve_shape_fill_color(sp_idx0, theme) is None

    # Explicit a:solidFill takes precedence over p:style/a:fillRef
    sp_solid = etree.fromstring(
        f"""
        <p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:spPr><a:solidFill><a:srgbClr val="123456"/></a:solidFill></p:spPr>
          <p:style><a:fillRef idx="1001"><a:schemeClr val="lt1"/></a:fillRef></p:style>
        </p:sp>
        """
    )
    cv_solid = resolve_shape_fill_color(sp_solid, theme)
    assert cv_solid is not None and cv_solid.hex == "#123456"
    assert resolve_shape_fill_color(None, theme) is None


# ---------------------------------------------------------------------------
# Calibration spot-checks on 14-Exodus.pptx & 02-Physical_Spiritual.pptx
# ---------------------------------------------------------------------------


def test_calibration_adapter_on_exodus_and_physical_spiritual(
    exodus_pptx: Path,
    physical_spiritual_pptx: Path,
) -> None:
    """Spot-check adapter, theme extraction, and transitions on both calibration decks."""
    for deck_path in (exodus_pptx, physical_spiritual_pptx):
        archive = PptxArchive.from_source(deck_path, load_media_dimensions=False)
        adapter = PptxPresentationAdapter.from_archive(archive)
        theme_map = extract_theme_colors_from_archive(archive)

        assert adapter.slide_count == archive.total_slide_count
        assert theme_map.resolve("TEXT_1 (13)") == "#000000"
        assert theme_map.resolve("BACKGROUND_1 (14)") in {"#FFFFFF", "#F4F4F4"}

        s1_ctx = archive.get_slide(1)
        s1_adp = adapter.get_slide(1)
        tr = extract_slide_transition(s1_ctx.root)
        assert tr is not None
        assert tr.effect in {"fade", "none"}
        if deck_path == exodus_pptx:
            assert tr.effect == "fade"
        assert len(s1_adp.shapes) > 10
        assert all(sh.z_index >= 0 for sh in s1_adp.shapes)
