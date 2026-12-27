"""Unit tests for pure lxml table, picture, and hyperlink/custom-show parsers."""

from __future__ import annotations

import ast
from pathlib import Path

from lxml import etree

from hsu_extractor.domain.assets import AssetRef
from hsu_extractor.domain.document import CustomShowDef
from hsu_extractor.domain.elements import Hyperlink
from hsu_extractor.domain.geometry import BoundingBox
from hsu_extractor.pptx import links, pictures, tables
from hsu_extractor.pptx.archive import PptxArchive, Relationship, SlideXmlContext
from hsu_extractor.pptx.namespaces import A_NS, P_NS, R_NS, REL_TYPE_SLIDE, findall, get_shape_id

NS_HEADER = f'xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}"'
EMU_PX = tables.EMU_PER_PIXEL


def _xml(fragment: str) -> etree._Element:
    return etree.fromstring(fragment.encode("utf-8"))


# ---------------------------------------------------------------------------
# Pure OOXML boundary check
# ---------------------------------------------------------------------------


def test_tables_pictures_links_zero_pptx_imports() -> None:
    """tables.py, pictures.py, and links.py must never import python-pptx."""
    pkg_dir = Path(__file__).resolve().parents[2] / "src" / "hsu_extractor" / "pptx"
    for filename in ("tables.py", "pictures.py", "links.py"):
        tree = ast.parse((pkg_dir / filename).read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    assert not alias.name.startswith("pptx"), f"{filename} imports {alias.name}"
            elif isinstance(node, ast.ImportFrom):
                mod = node.module or ""
                assert not mod.startswith("pptx"), f"{filename} imports from {mod}"


# ---------------------------------------------------------------------------
# Tables: grid parsing, cell styles, merges, and GROUP_TABLE_TRANSFORM
# ---------------------------------------------------------------------------


def test_parse_tables_from_slide_cells_borders_fills_merges_and_font_scale() -> None:
    slide_root = _xml(
        f"""
        <p:sld {NS_HEADER}>
          <p:cSld>
            <p:spTree>
              <p:graphicFrame>
                <p:nvGraphicFramePr>
                  <p:cNvPr id="50" name="Calendar Table"/>
                  <p:cNvGraphicFramePr/>
                  <p:nvPr/>
                </p:nvGraphicFramePr>
                <p:xfrm>
                  <a:off x="{160 * EMU_PX}" y="{80 * EMU_PX}"/>
                  <a:ext cx="{640 * EMU_PX}" cy="{320 * EMU_PX}"/>
                </p:xfrm>
                <a:graphic>
                  <a:graphicData>
                    <a:tbl>
                      <a:tblGrid>
                        <a:gridCol w="{320 * EMU_PX}"/>
                        <a:gridCol w="{320 * EMU_PX}"/>
                      </a:tblGrid>
                      <a:tr h="{160 * EMU_PX}">
                        <a:tc gridSpan="2">
                          <a:txBody>
                            <a:bodyPr/>
                            <a:p>
                              <a:pPr algn="ctr"/>
                              <a:r>
                                <a:rPr sz="2400" b="1">
                                  <a:solidFill><a:schemeClr val="tx1"/></a:solidFill>
                                  <a:latin typeface="Arial Black"/>
                                </a:rPr>
                                <a:t>Mon</a:t>
                              </a:r>
                            </a:p>
                          </a:txBody>
                          <a:tcPr anchor="ctr">
                            <a:lnL w="{EMU_PX}">
                              <a:solidFill><a:srgbClr val="000000"/></a:solidFill>
                            </a:lnL>
                            <a:lnR w="{2 * EMU_PX}">
                              <a:solidFill><a:schemeClr val="accent1"/></a:solidFill>
                              <a:prstDash val="dash"/>
                            </a:lnR>
                            <a:lnT w="{EMU_PX}"><a:noFill/></a:lnT>
                            <a:lnB w="{EMU_PX}">
                              <a:solidFill><a:srgbClr val="112233"/></a:solidFill>
                            </a:lnB>
                            <a:solidFill><a:schemeClr val="bg2"/></a:solidFill>
                          </a:tcPr>
                        </a:tc>
                        <a:tc hMerge="1">
                          <a:txBody><a:bodyPr/><a:p/></a:txBody>
                          <a:tcPr/>
                        </a:tc>
                      </a:tr>
                      <a:tr h="{160 * EMU_PX}">
                        <a:tc rowSpan="2">
                          <a:txBody>
                            <a:bodyPr/>
                            <a:p><a:r><a:rPr sz="1800"/><a:t>Line 1</a:t></a:r></a:p>
                            <a:p><a:r><a:rPr sz="1800"/><a:t>Line 2</a:t></a:r></a:p>
                          </a:txBody>
                          <a:tcPr anchor="t">
                            <a:solidFill><a:srgbClr val="FF8000"/></a:solidFill>
                          </a:tcPr>
                        </a:tc>
                        <a:tc vMerge="1">
                          <a:txBody><a:bodyPr/><a:p/></a:txBody>
                          <a:tcPr/>
                        </a:tc>
                      </a:tr>
                    </a:tbl>
                  </a:graphicData>
                </a:graphic>
              </p:graphicFrame>
              <p:graphicFrame>
                <p:nvGraphicFramePr>
                  <p:cNvPr id="51" name="Chart 1"/>
                  <p:cNvGraphicFramePr/>
                  <p:nvPr/>
                </p:nvGraphicFramePr>
                <a:graphic><a:graphicData/></a:graphic>
              </p:graphicFrame>
            </p:spTree>
          </p:cSld>
        </p:sld>
        """
    )

    theme_colors = {
        "TEXT_1 (13)": "#000000",
        "BACKGROUND_2 (16)": "#E0E0E0",
        "ACCENT_1 (5)": "#0000FF",
    }
    parsed = tables.parse_tables_from_slide(
        slide_root,
        slide_width=1536,
        slide_height=864,
        shape_z_indices={"50": 7},
        theme_colors=theme_colors,
    )
    assert list(parsed.keys()) == ["50"]
    tbl_el = parsed["50"]
    assert tbl_el.shape_name == "Calendar Table"
    assert tbl_el.z_index == 7
    assert tbl_el.group_id is None
    assert tbl_el.layout == BoundingBox(x=100, y=50, width=400, height=200, rotation=0)

    td = tbl_el.table
    assert td.rows == 2
    assert td.cols == 2
    assert td.col_widths == [200, 200]
    assert td.row_heights == [100, 100]

    c00 = td.cells[0][0]
    assert c00.text == "Mon"
    assert c00.font is not None
    assert c00.font.font_size == 20.0  # 24 * (96/72) * 0.625
    assert c00.font.bold is True
    assert c00.font.font_name == "Arial Black"
    assert c00.font.color == "#000000"
    assert c00.font.align == "center"
    assert c00.font.v_align == "middle"
    assert c00.font.wrap is None
    assert c00.fill == "#E0E0E0"
    assert c00.col_span == 2
    assert c00.borders is not None
    assert c00.borders.left is not None and c00.borders.left.width == 1
    assert c00.borders.right is not None
    assert c00.borders.right.color == "#0000FF"
    assert c00.borders.right.dash == "dash"
    assert c00.borders.top is None
    assert c00.borders.bottom is not None and c00.borders.bottom.color == "#112233"

    assert td.cells[0][1].h_merge is True
    assert td.cells[0][1].text is None
    assert td.cells[0][1].font is None

    c10 = td.cells[1][0]
    assert c10.text == "Line 1<br>Line 2"
    assert c10.font is not None
    assert c10.font.font_size == 15.0  # 18 * (96/72) * 0.625
    assert c10.font.wrap is True
    assert c10.font.v_align == "top"
    assert c10.fill == "#FF8000"
    assert c10.row_span == 2

    assert td.cells[1][1].v_merge is True


def test_group_table_transform_nested_groups_scales_layout_cols_rows() -> None:
    """GROUP_TABLE_TRANSFORM: tables inside nested p:grpSp inherit composed transforms."""
    # Outer: off=(100,40), ext=(400,200), chOff=(0,0), chExt=(800,200) -> sx=0.5, sy=1.0
    # Inner: off=(200,50), ext=(400,200), chOff=(100,20), chExt=(400,100) -> sx=1.0, sy=2.0
    # Composed: sx=0.5, sy=2.0, off=(150, 50)
    # Table local: x=200, y=30, w=400, h=50 -> canvas (250, 110, 200, 100)
    # gridCol w=200 -> 100; tr h=25 -> 50
    slide_root = _xml(
        f"""
        <p:sld {NS_HEADER}>
          <p:cSld>
            <p:spTree>
              <p:grpSp>
                <p:nvGrpSpPr>
                  <p:cNvPr id="100" name="Outer Group"/>
                  <p:cNvGrpSpPr/><p:nvPr/>
                </p:nvGrpSpPr>
                <p:grpSpPr>
                  <a:xfrm>
                    <a:off x="{100 * EMU_PX}" y="{40 * EMU_PX}"/>
                    <a:ext cx="{400 * EMU_PX}" cy="{200 * EMU_PX}"/>
                    <a:chOff x="0" y="0"/>
                    <a:chExt cx="{800 * EMU_PX}" cy="{200 * EMU_PX}"/>
                  </a:xfrm>
                </p:grpSpPr>
                <p:grpSp>
                  <p:nvGrpSpPr>
                    <p:cNvPr id="101" name="Inner Group"/>
                    <p:cNvGrpSpPr/><p:nvPr/>
                  </p:nvGrpSpPr>
                  <p:grpSpPr>
                    <a:xfrm>
                      <a:off x="{200 * EMU_PX}" y="{50 * EMU_PX}"/>
                      <a:ext cx="{400 * EMU_PX}" cy="{200 * EMU_PX}"/>
                      <a:chOff x="{100 * EMU_PX}" y="{20 * EMU_PX}"/>
                      <a:chExt cx="{400 * EMU_PX}" cy="{100 * EMU_PX}"/>
                    </a:xfrm>
                  </p:grpSpPr>
                  <p:graphicFrame>
                    <p:nvGraphicFramePr>
                      <p:cNvPr id="102" name="Nested Table"/>
                      <p:cNvGraphicFramePr/><p:nvPr/>
                    </p:nvGraphicFramePr>
                    <p:xfrm>
                      <a:off x="{200 * EMU_PX}" y="{30 * EMU_PX}"/>
                      <a:ext cx="{400 * EMU_PX}" cy="{50 * EMU_PX}"/>
                    </p:xfrm>
                    <a:graphic>
                      <a:graphicData>
                        <a:tbl>
                          <a:tblGrid>
                            <a:gridCol w="{200 * EMU_PX}"/>
                            <a:gridCol w="{200 * EMU_PX}"/>
                          </a:tblGrid>
                          <a:tr h="{25 * EMU_PX}">
                            <a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody><a:tcPr/></a:tc>
                            <a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody><a:tcPr/></a:tc>
                          </a:tr>
                          <a:tr h="{25 * EMU_PX}">
                            <a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody><a:tcPr/></a:tc>
                            <a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody><a:tcPr/></a:tc>
                          </a:tr>
                        </a:tbl>
                      </a:graphicData>
                    </a:graphic>
                  </p:graphicFrame>
                </p:grpSp>
              </p:grpSp>
            </p:spTree>
          </p:cSld>
        </p:sld>
        """
    )

    parsed = tables.parse_tables_from_slide(slide_root, slide_width=960, slide_height=540)
    tbl_el = parsed["102"]
    assert tbl_el.group_id == "101"
    assert tbl_el.layout == BoundingBox(x=250, y=110, width=200, height=100, rotation=0)
    assert tbl_el.table.col_widths == [100, 100]
    assert tbl_el.table.row_heights == [50, 50]

    custom_box = BoundingBox(x=1, y=2, width=3, height=4)
    overridden = tables.parse_tables_from_slide(
        slide_root,
        slide_width=960,
        slide_height=540,
        group_transforms={"102": (0.0, 0.0, 1.0, 1.0)},
        layout_resolver=lambda _el, _sid: custom_box,
    )
    assert overridden["102"].layout == custom_box
    assert overridden["102"].table.col_widths == [200, 200]


def test_tables_helper_edge_cases() -> None:
    assert tables.get_canvas_transform(None, None) == (1.0, 0.0, 0.0)
    assert tables.get_canvas_transform(1920, None) == (0.5, 0.0, 0.0)
    assert tables.extract_layout_from_xfrm(None) is None
    assert tables.extract_layout_from_xfrm(_xml(f"<a:xfrm {NS_HEADER}/>")) is None

    xfrm = _xml(
        f'<a:xfrm {NS_HEADER}><a:off x="{10 * EMU_PX}" y="{20 * EMU_PX}"/>'
        f'<a:ext cx="{30 * EMU_PX}" cy="{40 * EMU_PX}"/></a:xfrm>'
    )
    assert tables.extract_layout_from_xfrm(xfrm) == BoundingBox(
        x=10, y=20, width=30, height=40, rotation=0
    )

    # Group without xfrm and table with missing gridCol@w / tr@h / cell without tcPr
    root = _xml(
        f"""
        <p:sld {NS_HEADER}>
          <p:cSld><p:spTree>
            <p:grpSp>
              <p:nvGrpSpPr><p:cNvPr id="70" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
              <p:grpSpPr/>
              <p:graphicFrame>
                <p:nvGraphicFramePr>
                  <p:cNvPr id="71" name="T"/>
                  <p:cNvGraphicFramePr/><p:nvPr/>
                </p:nvGraphicFramePr>
                <a:graphic><a:graphicData><a:tbl>
                  <a:tblGrid><a:gridCol/></a:tblGrid>
                  <a:tr><a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody></a:tc></a:tr>
                </a:tbl></a:graphicData></a:graphic>
              </p:graphicFrame>
            </p:grpSp>
          </p:spTree></p:cSld>
        </p:sld>
        """
    )
    parsed = tables.parse_tables_from_slide(root, scale_factor=1.0)
    assert parsed["71"].table.col_widths == [None]
    assert parsed["71"].table.row_heights == [None]
    assert parsed["71"].layout is None


# ---------------------------------------------------------------------------
# Pictures: blip resolution, AssetRef, borders, group transform, hyperlinks
# ---------------------------------------------------------------------------


def test_parse_pictures_from_slide_resolves_assets_borders_groups_and_links() -> None:
    slide_root = _xml(
        f"""
        <p:sld {NS_HEADER}>
          <p:cSld>
            <p:spTree>
              <p:grpSp>
                <p:nvGrpSpPr>
                  <p:cNvPr id="200" name="Pic Group"/>
                  <p:cNvGrpSpPr/><p:nvPr/>
                </p:nvGrpSpPr>
                <p:grpSpPr>
                  <a:xfrm>
                    <a:off x="{100 * EMU_PX}" y="{50 * EMU_PX}"/>
                    <a:ext cx="{400 * EMU_PX}" cy="{200 * EMU_PX}"/>
                    <a:chOff x="0" y="0"/>
                    <a:chExt cx="{200 * EMU_PX}" cy="{100 * EMU_PX}"/>
                  </a:xfrm>
                </p:grpSpPr>
                <p:pic>
                  <p:nvPicPr>
                    <p:cNvPr id="201" name="Picture 1" descr="earth-moon.png">
                      <a:hlinkClick r:id="" action="ppaction://customshow?id=3&amp;return=true"/>
                    </p:cNvPr>
                    <p:cNvPicPr/>
                    <p:nvPr/>
                  </p:nvPicPr>
                  <p:blipFill>
                    <a:blip r:embed="rId2"/>
                  </p:blipFill>
                  <p:spPr>
                    <a:xfrm rot="5400000">
                      <a:off x="{10 * EMU_PX}" y="{20 * EMU_PX}"/>
                      <a:ext cx="{50 * EMU_PX}" cy="{40 * EMU_PX}"/>
                    </a:xfrm>
                    <a:ln w="{2 * EMU_PX}">
                      <a:solidFill><a:schemeClr val="tx1"/></a:solidFill>
                      <a:prstDash val="sysDash"/>
                    </a:ln>
                  </p:spPr>
                </p:pic>
              </p:grpSp>
              <p:pic>
                <p:nvPicPr>
                  <p:cNvPr id="202" name="Broken"/><p:cNvPicPr/><p:nvPr/>
                </p:nvPicPr>
                <p:blipFill><a:blip r:embed="rId999"/></p:blipFill>
                <p:spPr/>
              </p:pic>
              <p:pic>
                <p:nvPicPr>
                  <p:cNvPr id="203" name="NoBlip"/><p:cNvPicPr/><p:nvPr/>
                </p:nvPicPr>
                <p:blipFill/>
                <p:spPr/>
              </p:pic>
            </p:spTree>
          </p:cSld>
        </p:sld>
        """
    )

    ref = AssetRef(
        id="image1.png",
        filename="image1.png",
        media_path="media/image1.png",
        width=800,
        height=600,
    )
    slide_ctx = SlideXmlContext(
        slide_number=1,
        part_path="ppt/slides/slide1.xml",
        rels_path="ppt/slides/_rels/slide1.xml.rels",
        xml_bytes=b"",
        root=slide_root,
        hidden=False,
        image_rels={"rId2": "image1.png"},
    )
    shows = {"3": CustomShowDef(id=3, name="CreationShow", slide_numbers=[5])}

    parsed = pictures.parse_pictures_from_slide(
        slide_ctx,
        custom_shows=shows,
        asset_ref_lookup=lambda fn: ref if fn == "image1.png" else None,
        slide_width=960,
        slide_height=540,
        shape_z_indices={"201": 4},
        theme_colors={"TEXT_1 (13)": "#000000"},
    )

    assert list(parsed.keys()) == ["201"]
    pic = parsed["201"]
    assert pic.shape_name == "Picture 1"
    assert pic.image == "image1.png"
    assert pic.asset_ref == ref
    assert pic.description == "earth-moon.png"
    assert pic.z_index == 4
    assert pic.group_id == "200"
    assert pic.layout == BoundingBox(x=120, y=90, width=100, height=80, rotation=90.0)
    assert pic.line is not None
    assert pic.line.width == 2
    assert pic.line.color == "#000000"
    assert pic.line.theme_color == "tx1"
    assert pic.line.dash == "sysDash"
    assert pic.hyperlink is not None
    assert pic.hyperlink.type == "customshow"
    assert pic.hyperlink.id == 3
    assert pic.hyperlink.name == "CreationShow"
    assert pic.hyperlink.return_here is True

    # Raw XmlElement input + custom layout_resolver + explicit group_transforms
    custom_box = BoundingBox(x=5, y=6, width=7, height=8)
    raw_parsed = pictures.parse_pictures_from_slide(
        slide_root,
        image_rels={"rId2": "image1.png"},
        layout_resolver=lambda _el, _sid: custom_box,
    )
    assert raw_parsed["201"].layout == custom_box

    override_parsed = pictures.parse_pictures_from_slide(
        slide_root,
        image_rels={"rId2": "image1.png"},
        slide_width=960,
        slide_height=540,
        group_transforms={"201": (0.0, 0.0, 1.0, 1.0)},
    )
    assert override_parsed["201"].layout == BoundingBox(
        x=10, y=20, width=50, height=40, rotation=90.0
    )


# ---------------------------------------------------------------------------
# Links & Custom Shows
# ---------------------------------------------------------------------------


def test_parse_custom_shows_and_hyperlink_resolution_variants() -> None:
    pres_root = _xml(
        f"""
        <p:presentation {NS_HEADER}>
          <p:sldIdLst>
            <p:sldId id="256" r:id="rId1"/>
            <p:sldId id="257" r:id="rId2"/>
            <p:sldId id="258" r:id="rId3"/>
          </p:sldIdLst>
          <p:custShowLst>
            <p:custShow name="Gen12.1" id="0">
              <p:sldLst><p:sld r:id="rId2"/></p:sldLst>
            </p:custShow>
            <p:custShow name="Invalid" id="abc">
              <p:sldLst><p:sld r:id="rId2"/></p:sldLst>
            </p:custShow>
            <p:custShow name="MultiPage" id="2">
              <p:sldLst><p:sld r:id="rId2"/><p:sld r:id="rId3"/></p:sldLst>
            </p:custShow>
          </p:custShowLst>
        </p:presentation>
        """
    )
    pres_rels = {
        "rId1": Relationship(
            "rId1", REL_TYPE_SLIDE, "slides/slide1.xml", None, "ppt/slides/slide1.xml"
        ),
        "rId2": Relationship(
            "rId2", REL_TYPE_SLIDE, "slides/slide2.xml", None, "ppt/slides/slide2.xml"
        ),
        "rId3": Relationship(
            "rId3", REL_TYPE_SLIDE, "slides/slide3.xml", None, "ppt/slides/slide3.xml"
        ),
    }

    shows, show_slides = links.parse_custom_shows(pres_root, pres_rels)
    assert list(shows.keys()) == ["0", "2"]
    assert shows["0"] == CustomShowDef(id=0, name="Gen12.1", slide_numbers=[2])
    assert shows["2"] == CustomShowDef(id=2, name="MultiPage", slide_numbers=[2, 3])
    assert show_slides == {2, 3}

    # Fallback parsing when p:sldIdLst is absent
    minimal_pres = _xml(
        f"""
        <p:presentation {NS_HEADER}>
          <p:custShowLst>
            <p:custShow name="OnlyShow" id="5">
              <p:sldLst><p:sld r:id="rId3"/></p:sldLst>
            </p:custShow>
          </p:custShowLst>
        </p:presentation>
        """
    )
    fallback_shows, fallback_slides = links.parse_custom_shows(minimal_pres, pres_rels)
    assert fallback_shows["5"].slide_numbers == [3]
    assert fallback_slides == {3}

    rels = {
        "rId10": Relationship(
            "rId10", REL_TYPE_SLIDE, "slide3.xml", None, "ppt/slides/slide3.xml"
        ),
        "rId11": Relationship(
            "rId11",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
            "https://www.biblegateway.com/passage/?search=Genesis+1",
            "External",
            None,
        ),
        "rId12": Relationship(
            "rId12",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
            "02-Physical_Spiritual.pptx",
            "External",
            None,
        ),
        "rId13": Relationship(
            "rId13",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
            "https://example.org/study",
            None,
            None,
        ),
    }

    # 1. Shape-level hlinksldjump overrides run-level URL
    sp_slide_jump = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr>
            <p:cNvPr id="1" name="Jump">
              <a:hlinkClick r:id="rId10" action="ppaction://hlinksldjump"/>
            </p:cNvPr>
            <p:cNvSpPr/><p:nvPr/>
          </p:nvSpPr>
          <p:txBody>
            <a:bodyPr/>
            <a:p><a:r><a:rPr><a:hlinkClick r:id="rId11"/></a:rPr><a:t>Link</a:t></a:r></a:p>
          </p:txBody>
        </p:sp>
        """
    )
    hl_jump = links.extract_hyperlink_from_element(
        sp_slide_jump, relationships=rels, slide_rels={"rId10": 3}, custom_shows=shows
    )
    assert hl_jump == Hyperlink(type="slide", slide_number=3)
    # Fallback via Relationship target when slide_rels omitted
    assert links.extract_hyperlink_from_element(
        sp_slide_jump, relationships=rels
    ) == Hyperlink(type="slide", slide_number=3)
    # Unresolved slide jump retains r_id
    assert links.extract_hyperlink_from_element(sp_slide_jump) == Hyperlink(
        type="slide", r_id="rId10"
    )

    all_hls = links.extract_all_hyperlinks_from_element(
        sp_slide_jump, relationships=rels, slide_rels={"rId10": 3}, custom_shows=shows
    )
    assert len(all_hls) == 2
    assert all_hls[1].type == "url"
    assert all_hls[1].url == "https://www.biblegateway.com/passage/?search=Genesis+1"

    # 2. Text-run external URL (including implicit https:// without TargetMode)
    sp_url = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr><p:cNvPr id="2" name="URL"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:txBody>
            <a:bodyPr/>
            <a:p><a:r><a:rPr><a:hlinkClick r:id="rId13"/></a:rPr><a:t>Study</a:t></a:r></a:p>
          </p:txBody>
        </p:sp>
        """
    )
    assert links.extract_hyperlink_from_element(sp_url, relationships=rels) == Hyperlink(
        type="url", url="https://example.org/study", r_id="rId13"
    )
    assert (
        links.extract_hyperlink_from_element(
            sp_url, relationships=rels, include_external_urls=False
        )
        is None
    )

    # 3. hlinkshowjump & hlinkpres actions
    sp_showjump = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr>
            <p:cNvPr id="3" name="Next">
              <a:hlinkClick action="ppaction://hlinkshowjump?jump=nextslide"/>
            </p:cNvPr>
            <p:cNvSpPr/><p:nvPr/>
          </p:nvSpPr>
        </p:sp>
        """
    )
    assert links.extract_hyperlink_from_element(sp_showjump) == Hyperlink(
        type="action", action="ppaction://hlinkshowjump?jump=nextslide"
    )

    sp_pres = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr>
            <p:cNvPr id="4" name="DeckLink">
              <a:hlinkClick r:id="rId12" action="ppaction://hlinkpres?slideindex=1"/>
            </p:cNvPr>
            <p:cNvSpPr/><p:nvPr/>
          </p:nvSpPr>
        </p:sp>
        """
    )
    assert links.extract_hyperlink_from_element(sp_pres, relationships=rels) == Hyperlink(
        type="action",
        action="ppaction://hlinkpres?slideindex=1",
        url="02-Physical_Spiritual.pptx",
    )

    # 4. Deferred resolve_hyperlink (slide, int-keyed customshow, and url)
    assert links.resolve_hyperlink(
        Hyperlink(type="slide", r_id="rId10"), slide_rels={"rId10": 3}
    ) == Hyperlink(type="slide", slide_number=3)
    int_shows = {2: CustomShowDef(id=2, name="MultiPage", slide_numbers=[2, 3])}
    assert links.resolve_hyperlink(
        Hyperlink(type="customshow", id=2), custom_shows=int_shows
    ).name == "MultiPage"
    assert links.resolve_hyperlink(
        Hyperlink(type="url", r_id="rId11"), relationships=rels
    ).url == "https://www.biblegateway.com/passage/?search=Genesis+1"


# ---------------------------------------------------------------------------
# Focal calibration & corpus spot-checks
# ---------------------------------------------------------------------------


def test_calibration_exodus_pictures_and_links(exodus_pptx: Path) -> None:
    arch = PptxArchive.from_source(exodus_pptx, load_media_dimensions=True)
    sw = round(arch.slide_width_emu / EMU_PX)
    sh = round(arch.slide_height_emu / EMU_PX)

    custom_shows, _ = links.parse_custom_shows_from_archive(arch)
    assert len(custom_shows) >= 25
    shows_by_name = {show.name: show for show in custom_shows.values()}
    assert "Genesis15.4-14" in shows_by_name
    gen_show = shows_by_name["Genesis15.4-14"]

    s1 = arch.get_slide(1)
    s1_by_id = {get_shape_id(sp): sp for sp in findall(s1.root, ".//p:sp")}
    hl_gen = links.extract_hyperlink_from_element(
        s1_by_id["6151"], slide_ctx=s1, custom_shows=custom_shows
    )
    assert hl_gen is not None
    assert hl_gen.type == "customshow"
    assert hl_gen.id == gen_show.id
    assert hl_gen.name == "Genesis15.4-14"
    assert hl_gen.return_here is True

    hl_lev = links.extract_hyperlink_from_element(
        s1_by_id["6158"], slide_ctx=s1, custom_shows=custom_shows
    )
    assert hl_lev is not None
    assert hl_lev.type == "slide"
    assert hl_lev.slide_number is not None
    assert 1 <= hl_lev.slide_number <= arch.total_slide_count

    s2 = arch.get_slide(2)
    pics = pictures.parse_pictures_from_slide(s2, archive=arch, slide_width=sw, slide_height=sh)
    assert "52" in pics
    water = pics["52"]
    assert water.image == "image1.png"
    assert water.description == "WaterLine.png"
    assert water.asset_ref is not None
    assert water.asset_ref.filename == "image1.png"
    assert water.layout is not None
    assert water.layout.x == 60
    assert water.layout.width == 840
    assert water.layout.height > 0


def test_calibration_physical_spiritual_pictures_and_links(physical_spiritual_pptx: Path) -> None:
    arch = PptxArchive.from_source(physical_spiritual_pptx, load_media_dimensions=True)
    sw = round(arch.slide_width_emu / EMU_PX)
    sh = round(arch.slide_height_emu / EMU_PX)

    custom_shows, _ = links.parse_custom_shows_from_archive(arch)
    assert len(custom_shows) >= 6
    shows_by_name = {show.name: show for show in custom_shows.values()}
    assert "Genesis1.1" in shows_by_name
    assert "1Corinthians15.40" in shows_by_name
    assert "Colossians1.15" in shows_by_name

    s1 = arch.get_slide(1)
    s1_by_id = {get_shape_id(sp): sp for sp in findall(s1.root, ".//p:sp")}
    hl_col = links.extract_hyperlink_from_element(
        s1_by_id["7180"], slide_ctx=s1, custom_shows=custom_shows
    )
    assert hl_col is not None and hl_col.type == "customshow" and hl_col.name == "Colossians1.15"

    # Locate the blue_earth picture slide resiliently by picture description across the deck
    earth = None
    for slide_ctx in arch.slides:
        pics = pictures.parse_pictures_from_slide(
            slide_ctx, archive=arch, slide_width=sw, slide_height=sh
        )
        for pic in pics.values():
            if pic.description == "blue_earth_1600x1200.jpg":
                earth = pic
                break
        if earth is not None:
            break
    assert earth is not None
    assert earth.description == "blue_earth_1600x1200.jpg"
    assert earth.asset_ref is not None
    assert earth.layout is not None
    assert earth.layout.width >= 800
    assert earth.layout.height >= 500


def test_corpus_passover_table_extraction(corpus_dir: Path) -> None:
    passover = corpus_dir / "16-Passover.pptx"
    if not passover.is_file():
        return
    arch = PptxArchive.from_source(passover, load_media_dimensions=False)
    sw = round(arch.slide_width_emu / EMU_PX)
    sh = round(arch.slide_height_emu / EMU_PX)
    s1 = arch.get_slide(1)

    parsed = tables.parse_tables_from_slide(s1.root, slide_width=sw, slide_height=sh)
    assert "4" in parsed
    tbl = parsed["4"]
    assert tbl.table.rows == 2
    assert tbl.table.cols == 7
    mon = tbl.table.cells[0][0]
    assert mon.text == "Mon"
    assert mon.font is not None
    assert mon.font.bold is True
    assert mon.font.font_name is None
    assert mon.font.wrap is None
    assert mon.borders is not None and mon.borders.left is not None
