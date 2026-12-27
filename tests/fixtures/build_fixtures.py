"""Deterministic generator for portable synthetic PPTX + MBS JSON + IR JSON golden fixtures."""

from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Emu, Inches, Pt

from hsu_extractor.formats.mbs_json import serialize_mbs_json
from hsu_extractor.formats.schema import validate_deck_document
from hsu_extractor.pptx.namespaces import A_NS, P14_NS, P_NS, R_NS, REL_NS, qn
from hsu_extractor.service.engine import DeckService

GOLDEN_DIR = Path(__file__).resolve().parent / "golden"
FIXED_ZIP_TIME = (2025, 1, 1, 0, 0, 0)

# 1280 x 720 px (16:9) -> scale factor 0.75 onto 960 x 540 canvas
SLIDE_W_IN = 13.333333333333334
SLIDE_H_IN = 7.5


def _new_presentation() -> Any:
    """Create a 16:9 widescreen python-pptx Presentation."""
    prs = Presentation()
    prs.slide_width = Emu(round(Inches(SLIDE_W_IN)))
    prs.slide_height = Emu(round(Inches(SLIDE_H_IN)))
    return prs


def _make_deterministic_png() -> bytes:
    """Create a small deterministic RGBA PNG image in memory."""
    img = Image.new("RGB", (16, 12), color=(0, 170, 255))
    buf = io.BytesIO()
    img.save(buf, format="PNG", optimize=False)
    return buf.getvalue()


def _normalize_zip_bytes(raw_pptx: bytes, mutator: Any = None) -> bytes:
    """Rewrite a PPTX zip archive with fixed timestamps and deterministic part ordering.

    Optionally calls ``mutator(parts: dict[str, bytes])`` to apply OOXML XML edits cleanly.
    """
    parts: dict[str, bytes] = {}
    with zipfile.ZipFile(io.BytesIO(raw_pptx), "r") as zin:
        for name in sorted(zin.namelist()):
            if not name.endswith("/"):
                parts[name] = zin.read(name)

    if mutator is not None:
        mutator(parts)

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name in sorted(parts.keys()):
            info = zipfile.ZipInfo(filename=name, date_time=FIXED_ZIP_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            zout.writestr(info, parts[name])
    return out.getvalue()


def _parse_xml(raw: bytes) -> etree._Element:
    return etree.fromstring(raw)


def _dump_xml(root: etree._Element) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _next_rid(rels_root: etree._Element) -> str:
    existing = {el.get("Id", "") for el in rels_root.findall(qn("rel:Relationship"))}
    idx = 1
    while f"rId{idx}" in existing:
        idx += 1
    return f"rId{idx}"


def _add_slide_rel(
    parts: dict[str, bytes],
    slide_num: int,
    *,
    rel_type: str,
    target: str,
) -> str:
    rels_path = f"ppt/slides/_rels/slide{slide_num}.xml.rels"
    if rels_path in parts:
        rels_root = _parse_xml(parts[rels_path])
    else:
        rels_root = etree.Element(f"{{{REL_NS}}}Relationships")
    r_id = _next_rid(rels_root)
    etree.SubElement(
        rels_root,
        f"{{{REL_NS}}}Relationship",
        Id=r_id,
        Type=rel_type,
        Target=target,
    )
    parts[rels_path] = _dump_xml(rels_root)
    return r_id


def _build_fixture_01_shapes_typography_scripture() -> bytes:
    """Fixture 1: shapes, Arial Black, bold dedup, inline wrap, scripture + highlight overlay."""
    prs = _new_presentation()
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)

    # 1. Display typography shape with Arial Black + MBS semantic fill/stroke
    box1 = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(0.4), Inches(5.0), Inches(0.9)
    )
    box1.name = "Title 1"
    box1.fill.solid()
    box1.fill.fore_color.rgb = RGBColor(0x00, 0xAA, 0xFF)
    box1.line.color.rgb = RGBColor(0xFD, 0x80, 0x17)
    box1.line.width = Pt(2)
    tf1 = box1.text_frame
    tf1.word_wrap = False
    p1 = tf1.paragraphs[0]
    r1 = p1.add_run()
    r1.text = "Genesis 1:1-3"
    r1.font.name = "Arial Black"
    r1.font.size = Pt(28)
    r1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # 2. Whole-block bold label (tests DEDUP_WHOLE_BOLD without spurious wrap)
    box2 = slide.shapes.add_textbox(Inches(6.2), Inches(0.4), Inches(2.5), Inches(0.6))
    box2.name = "Bold Label"
    tf2 = box2.text_frame
    tf2.word_wrap = False
    r2 = tf2.paragraphs[0].add_run()
    r2.text = "Creation"
    r2.font.name = "Arial"
    r2.font.size = Pt(24)
    r2.font.bold = True
    r2.font.color.rgb = RGBColor(0x00, 0x00, 0x00)

    # 3. Mixed inline markup box (partial bold + italic + line break -> INLINE_MARKUP_WRAP)
    box3 = slide.shapes.add_textbox(Inches(9.0), Inches(0.4), Inches(3.2), Inches(0.9))
    box3.name = "Mixed Markup"
    tf3 = box3.text_frame
    tf3.word_wrap = False
    p3a = tf3.paragraphs[0]
    r3a = p3a.add_run()
    r3a.text = "Moses"
    r3a.font.name = "Arial"
    r3a.font.size = Pt(20)
    r3a.font.bold = True
    p3b = tf3.add_paragraph()
    r3b = p3b.add_run()
    r3b.text = "Leader & Mediator"
    r3b.font.name = "Arial"
    r3b.font.size = Pt(16)
    r3b.font.italic = True

    # 4. Base scripture passage + stacked animated highlight overlay box
    base_box = slide.shapes.add_textbox(Inches(0.8), Inches(2.0), Inches(11.2), Inches(3.2))
    base_box.name = "Scripture Base"
    base_box.text_frame.word_wrap = True
    bp = base_box.text_frame.paragraphs[0]
    for txt, is_sup in [
        ("1", True),
        (" In the beginning God created the heavens and the earth. ", False),
        ("2", True),
        (" The earth was without form and void. (NKJV)", False),
    ]:
        run = bp.add_run()
        run.text = txt
        run.font.name = "Arial"
        run.font.size = Pt(24)
        run.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
        if is_sup:
            rpr = run._r.get_or_add_rPr()
            rpr.set("baseline", "30000")

    ov_box = slide.shapes.add_textbox(Inches(0.8), Inches(2.0), Inches(11.2), Inches(3.2))
    ov_box.name = "Scripture Overlay"
    ov_box.text_frame.word_wrap = True
    op = ov_box.text_frame.paragraphs[0]
    for txt, is_sup, is_u, is_b in [
        ("1", True, False, False),
        (" In the beginning God created the ", False, False, False),
        ("heavens", False, True, False),
        (" and the ", False, False, False),
        ("earth", False, False, True),
        (". ", False, False, False),
        ("2", True, False, False),
        (" The earth was without form and void. (NKJV)", False, False, False),
    ]:
        run = op.add_run()
        run.text = txt
        run.font.name = "Arial"
        run.font.size = Pt(24)
        run.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
        if is_u:
            run.font.underline = True
        if is_b:
            run.font.bold = True
        if is_sup:
            rpr = run._r.get_or_add_rPr()
            rpr.set("baseline", "30000")

    ov_id = str(ov_box.shape_id)

    buf = io.BytesIO()
    prs.save(buf)

    def _mutate(parts: dict[str, bytes]) -> None:
        # Ensure master p:titleStyle carries deterministic sz="4200" b="1" for inheritance tests.
        master_path = "ppt/slideMasters/slideMaster1.xml"
        if master_path in parts:
            master_xml = _parse_xml(parts[master_path])
            title_lvl1 = master_xml.find(
                f".//{{{P_NS}}}txStyles/{{{P_NS}}}titleStyle/{{{A_NS}}}lvl1pPr/{{{A_NS}}}defRPr"
            )
            if title_lvl1 is not None:
                title_lvl1.set("sz", "4200")
                title_lvl1.set("b", "1")
            parts[master_path] = _dump_xml(master_xml)

        slide_xml = _parse_xml(parts["ppt/slides/slide1.xml"])
        sp_tree = slide_xml.find(f".//{{{P_NS}}}spTree")
        assert sp_tree is not None

        # 5. Non-scripture ordinal superscript + ghost borderless <a:ln w="9525"><a:noFill/>
        ordinal_sp = etree.fromstring(f"""
        <p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:nvSpPr>
            <p:cNvPr id="80" name="Ordinal Label"/>
            <p:cNvSpPr txBox="1"/>
            <p:nvPr/>
          </p:nvSpPr>
          <p:spPr>
            <a:xfrm>
              <a:off x="731520" y="5120640"/>
              <a:ext cx="2286000" cy="548640"/>
            </a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            <a:noFill/>
            <a:ln w="9525"><a:noFill/><a:miter lim="800000"/></a:ln>
          </p:spPr>
          <p:txBody>
            <a:bodyPr wrap="none" anchor="ctr"/>
            <a:lstStyle/>
            <a:p>
              <a:pPr algn="ctr"/>
              <a:r><a:rPr sz="3200" b="1"/><a:t>1</a:t></a:r>
              <a:r><a:rPr sz="3200" b="1" baseline="30000"/><a:t>st</a:t></a:r>
              <a:r><a:rPr sz="3200" b="1"/><a:t> Adam</a:t></a:r>
            </a:p>
          </p:txBody>
        </p:sp>
        """)
        sp_tree.append(ordinal_sp)

        # 6. Shape inheriting font_size from <a:lstStyle> when run omits sz
        lst_sp = etree.fromstring(f"""
        <p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:nvSpPr>
            <p:cNvPr id="81" name="Inherited LstStyle Label"/>
            <p:cNvSpPr txBox="1"/>
            <p:nvPr/>
          </p:nvSpPr>
          <p:spPr>
            <a:xfrm>
              <a:off x="3200400" y="5120640"/>
              <a:ext cx="2286000" cy="548640"/>
            </a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            <a:noFill/>
          </p:spPr>
          <p:txBody>
            <a:bodyPr wrap="none" anchor="ctr"/>
            <a:lstStyle>
              <a:lvl1pPr>
                <a:defRPr sz="4800"><a:latin typeface="Arial"/></a:defRPr>
              </a:lvl1pPr>
            </a:lstStyle>
            <a:p>
              <a:r>
                <a:rPr b="1"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:rPr>
                <a:t>Heavens</a:t>
              </a:r>
            </a:p>
          </p:txBody>
        </p:sp>
        """)
        sp_tree.append(lst_sp)

        # 7. Title placeholder inheriting sz + bold from slide master <p:titleStyle>
        master_title_sp = etree.fromstring(f"""
        <p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:nvSpPr>
            <p:cNvPr id="82" name="Inherited Master Title"/>
            <p:cNvSpPr/>
            <p:nvPr><p:ph type="title"/></p:nvPr>
          </p:nvSpPr>
          <p:spPr>
            <a:xfrm>
              <a:off x="5760720" y="5120640"/>
              <a:ext cx="2743200" cy="548640"/>
            </a:xfrm>
            <a:noFill/>
          </p:spPr>
          <p:txBody>
            <a:bodyPr/>
            <a:lstStyle/>
            <a:p>
              <a:pPr algn="ctr"/>
              <a:r>
                <a:rPr><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:rPr>
                <a:t>Birthrights</a:t>
              </a:r>
            </a:p>
          </p:txBody>
        </p:sp>
        """)
        sp_tree.append(master_title_sp)

        # 8. Styled shape resolving fill from <p:style><a:fillRef idx="1001">
        fillref_sp = etree.fromstring(f"""
        <p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:nvSpPr>
            <p:cNvPr id="83" name="Style FillRef Box"/>
            <p:cNvSpPr/>
            <p:nvPr/>
          </p:nvSpPr>
          <p:spPr>
            <a:xfrm>
              <a:off x="8778240" y="5120640"/>
              <a:ext cx="2743200" cy="548640"/>
            </a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            <a:ln w="12700"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:ln>
          </p:spPr>
          <p:style>
            <a:fillRef idx="1001"><a:schemeClr val="lt2"/></a:fillRef>
          </p:style>
          <p:txBody>
            <a:bodyPr anchor="ctr"/>
            <a:lstStyle/>
            <a:p>
              <a:r><a:rPr sz="1800" b="1"/><a:t>Styled Card</a:t></a:r>
            </a:p>
          </p:txBody>
        </p:sp>
        """)
        sp_tree.append(fillref_sp)

        # Animate the overlay box on click 1 so overlay detection captures step/sequence.
        timing_xml = f"""
        <p:timing xmlns:p="{P_NS}">
          <p:tnLst>
            <p:par>
              <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
                <p:childTnLst>
                  <p:seq concurrent="1" nextAc="seek">
                    <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
                      <p:childTnLst>
                        <p:par>
                          <p:cTn id="3" fill="hold">
                            <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
                            <p:childTnLst>
                              <p:par>
                                <p:cTn id="4" fill="hold">
                                  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                                  <p:childTnLst>
                                    <p:par>
                                      <p:cTn id="5" presetID="10" presetClass="entr"
                                             presetSubtype="0" fill="hold"
                                             nodeType="clickEffect">
                                        <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                                        <p:childTnLst>
                                          <p:animEffect transition="in" filter="fade">
                                            <p:cBhvr>
                                              <p:cTn id="6" dur="500"/>
                                              <p:tgtEl><p:spTgt spid="{ov_id}"/></p:tgtEl>
                                            </p:cBhvr>
                                          </p:animEffect>
                                        </p:childTnLst>
                                      </p:cTn>
                                    </p:par>
                                  </p:childTnLst>
                                </p:cTn>
                              </p:par>
                            </p:childTnLst>
                          </p:cTn>
                        </p:par>
                      </p:childTnLst>
                    </p:cTn>
                  </p:seq>
                </p:childTnLst>
              </p:cTn>
            </p:par>
          </p:tnLst>
        </p:timing>
        """
        slide_xml.append(etree.fromstring(timing_xml))
        parts["ppt/slides/slide1.xml"] = _dump_xml(slide_xml)

    return _normalize_zip_bytes(buf.getvalue(), mutator=_mutate)


def _build_fixture_02_connectors_arcs_arrows() -> bytes:
    """Fixture 2: diagonal connectors, flips/rotation, bezier/preset arcs, and block arrows."""
    prs = _new_presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Straight block arrow (Up Arrow)
    up_arrow = slide.shapes.add_shape(
        MSO_SHAPE.UP_ARROW, Inches(8.8), Inches(1.2), Inches(0.8), Inches(2.4)
    )
    up_arrow.name = "Up Arrow 1"
    up_arrow.fill.solid()
    up_arrow.fill.fore_color.rgb = RGBColor(0x00, 0x00, 0xCC)

    # Curved block arrow (Curved Up Arrow)
    curved_arrow = slide.shapes.add_shape(
        MSO_SHAPE.CURVED_UP_ARROW, Inches(10.2), Inches(1.2), Inches(1.4), Inches(2.4)
    )
    curved_arrow.name = "Curved Up Arrow 1"
    curved_arrow.fill.solid()
    curved_arrow.fill.fore_color.rgb = RGBColor(0xB0, 0x1A, 0x1A)

    buf = io.BytesIO()
    prs.save(buf)

    def _mutate(parts: dict[str, bytes]) -> None:
        slide_xml = _parse_xml(parts["ppt/slides/slide1.xml"])
        sp_tree = slide_xml.find(f".//{{{P_NS}}}spTree")
        assert sp_tree is not None

        # 1. Diagonal straightConnector1 with flipH="1" + triangle tailEnd
        cxn1 = etree.fromstring(f"""
        <p:cxnSp xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:nvCxnSpPr>
            <p:cNvPr id="50" name="Diagonal Connector FlipH"/>
            <p:cNvCxnSpPr/>
            <p:nvPr/>
          </p:nvCxnSpPr>
          <p:spPr>
            <a:xfrm flipH="1">
              <a:off x="914400" y="914400"/>
              <a:ext cx="1828800" cy="914400"/>
            </a:xfrm>
            <a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>
            <a:ln w="38100" cap="rnd">
              <a:solidFill><a:srgbClr val="0000CC"/></a:solidFill>
              <a:tailEnd type="triangle" w="med" len="med"/>
            </a:ln>
          </p:spPr>
        </p:cxnSp>
        """)
        sp_tree.append(cxn1)

        # 2. Diagonal straightConnector1 with flipV="1", rot=90deg, oval/stealth ends, dash
        cxn2 = etree.fromstring(f"""
        <p:cxnSp xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:nvCxnSpPr>
            <p:cNvPr id="51" name="Rotated Connector Markers"/>
            <p:cNvCxnSpPr/>
            <p:nvPr/>
          </p:nvCxnSpPr>
          <p:spPr>
            <a:xfrm rot="5400000" flipV="1">
              <a:off x="914400" y="2743200"/>
              <a:ext cx="1828800" cy="914400"/>
            </a:xfrm>
            <a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>
            <a:ln w="25400">
              <a:solidFill><a:srgbClr val="000000"/></a:solidFill>
              <a:prstDash val="sysDash"/>
              <a:headEnd type="oval" w="med" len="med"/>
              <a:tailEnd type="stealth" w="lg" len="lg"/>
            </a:ln>
          </p:spPr>
        </p:cxnSp>
        """)
        sp_tree.append(cxn2)

        # 3. Freeform cubic-bezier open arc (a:custGeom)
        cust_arc = etree.fromstring(f"""
        <p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:nvSpPr>
            <p:cNvPr id="52" name="Bezier Arc 1"/>
            <p:cNvSpPr/>
            <p:nvPr/>
          </p:nvSpPr>
          <p:spPr>
            <a:xfrm>
              <a:off x="3657600" y="914400"/>
              <a:ext cx="2743200" cy="1371600"/>
            </a:xfrm>
            <a:custGeom>
              <a:avLst/>
              <a:gdLst/>
              <a:ahLst/>
              <a:cxnLst/>
              <a:pathLst>
                <a:path w="21600" h="21600" fill="none">
                  <a:moveTo><a:pt x="0" y="21600"/></a:moveTo>
                  <a:cubicBezTo>
                    <a:pt x="5400" y="0"/>
                    <a:pt x="16200" y="0"/>
                    <a:pt x="21600" y="21600"/>
                  </a:cubicBezTo>
                </a:path>
              </a:pathLst>
            </a:custGeom>
            <a:ln w="38100">
              <a:solidFill><a:srgbClr val="FD8017"/></a:solidFill>
              <a:tailEnd type="triangle"/>
            </a:ln>
          </p:spPr>
        </p:sp>
        """)
        sp_tree.append(cust_arc)

        # 4. Preset prst="arc" with large sweep (>180 deg)
        preset_arc = etree.fromstring(f"""
        <p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:nvSpPr>
            <p:cNvPr id="53" name="Preset Arc Large"/>
            <p:cNvSpPr/>
            <p:nvPr/>
          </p:nvSpPr>
          <p:spPr>
            <a:xfrm>
              <a:off x="3657600" y="3200400"/>
              <a:ext cx="1828800" cy="1828800"/>
            </a:xfrm>
            <a:prstGeom prst="arc">
              <a:avLst>
                <a:gd name="adj1" fmla="val 10800000"/>
                <a:gd name="adj2" fmla="val 5400000"/>
              </a:avLst>
            </a:prstGeom>
            <a:ln w="25400">
              <a:solidFill><a:srgbClr val="00AAFF"/></a:solidFill>
              <a:tailEnd type="triangle"/>
            </a:ln>
          </p:spPr>
        </p:sp>
        """)
        sp_tree.append(preset_arc)

        parts["ppt/slides/slide1.xml"] = _dump_xml(slide_xml)

    return _normalize_zip_bytes(buf.getvalue(), mutator=_mutate)


def _build_fixture_03_groups_tables_pictures() -> bytes:
    """Fixture 3: nested group containing table + picture with border/hyperlink + hidden slide."""
    prs = _new_presentation()
    blank = prs.slide_layouts[6]
    slide1 = prs.slides.add_slide(blank)
    slide2 = prs.slides.add_slide(blank)

    # Add deterministic PNG via python-pptx so OPC content types and media relationships are valid.
    png_bytes = _make_deterministic_png()
    pic = slide1.shapes.add_picture(
        io.BytesIO(png_bytes), Inches(1.0), Inches(1.0), Inches(2.0), Inches(1.5)
    )
    pic.name = "Grouped Photo"

    # Slide 2 has a simple shape that we'll wrap inside a group on a hidden slide.
    s2_box = slide2.shapes.add_textbox(Inches(1.0), Inches(1.0), Inches(4.0), Inches(0.8))
    s2_box.name = "Hidden Grouped Label"
    r = s2_box.text_frame.paragraphs[0].add_run()
    r.text = "Linked Drill Detail"
    r.font.name = "Arial"
    r.font.size = Pt(24)

    buf = io.BytesIO()
    prs.save(buf)

    def _mutate(parts: dict[str, bytes]) -> None:
        # Mark slide 2 hidden (show="0")
        s2_xml = _parse_xml(parts["ppt/slides/slide2.xml"])
        s2_xml.set("show", "0")
        parts["ppt/slides/slide2.xml"] = _dump_xml(s2_xml)

        # Add slide-jump relationship from slide 1 -> slide 2
        jump_rid = _add_slide_rel(
            parts,
            1,
            rel_type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
            target="slide2.xml",
        )

        # Wrap the picture + a new a:tbl graphicFrame inside a scaled & offset p:grpSp on slide 1
        s1_xml = _parse_xml(parts["ppt/slides/slide1.xml"])
        sp_tree = s1_xml.find(f".//{{{P_NS}}}spTree")
        assert sp_tree is not None

        pic_elem = sp_tree.find(f"{{{P_NS}}}pic")
        assert pic_elem is not None
        sp_tree.remove(pic_elem)

        # Set descr, border, and slide-jump hyperlink on the picture
        pic_cnvpr = pic_elem.find(f".//{{{P_NS}}}cNvPr")
        assert pic_cnvpr is not None
        pic_cnvpr.set("descr", "Sample diagram image")
        etree.SubElement(
            pic_cnvpr,
            f"{{{A_NS}}}hlinkClick",
            {f"{{{R_NS}}}id": jump_rid, "action": "ppaction://hlinksldjump"},
        )
        pic_sppr = pic_elem.find(f"{{{P_NS}}}spPr")
        assert pic_sppr is not None
        pic_xfrm = pic_sppr.find(f"{{{A_NS}}}xfrm")
        assert pic_xfrm is not None
        pic_off = pic_xfrm.find(f"{{{A_NS}}}off")
        pic_ext = pic_xfrm.find(f"{{{A_NS}}}ext")
        assert pic_off is not None and pic_ext is not None
        # Local coordinates inside group child space (chExt=9144000x4572000 -> 0.5x scale)
        pic_off.set("x", "0")
        pic_off.set("y", "0")
        pic_ext.set("cx", "3657600")
        pic_ext.set("cy", "2743200")
        pic_ln = etree.SubElement(pic_sppr, f"{{{A_NS}}}ln", w="28575")
        pic_sf = etree.SubElement(pic_ln, f"{{{A_NS}}}solidFill")
        etree.SubElement(pic_sf, f"{{{A_NS}}}srgbClr", val="000000")

        # Build an a:tbl graphicFrame inside the same group (testing GROUP_TABLE_TRANSFORM)
        tbl_elem = etree.fromstring(f"""
        <p:graphicFrame xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:nvGraphicFramePr>
            <p:cNvPr id="70" name="Calendar Grid"/>
            <p:cNvGraphicFramePr/>
            <p:nvPr/>
          </p:nvGraphicFramePr>
          <p:xfrm>
            <a:off x="4572000" y="0"/>
            <a:ext cx="4572000" cy="2743200"/>
          </p:xfrm>
          <a:graphic>
            <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
              <a:tbl>
                <a:tblPr/>
                <a:tblGrid>
                  <a:gridCol w="2286000"/>
                  <a:gridCol w="2286000"/>
                </a:tblGrid>
                <a:tr h="1371600">
                  <a:tc gridSpan="2">
                    <a:txBody>
                      <a:bodyPr/>
                      <a:lstStyle/>
                      <a:p>
                        <a:pPr algn="ctr"/>
                        <a:r>
                          <a:rPr sz="2400" b="1">
                            <a:solidFill><a:srgbClr val="000000"/></a:solidFill>
                            <a:latin typeface="Arial"/>
                          </a:rPr>
                          <a:t>Week Header</a:t>
                        </a:r>
                      </a:p>
                    </a:txBody>
                    <a:tcPr anchor="ctr">
                      <a:lnL w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnL>
                      <a:lnR w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnR>
                      <a:lnT w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnT>
                      <a:lnB w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnB>
                      <a:solidFill><a:srgbClr val="E8E8E8"/></a:solidFill>
                    </a:tcPr>
                  </a:tc>
                  <a:tc hMerge="1">
                    <a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>
                    <a:tcPr/>
                  </a:tc>
                </a:tr>
                <a:tr h="1371600">
                  <a:tc>
                    <a:txBody>
                      <a:bodyPr/>
                      <a:lstStyle/>
                      <a:p>
                        <a:pPr algn="l"/>
                        <a:r>
                          <a:rPr sz="1800">
                            <a:solidFill><a:srgbClr val="000000"/></a:solidFill>
                          </a:rPr>
                          <a:t>Day 1</a:t>
                        </a:r>
                        <a:br/>
                        <a:r>
                          <a:rPr sz="1800">
                            <a:solidFill><a:srgbClr val="000000"/></a:solidFill>
                          </a:rPr>
                          <a:t>Light</a:t>
                        </a:r>
                      </a:p>
                    </a:txBody>
                    <a:tcPr anchor="t">
                      <a:lnL w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnL>
                      <a:lnB w="12700"><a:noFill/></a:lnB>
                    </a:tcPr>
                  </a:tc>
                  <a:tc>
                    <a:txBody>
                      <a:bodyPr/>
                      <a:lstStyle/>
                      <a:p>
                        <a:r>
                          <a:rPr sz="1800">
                            <a:solidFill><a:srgbClr val="0000CC"/></a:solidFill>
                          </a:rPr>
                          <a:t>Day 2</a:t>
                        </a:r>
                      </a:p>
                    </a:txBody>
                    <a:tcPr/>
                  </a:tc>
                </a:tr>
              </a:tbl>
            </a:graphicData>
          </a:graphic>
        </p:graphicFrame>
        """)

        # Outer group: off=(914400,914400) ext=(4572000,2286000) chExt=(9144000,4572000) -> 0.5x
        grp = etree.fromstring(f"""
        <p:grpSp xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:nvGrpSpPr>
            <p:cNvPr id="60" name="Media And Grid Group"/>
            <p:cNvGrpSpPr/>
            <p:nvPr/>
          </p:nvGrpSpPr>
          <p:grpSpPr>
            <a:xfrm>
              <a:off x="914400" y="914400"/>
              <a:ext cx="4572000" cy="2286000"/>
              <a:chOff x="0" y="0"/>
              <a:chExt cx="9144000" cy="4572000"/>
            </a:xfrm>
          </p:grpSpPr>
        </p:grpSp>
        """)
        grp.append(pic_elem)
        grp.append(tbl_elem)
        sp_tree.append(grp)
        parts["ppt/slides/slide1.xml"] = _dump_xml(s1_xml)

    return _normalize_zip_bytes(buf.getvalue(), mutator=_mutate)


def _build_fixture_04_animations_links_hidden() -> bytes:
    """Fixture 4: click/with/after delays, entrance/exit/motion, bg/transition, custom shows."""
    prs = _new_presentation()
    blank = prs.slide_layouts[6]
    slide1 = prs.slides.add_slide(blank)
    slide2 = prs.slides.add_slide(blank)
    slide3 = prs.slides.add_slide(blank)

    # Slide 1 shapes
    s1_a = slide1.shapes.add_textbox(Inches(1.0), Inches(0.8), Inches(3.2), Inches(0.7))
    s1_a.name = "Drill Trigger"
    ra = s1_a.text_frame.paragraphs[0].add_run()
    ra.text = "Open Custom Show"
    ra.font.name = "Arial"
    ra.font.size = Pt(24)
    ra.font.bold = True

    s1_b = slide1.shapes.add_textbox(Inches(1.0), Inches(2.0), Inches(3.2), Inches(0.7))
    s1_b.name = "After Delayed Box"
    rb = s1_b.text_frame.paragraphs[0].add_run()
    rb.text = "Jump to Slide 3"
    rb.font.name = "Arial"
    rb.font.size = Pt(20)

    s1_c = slide1.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(1.0), Inches(3.4), Inches(2.0), Inches(0.8)
    )
    s1_c.name = "Moving Card"
    s1_c.fill.solid()
    s1_c.fill.fore_color.rgb = RGBColor(0x00, 0xAA, 0xFF)
    rc = s1_c.text_frame.paragraphs[0].add_run()
    rc.text = "Moves Right"
    rc.font.name = "Arial"
    rc.font.size = Pt(18)

    # Slide 2 (hidden, part of DrillShow)
    s2_a = slide2.shapes.add_textbox(Inches(1.0), Inches(1.0), Inches(5.0), Inches(0.8))
    s2_a.name = "Drill Page 1"
    r2a = s2_a.text_frame.paragraphs[0].add_run()
    r2a.text = "Drill Slide 1 -> Next"
    r2a.font.name = "Arial"
    r2a.font.size = Pt(24)

    # Slide 3 (hidden, part of DrillShow)
    s3_a = slide3.shapes.add_textbox(Inches(1.0), Inches(1.0), Inches(5.0), Inches(0.8))
    s3_a.name = "Drill Page 2"
    r3a = s3_a.text_frame.paragraphs[0].add_run()
    r3a.text = "Drill Slide 2 -> Return"
    r3a.font.name = "Arial"
    r3a.font.size = Pt(24)

    id_a = str(s1_a.shape_id)
    id_b = str(s1_b.shape_id)
    id_c = str(s1_c.shape_id)

    buf = io.BytesIO()
    prs.save(buf)

    def _mutate(parts: dict[str, bytes]) -> None:
        # 1. Mark slides 2 and 3 hidden
        for sn in (2, 3):
            sx = _parse_xml(parts[f"ppt/slides/slide{sn}.xml"])
            sx.set("show", "0")
            parts[f"ppt/slides/slide{sn}.xml"] = _dump_xml(sx)

        # 2. Register custom show "DrillShow" (id=0 -> slides [2, 3]) in presentation.xml
        pres_xml = _parse_xml(parts["ppt/presentation.xml"])
        sld_ids = pres_xml.findall(f".//{{{P_NS}}}sldId")
        rid_s2 = sld_ids[1].get(f"{{{R_NS}}}id")
        rid_s3 = sld_ids[2].get(f"{{{R_NS}}}id")
        assert rid_s2 and rid_s3
        cust_lst = etree.SubElement(pres_xml, f"{{{P_NS}}}custShowLst")
        cust = etree.SubElement(cust_lst, f"{{{P_NS}}}custShow", name="DrillShow", id="0")
        sld_lst = etree.SubElement(cust, f"{{{P_NS}}}sldLst")
        etree.SubElement(sld_lst, f"{{{P_NS}}}sld", {f"{{{R_NS}}}id": rid_s2})
        etree.SubElement(sld_lst, f"{{{P_NS}}}sld", {f"{{{R_NS}}}id": rid_s3})
        parts["ppt/presentation.xml"] = _dump_xml(pres_xml)

        # 3. Wire slide-jump relationships: slide1 -> slide3, slide2 -> slide3, slide3 -> slide1
        rel_type_slide = (
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
        )
        s1_to_s3_rid = _add_slide_rel(parts, 1, rel_type=rel_type_slide, target="slide3.xml")
        s2_to_s3_rid = _add_slide_rel(parts, 2, rel_type=rel_type_slide, target="slide3.xml")
        s3_to_s1_rid = _add_slide_rel(parts, 3, rel_type=rel_type_slide, target="slide1.xml")

        # Attach hyperlinks on slide 2 and slide 3
        for sn, rid in ((2, s2_to_s3_rid), (3, s3_to_s1_rid)):
            sx = _parse_xml(parts[f"ppt/slides/slide{sn}.xml"])
            cnv = sx.find(f".//{{{P_NS}}}sp/{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
            assert cnv is not None
            etree.SubElement(
                cnv,
                f"{{{A_NS}}}hlinkClick",
                {f"{{{R_NS}}}id": rid, "action": "ppaction://hlinksldjump"},
            )
            parts[f"ppt/slides/slide{sn}.xml"] = _dump_xml(sx)

        # 4. Enrich slide 1: p:bg, p:transition, hyperlinks, animated group, and rich p:timing
        s1_xml = _parse_xml(parts["ppt/slides/slide1.xml"])
        c_sld = s1_xml.find(f"{{{P_NS}}}cSld")
        assert c_sld is not None
        bg_elem = etree.fromstring(f"""
        <p:bg xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:bgPr>
            <a:solidFill><a:srgbClr val="E8E8E8"/></a:solidFill>
            <a:effectLst/>
          </p:bgPr>
        </p:bg>
        """)
        c_sld.insert(0, bg_elem)

        # Attach customshow hyperlink to Drill Trigger and hlinksldjump to After Delayed Box
        for sp in s1_xml.findall(f".//{{{P_NS}}}sp"):
            cnv = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
            if cnv is None:
                continue
            if cnv.get("id") == id_a:
                etree.SubElement(
                    cnv,
                    f"{{{A_NS}}}hlinkClick",
                    action="ppaction://customshow?id=0&return=true",
                )
            elif cnv.get("id") == id_b:
                etree.SubElement(
                    cnv,
                    f"{{{A_NS}}}hlinkClick",
                    {f"{{{R_NS}}}id": s1_to_s3_rid, "action": "ppaction://hlinksldjump"},
                )

        # Add an animated group (id=90) with 2 child shapes (91, 92)
        sp_tree = s1_xml.find(f".//{{{P_NS}}}spTree")
        assert sp_tree is not None
        anim_grp = etree.fromstring(f"""
        <p:grpSp xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:nvGrpSpPr>
            <p:cNvPr id="90" name="Animated Group"/>
            <p:cNvGrpSpPr/>
            <p:nvPr/>
          </p:nvGrpSpPr>
          <p:grpSpPr>
            <a:xfrm>
              <a:off x="5486400" y="914400"/>
              <a:ext cx="3657600" cy="1828800"/>
              <a:chOff x="0" y="0"/>
              <a:chExt cx="3657600" cy="1828800"/>
            </a:xfrm>
          </p:grpSpPr>
          <p:sp>
            <p:nvSpPr><p:cNvPr id="91" name="Group Child A"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
            <p:spPr>
              <a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            </p:spPr>
            <p:txBody>
              <a:bodyPr/><a:lstStyle/>
              <a:p><a:r><a:rPr sz="1800"/><a:t>Child A</a:t></a:r></a:p>
            </p:txBody>
          </p:sp>
          <p:sp>
            <p:nvSpPr><p:cNvPr id="92" name="Group Child B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
            <p:spPr>
              <a:xfrm><a:off x="0" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            </p:spPr>
            <p:txBody>
              <a:bodyPr/><a:lstStyle/>
              <a:p><a:r><a:rPr sz="1800"/><a:t>Child B</a:t></a:r></a:p>
            </p:txBody>
          </p:sp>
        </p:grpSp>
        """)
        sp_tree.append(anim_grp)

        # Slide transition (p:transition wipe right, p14:dur=400)
        trans = etree.fromstring(f"""
        <p:transition xmlns:p="{P_NS}" xmlns:p14="{P14_NS}" spd="med" p14:dur="400" advClick="1">
          <p:wipe dir="r"/>
        </p:transition>
        """)
        s1_xml.append(trans)

        # Rich mainSeq timing:
        # Click 1: id_a (fly-up, dur=500) + with group 90 (fade, dur=500)
        #          + afterGroup(500ms) -> id_b (after, local 250ms = 750ms total, wipe-down 750ms)
        # Click 2: id_c (fade, 500ms) + sibling p:animMotion (dx=+0.25, dy=-0.1, dur=1000ms)
        # Click 3: id_a exit (fade, presetID=10)
        timing_xml = f"""
        <p:timing xmlns:p="{P_NS}">
          <p:tnLst>
            <p:par>
              <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
                <p:childTnLst>
                  <p:seq concurrent="1" nextAc="seek">
                    <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
                      <p:childTnLst>
                        <p:par>
                          <p:cTn id="3" fill="hold">
                            <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
                            <p:childTnLst>
                              <p:par>
                                <p:cTn id="4" fill="hold" nodeType="withGroup">
                                  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                                  <p:childTnLst>
                                    <p:par>
                                      <p:cTn id="5" presetID="2" presetClass="entr"
                                             presetSubtype="4" fill="hold"
                                             nodeType="clickEffect">
                                        <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                                        <p:childTnLst>
                                          <p:anim calcmode="lin" valueType="num">
                                            <p:cBhvr>
                                              <p:cTn id="6" dur="500" decel="100000"/>
                                              <p:tgtEl><p:spTgt spid="{id_a}"/></p:tgtEl>
                                            </p:cBhvr>
                                          </p:anim>
                                        </p:childTnLst>
                                      </p:cTn>
                                    </p:par>
                                    <p:par>
                                      <p:cTn id="7" presetID="10" presetClass="entr"
                                             presetSubtype="0" fill="hold"
                                             nodeType="withEffect">
                                        <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                                        <p:childTnLst>
                                          <p:animEffect transition="in" filter="fade">
                                            <p:cBhvr>
                                              <p:cTn id="8" dur="500"/>
                                              <p:tgtEl><p:spTgt spid="90"/></p:tgtEl>
                                            </p:cBhvr>
                                          </p:animEffect>
                                        </p:childTnLst>
                                      </p:cTn>
                                    </p:par>
                                  </p:childTnLst>
                                </p:cTn>
                              </p:par>
                              <p:par>
                                <p:cTn id="9" fill="hold" nodeType="afterGroup">
                                  <p:stCondLst><p:cond delay="500"/></p:stCondLst>
                                  <p:childTnLst>
                                    <p:par>
                                      <p:cTn id="10" presetID="22" presetClass="entr"
                                             presetSubtype="1" fill="hold"
                                             nodeType="afterEffect">
                                        <p:stCondLst><p:cond delay="250"/></p:stCondLst>
                                        <p:childTnLst>
                                          <p:animEffect transition="in" filter="wipe(up)">
                                            <p:cBhvr>
                                              <p:cTn id="11" dur="750"/>
                                              <p:tgtEl><p:spTgt spid="{id_b}"/></p:tgtEl>
                                            </p:cBhvr>
                                          </p:animEffect>
                                        </p:childTnLst>
                                      </p:cTn>
                                    </p:par>
                                  </p:childTnLst>
                                </p:cTn>
                              </p:par>
                            </p:childTnLst>
                          </p:cTn>
                        </p:par>
                        <p:par>
                          <p:cTn id="12" fill="hold">
                            <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
                            <p:childTnLst>
                              <p:par>
                                <p:cTn id="13" presetID="10" presetClass="entr" presetSubtype="0"
                                       fill="hold" nodeType="clickEffect">
                                  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                                  <p:childTnLst>
                                    <p:animEffect transition="in" filter="fade">
                                      <p:cBhvr>
                                        <p:cTn id="14" dur="500"/>
                                        <p:tgtEl><p:spTgt spid="{id_c}"/></p:tgtEl>
                                      </p:cBhvr>
                                    </p:animEffect>
                                  </p:childTnLst>
                                </p:cTn>
                              </p:par>
                              <p:par>
                                <p:cTn id="15" presetID="0" presetClass="path" presetSubtype="0"
                                       fill="hold" nodeType="withEffect">
                                  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                                  <p:childTnLst>
                                    <p:animMotion origin="layout" path="M 0 0 L 0.25 -0.1 E"
                                                  pathEditMode="relative">
                                      <p:cBhvr>
                                        <p:cTn id="16" dur="1000" accel="50000" decel="50000"/>
                                        <p:tgtEl><p:spTgt spid="{id_c}"/></p:tgtEl>
                                      </p:cBhvr>
                                    </p:animMotion>
                                  </p:childTnLst>
                                </p:cTn>
                              </p:par>
                            </p:childTnLst>
                          </p:cTn>
                        </p:par>
                        <p:par>
                          <p:cTn id="17" fill="hold">
                            <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
                            <p:childTnLst>
                              <p:par>
                                <p:cTn id="18" presetID="10" presetClass="exit" presetSubtype="0"
                                       fill="hold" nodeType="clickEffect">
                                  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                                  <p:childTnLst>
                                    <p:animEffect transition="out" filter="fade">
                                      <p:cBhvr>
                                        <p:cTn id="19" dur="500"/>
                                        <p:tgtEl><p:spTgt spid="{id_a}"/></p:tgtEl>
                                      </p:cBhvr>
                                    </p:animEffect>
                                  </p:childTnLst>
                                </p:cTn>
                              </p:par>
                            </p:childTnLst>
                          </p:cTn>
                        </p:par>
                      </p:childTnLst>
                    </p:cTn>
                  </p:seq>
                </p:childTnLst>
              </p:cTn>
            </p:par>
          </p:tnLst>
        </p:timing>
        """
        s1_xml.append(etree.fromstring(timing_xml))
        parts["ppt/slides/slide1.xml"] = _dump_xml(s1_xml)

    return _normalize_zip_bytes(buf.getvalue(), mutator=_mutate)


FIXTURE_BUILDERS = {
    "01_shapes_typography_scripture": _build_fixture_01_shapes_typography_scripture,
    "02_connectors_arcs_arrows": _build_fixture_02_connectors_arcs_arrows,
    "03_groups_tables_pictures": _build_fixture_03_groups_tables_pictures,
    "04_animations_links_hidden": _build_fixture_04_animations_links_hidden,
}


def build_all_fixtures(output_dir: Path = GOLDEN_DIR) -> list[Path]:
    """Generate all portable synthetic .pptx, .mbs.json, and .ir.json golden fixture files."""
    output_dir.mkdir(parents=True, exist_ok=True)
    service = DeckService()
    written: list[Path] = []

    for name, builder in FIXTURE_BUILDERS.items():
        pptx_bytes = builder()
        pptx_name = f"{name}.pptx"
        pptx_path = output_dir / pptx_name
        pptx_path.write_bytes(pptx_bytes)

        # Extract via stream/bytes so golden outputs are 100% machine-independent (no local path).
        result = service.extract(pptx_bytes, file_name=pptx_name)
        validated_doc = validate_deck_document(result.document.model_dump(mode="python"))

        mbs_payload = serialize_mbs_json(validated_doc, include_mbs_extensions=True)
        mbs_path = output_dir / f"{name}.mbs.json"
        mbs_path.write_text(
            json.dumps(mbs_payload, indent=2, ensure_ascii=False) + "\n",
            encoding="utf-8",
        )

        ir_path = output_dir / f"{name}.ir.json"
        ir_path.write_text(
            validated_doc.model_dump_json(indent=2) + "\n",
            encoding="utf-8",
        )
        written.extend([pptx_path, mbs_path, ir_path])

    return written


if __name__ == "__main__":
    files = build_all_fixtures()
    for path in files:
        print(f"Generated {path.relative_to(Path.cwd())}")
