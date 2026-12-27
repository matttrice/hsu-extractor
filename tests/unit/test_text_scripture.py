"""Unit tests for pure lxml text extraction, typography upgrades, and scripture analysis."""

from __future__ import annotations

import ast
from pathlib import Path

import pytest
from lxml import etree

from hsu_extractor.domain.elements import Hyperlink, ShapeElement
from hsu_extractor.domain.geometry import BoundingBox, LineEndpoints, Point2D
from hsu_extractor.domain.styles import AnimationSpec, FontSpec
from hsu_extractor.pptx import links, scripture, tables, text
from hsu_extractor.pptx.archive import PptxArchive
from hsu_extractor.pptx.namespaces import (
    A_NS,
    P_NS,
    R_NS,
    find,
    findall,
    get_shape_id,
    get_shape_name,
)

NS_HEADER = f'xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}"'


def _xml(fragment: str) -> etree._Element:
    return etree.fromstring(fragment.encode("utf-8"))


# ---------------------------------------------------------------------------
# Pure OOXML boundary check
# ---------------------------------------------------------------------------


def test_text_and_scripture_zero_pptx_imports() -> None:
    """text.py and scripture.py must never import python-pptx."""
    pkg_dir = Path(__file__).resolve().parents[2] / "src" / "hsu_extractor" / "pptx"
    for filename in ("text.py", "scripture.py"):
        tree = ast.parse((pkg_dir / filename).read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    assert not alias.name.startswith("pptx"), f"{filename} imports {alias.name}"
            elif isinstance(node, ast.ImportFrom):
                mod = node.module or ""
                assert not mod.startswith("pptx"), f"{filename} imports from {mod}"


# ---------------------------------------------------------------------------
# Unicode normalization, color resolution, and font scaling (UNIFIED_FONT_SCALE)
# ---------------------------------------------------------------------------


def test_normalize_unicode_text_preserves_meaning_and_normalizes_symbols() -> None:
    raw = (
        "\u201cHello\u201d\u00a0\u2018world\u2019 \u2013 1\u20133 \u2014 "
        "wait\u2026 \u22ef a-->b c->>d e->f g=>h\r\nline2\x0bline3\rline4 \uf0e8"
    )
    normalized = text.normalize_unicode_text(raw)
    expected = (
        '"Hello" \'world\' - 1-3 -- wait... ... '
        "a→b c→d e→f g⇒h\nline2\nline3\nline4 \uf0e8"
    )
    assert normalized == expected
    assert text.normalize_unicode_text("") == ""


@pytest.mark.parametrize(
    ("pt", "scale", "expected"),
    [
        (44.0, 0.625, 36.7),
        (28.0, 0.625, 23.3),
        (20.0, 0.625, 16.7),
        (53.0, 0.625, 44.2),
        (47.0, 0.625, 39.2),
        (11.0, 0.625, 9.2),
        (24.0, 0.625, 20.0),
        (26.0, 0.625, 21.7),
        (32.0, 0.625, 26.7),
        (40.0, 0.625, 33.3),
        (18.0, 1.0, 24.0),
        (30.0, 1.0, 40.0),
    ],
)
def test_unified_font_scale_matches_96_over_72(pt: float, scale: float, expected: float) -> None:
    assert text.scale_font_size_pt(pt, scale) == expected
    assert text.scale_ooxml_font_size(int(pt * 100), scale) == expected


def test_scale_ooxml_font_size_invalid_inputs() -> None:
    assert text.scale_ooxml_font_size("not-a-number") is None
    assert text.scale_ooxml_font_size(0) is None
    assert text.scale_ooxml_font_size(-1200) is None


def test_color_resolution_and_solid_fill_variants() -> None:
    assert text.resolve_scheme_color(None, {"dk1": "#000000"}, default="#FFFFFF") == "#FFFFFF"
    assert text.resolve_scheme_color("tx1", None, default="#000000") == "#000000"
    assert text.resolve_scheme_color("Accent1", {"accent1": "#123456"}) == "#123456"
    assert text.resolve_scheme_color("unknown", {"dk1": "#000000"}, default="#999999") == "#999999"

    sys_fill = _xml(
        f'<a:solidFill {NS_HEADER}><a:sysClr val="windowText" lastClr="102030"/>'
        f"</a:solidFill>"
    )
    clr_sys = text.extract_color_from_solid_fill(sys_fill)
    assert clr_sys is not None and clr_sys.hex == "#102030"

    bad_alpha_fill = _xml(
        f'<a:solidFill {NS_HEADER}><a:srgbClr val="abcdef">'
        f'<a:alpha val="bad"/></a:srgbClr></a:solidFill>'
    )
    clr_bad = text.extract_color_from_solid_fill(bad_alpha_fill)
    assert clr_bad is not None and clr_bad.hex == "#ABCDEF" and clr_bad.opacity is None
    assert text.extract_color_from_solid_fill(None) is None
    assert text.extract_color_from_solid_fill(_xml(f"<a:solidFill {NS_HEADER}/>")) is None


# ---------------------------------------------------------------------------
# FONT_NAME_EMIT
# ---------------------------------------------------------------------------


def test_font_name_normalization_and_mbs_mapping() -> None:
    assert text.normalize_font_name(None) is None
    assert text.normalize_font_name("   ") is None
    assert text.normalize_font_name("Arial") is None
    assert text.normalize_font_name("Helvetica") is None
    assert text.normalize_font_name("+mj-lt") is None
    assert text.normalize_font_name("+mn-lt") is None
    assert text.normalize_font_name("+mj-ea") is None
    assert text.normalize_font_name("Arial", omit_defaults=False) == "Arial"

    assert text.normalize_font_name("Arial Black") == "Arial Black"
    assert text.normalize_font_name("Times New Roman") == "Times New Roman"
    assert text.map_mbs_font_name("Arial Black") == "Archivo Black"
    assert text.map_mbs_font_name("Arial") is None
    assert text.map_mbs_font_name("+mn-lt") is None
    assert text.map_mbs_font_name("Courier New") == "Courier New"


def test_extract_font_from_shape_xml_emits_explicit_font_name_and_scales_size() -> None:
    sp = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr>
            <p:cNvPr id="10" name="Heading"/>
            <p:cNvSpPr/>
            <p:nvPr/>
          </p:nvSpPr>
          <p:txBody>
            <a:bodyPr anchor="ctr" wrap="none"/>
            <a:p>
              <a:pPr algn="ctr">
                <a:defRPr sz="2400"/>
              </a:pPr>
              <a:r>
                <a:rPr sz="4400">
                  <a:solidFill>
                    <a:schemeClr val="accent1"><a:alpha val="80000"/></a:schemeClr>
                  </a:solidFill>
                  <a:latin typeface="Arial Black"/>
                </a:rPr>
                <a:t>Heading</a:t>
              </a:r>
            </a:p>
          </p:txBody>
        </p:sp>
        """
    )
    font = text.extract_font_from_shape_xml(
        sp,
        scale_factor=0.625,
        theme_colors={"ACCENT_1 (5)": "#0000FF"},
    )
    assert font is not None
    assert font.font_name == "Arial Black"
    assert font.bold is None  # Arial Black does not add bold
    assert font.font_size == 36.7  # 44 * (96/72) * 0.625
    assert font.align == "center"
    assert font.v_align == "middle"
    assert font.color == "#0000FF"
    assert font.color_value is not None
    assert font.color_value.opacity == 0.8
    assert font.wrap is None


def test_extract_font_from_shape_xml_handles_title_placeholder_def_rpr_and_overrides() -> None:
    sp = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr>
            <p:cNvPr id="11" name="Title 1"/>
            <p:cNvSpPr/>
            <p:nvPr><p:ph type="title"/></p:nvPr>
          </p:nvSpPr>
          <p:txBody>
            <a:bodyPr anchor="t" wrap="square"/>
            <a:p>
              <a:r>
                <a:rPr sz="3600"><a:latin typeface="+mj-lt"/></a:rPr>
                <a:t>   </a:t>
              </a:r>
            </a:p>
            <a:p>
              <a:pPr algn="l">
                <a:defRPr sz="2000" b="1" i="1" u="sng">
                  <a:latin typeface="Arial Bold"/>
                  <a:solidFill><a:schemeClr val="tx2"/></a:solidFill>
                </a:defRPr>
              </a:pPr>
              <a:r>
                <a:rPr sz="2800" i="0" u="none">
                  <a:solidFill><a:schemeClr val="tx1"/></a:solidFill>
                  <a:latin typeface="Arial"/>
                </a:rPr>
                <a:t>Title Text</a:t>
              </a:r>
            </a:p>
          </p:txBody>
        </p:sp>
        """
    )
    font = text.extract_font_from_shape_xml(
        sp,
        scale_factor=0.625,
        theme_colors={"dk1": "#111111", "dk2": "#222222"},
    )
    assert font is not None
    assert font.font_name is None  # Arial omitted
    assert font.font_size == 23.3
    assert font.bold is True
    assert font.italic is None  # overridden to i="0"
    assert font.underline is None  # overridden to u="none"
    assert font.color == "#111111"
    assert font.v_align == "top"
    assert font.wrap is True

    # Shape with empty txBody returns None; explicit b="0" clears bold from typeface
    empty_sp = _xml(
        f'<p:sp {NS_HEADER}><p:txBody><a:bodyPr wrap="none"/><a:p/></p:txBody></p:sp>'
    )
    assert text.extract_font_from_shape_xml(empty_sp) is None
    assert text.extract_font_from_txbody(None) is None

    unbold_sp = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:txBody>
            <a:bodyPr wrap="none"/>
            <a:p>
              <a:r>
                <a:rPr b="0" i="1" u="sng">
                  <a:latin typeface="Arial Bold"/>
                  <a:solidFill><a:schemeClr val="accent1"/></a:solidFill>
                </a:rPr>
                <a:t>  </a:t>
              </a:r>
            </a:p>
          </p:txBody>
        </p:sp>
        """
    )
    unbold_font = text.extract_font_from_shape_xml(unbold_sp)
    assert unbold_font is not None
    assert unbold_font.bold is None
    assert unbold_font.italic is True
    assert unbold_font.underline is True
    assert unbold_font.theme_color == "accent1"


# ---------------------------------------------------------------------------
# Run HTML markup, DEDUP_WHOLE_BOLD, and INLINE_MARKUP_WRAP
# ---------------------------------------------------------------------------


def test_run_markup_nesting_collapsing_escaping_and_baseline_reset() -> None:
    sp = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:txBody>
            <a:bodyPr wrap="none"/>
            <a:p>
              <a:pPr><a:defRPr b="1" baseline="30000"/></a:pPr>
              <a:r><a:rPr b="1" i="1" baseline="0"/><a:t>A &amp; </a:t></a:r>
              <a:r><a:rPr b="1" i="1" baseline="0"/><a:t>B</a:t></a:r>
              <a:br/>
              <a:r>
                <a:rPr b="0" u="sng" strike="sngStrike" baseline="0"/>
                <a:t>&lt;tag&gt;</a:t>
              </a:r>
            </a:p>
            <a:p/>
            <a:p/>
            <a:p>
              <a:fld id="f1" type="slidenum">
                <a:rPr baseline="-25000" strike="noStrike"/>
                <a:t>sub</a:t>
              </a:fld>
              <a:r><a:rPr baseline="bad" sz="bad"/><a:t>!</a:t></a:r>
            </a:p>
          </p:txBody>
        </p:sp>
        """
    )
    markup, is_scrip = text.extract_text_and_markup_from_shape_xml(sp)
    assert is_scrip is False
    expected = (
        "<strong><em>A &amp; B</em></strong><br>"
        "<u><s>&lt;tag&gt;</s></u><br><br><sub>sub</sub>!"
    )
    assert markup == expected
    assert text.get_plain_text_from_shape_xml(sp) == "A & B\n<tag>\n\n\nsub!"
    assert text.extract_text_and_markup_from_txbody(None) == ("", False)
    assert text.has_superscript_run_in_txbody(None) is False


def test_dedup_whole_bold_strips_only_redundant_whole_block_strong() -> None:
    bold_font = FontSpec(bold=True, font_size=32.0)
    plain_font = FontSpec(font_size=32.0)

    assert text.is_whole_block_wrapped_in_tag("", "strong") is False
    assert text.dedup_whole_block_bold("<strong>Egypt</strong>", bold_font) == "Egypt"
    assert (
        text.dedup_whole_block_bold(
            '<strong>Called out:</strong><br><strong>"Ecclesia"</strong>',
            bold_font,
        )
        == 'Called out:<br>"Ecclesia"'
    )
    assert (
        text.dedup_whole_block_bold("<strong><u>Pattern of Salvation:</u></strong>", bold_font)
        == "<u>Pattern of Salvation:</u>"
    )
    assert (
        text.dedup_whole_block_bold("<strong>One</strong> <strong>Two</strong>", bold_font)
        == "One Two"
    )

    mixed = "<strong>First Law of Thermodynamics</strong><br>States total energy is constant."
    assert text.dedup_whole_block_bold(mixed, bold_font) == mixed
    mixed_inline = '<strong>Saved </strong><em>"That Day"</em>'
    assert text.dedup_whole_block_bold(mixed_inline, bold_font) == mixed_inline

    assert (
        text.dedup_whole_block_bold("<strong>Important</strong>", plain_font)
        == "<strong>Important</strong>"
    )
    assert (
        text.dedup_whole_block_bold("<strong>Important</strong>", None)
        == "<strong>Important</strong>"
    )


@pytest.mark.parametrize(
    "sample",
    [
        "Line 1<br>Line 2",
        "<em>Italic</em>",
        "<strong>Bold</strong>",
        "<u>Underline</u>",
        "2<sup>nd</sup>",
        "H<sub>2</sub>O",
    ],
)
def test_inline_markup_wrap_enforces_wrap_true(sample: str) -> None:
    updated_text, updated_font = text.postprocess_text_and_font(
        sample,
        FontSpec(font_size=20.0),
    )
    assert updated_text == sample
    assert updated_font is not None
    assert updated_font.wrap is True

    _, created_font = text.postprocess_text_and_font(sample, None)
    assert created_font is not None
    assert created_font.wrap is True


def test_postprocess_bold_dedup_runs_before_inline_markup_wrap() -> None:
    sp = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr><p:cNvPr id="5" name="Label"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:txBody>
            <a:bodyPr wrap="none"/>
            <a:p>
              <a:r><a:rPr sz="3600" b="1"/><a:t>Baptized</a:t></a:r>
            </a:p>
          </p:txBody>
        </p:sp>
        """
    )
    final_text, final_font, is_scrip = text.extract_shape_text_and_font(sp, scale_factor=0.625)
    assert is_scrip is False
    assert final_text == "Baptized"
    assert final_font is not None
    assert final_font.bold is True
    assert final_font.wrap is None
    assert final_font.font_size == 30.0

    # Empty shape text returns ("", None, False)
    empty_sp = _xml(f"<p:sp {NS_HEADER}><p:txBody><a:bodyPr/><a:p/></p:txBody></p:sp>")
    assert text.extract_shape_text_and_font(empty_sp) == ("", None, False)
    assert text.postprocess_text_and_font(None, FontSpec(bold=True)) == (None, FontSpec(bold=True))


def test_should_force_font_wrap_for_overflow_and_breaks() -> None:
    short = "Short label"
    long_line = "This is a much longer sentence that clearly exceeds a narrow 120px box width."
    box = BoundingBox(x=0, y=0, width=120, height=60)
    assert text.should_force_font_wrap("", box, 20.0) is False
    assert text.should_force_font_wrap(short, box, 20.0) is False
    assert text.should_force_font_wrap(long_line, box, 20.0) is True
    assert text.should_force_font_wrap(long_line, {"width": 0}, 20.0) is False
    assert text.should_force_font_wrap("Line1\nLine2", None, None) is True
    assert text.should_force_font_wrap("Line1\x0bLine2", None, None) is True

    # Overflow triggers wrap on postprocess_text_and_font when font is None or wrap is None
    _, f_overflow = text.postprocess_text_and_font(long_line, None, layout=box)
    assert f_overflow is not None and f_overflow.wrap is True
    _, f_overflow2 = text.postprocess_text_and_font(
        long_line, FontSpec(font_size=20.0), layout=box
    )
    assert f_overflow2 is not None and f_overflow2.wrap is True


# ---------------------------------------------------------------------------
# Scripture detection, version extraction, sanitization, and overlay hints
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("raw", "expected_clean", "expected_version"),
    [
        ("For God so loved the world. (KJV)", "For God so loved the world.", "KJV"),
        ("For God so loved the world. <em>(NIV)</em>", "For God so loved the world.", "NIV"),
        ("Now faith is... <sub>(NKJV)</sub> <br>", "Now faith is...", "NKJV"),
        ("In the beginning... <sup>(ESV)</sup>", "In the beginning...", "ESV"),
        ("For if there had been... <sub>NIV</sub>", "For if there had been...", "NIV"),
        ("He gave his life (NLT)", "He gave his life", "NLT"),
        ("Grace and peace (AMP)", "Grace and peace", "AMP"),
        ("And God said (YLT)", "And God said", "YLT"),
        ("2 Corinthians 4:3-4 NIV", "2 Corinthians 4:3-4", "NIV"),
        ("Romans 3:19 (NASB95)", "Romans 3:19", "NASB95"),
        ("Plain verse without translation.", "Plain verse without translation.", None),
        ("", "", None),
    ],
)
def test_extract_inline_version_variants(
    raw: str,
    expected_clean: str,
    expected_version: str | None,
) -> None:
    cleaned, version = scripture.extract_inline_version(raw)
    assert cleaned == expected_clean
    assert version == expected_version


def test_scripture_title_and_inline_title_parsing() -> None:
    assert scripture.is_scripture_title(None) is False
    assert scripture.is_scripture_title("Hebrews 7:24") is True
    assert scripture.is_scripture_title("1 Corinthians 15:42-49") is True
    assert scripture.is_scripture_title("Romans 6:3-7, 17-18, 22-23") is True
    assert scripture.is_scripture_title("Jude 5") is True
    assert scripture.is_scripture_title("2 Corinthians 4:3-4 NIV") is True
    assert scripture.is_scripture_title("Pattern of Salvation:") is False

    assert scripture.parse_scripture_title(None) == (None, None)
    assert scripture.parse_scripture_title("Not a title") == (None, None)
    title, ver = scripture.parse_scripture_title("Romans 3:19 (NIV)")
    assert title == "Romans 3:19"
    assert ver == "NIV"

    assert scripture.extract_inline_title("") == (None, "", None)
    assert scripture.extract_inline_title("<strong>Not a ref</strong><br>Body") == (
        None,
        "<strong>Not a ref</strong><br>Body",
        None,
    )
    in_title, body, in_ver = scripture.extract_inline_title(
        "<strong>Genesis 2:4 (KJV)</strong><br>This is the account of the heavens."
    )
    assert in_title == "Genesis 2:4"
    assert in_ver == "KJV"
    assert body == "This is the account of the heavens."

    assert scripture.extract_standalone_version(None) is None
    assert scripture.extract_standalone_version("NASB2020") == "NASB2020"
    assert scripture.extract_standalone_version("(NIV)") == "NIV"
    assert scripture.extract_standalone_version("Genesis 1:1") is None
    assert scripture.strip_html_tags("") == ""


def test_estimate_scripture_scale_heuristics() -> None:
    assert scripture.estimate_scripture_scale(80, scripture_block_count=1) == "lg"
    assert (
        scripture.estimate_scripture_scale(80, scripture_block_count=1, has_competing_svg=True)
        == "md"
    )
    assert scripture.estimate_scripture_scale(80, scripture_block_count=4) == "md"
    assert scripture.estimate_scripture_scale(200, scripture_block_count=1) == "md"
    assert scripture.estimate_scripture_scale(400, scripture_block_count=1) == "sm"


def test_sanitize_scripture_block_font_preserves_flow_and_respects_guards() -> None:
    body = ShapeElement(
        shape_id="1",
        shape_name="Rectangle 5",
        shape_type="rectangle",
        text="<sup>1</sup>In the beginning God created the heavens.",
        font=FontSpec(font_size=24.0, bold=True, align="left", v_align="top", wrap=True),
    )
    sanitized = scripture.sanitize_scripture_block_font(body, is_scripture=True)
    assert sanitized.is_scripture is True
    assert sanitized.font is not None
    assert sanitized.font.font_size is None
    assert sanitized.font.bold is None
    assert sanitized.font.align == "left"
    assert sanitized.font.wrap is True

    # Font with only font_size + bold collapses to None
    only_typo = body.model_copy(update={"font": FontSpec(font_size=24.0, bold=True)})
    assert scripture.sanitize_scripture_block_font(only_typo, is_scripture=True).font is None
    assert scripture.sanitize_scripture_font(None) is None

    # Hyperlinked drill link -> untouched
    link_shape = body.model_copy(
        update={"hyperlink": Hyperlink(type="customshow", id=1, name="Gen1")}
    )
    kept = scripture.sanitize_scripture_block_font(link_shape, is_scripture=True)
    assert kept.is_scripture is False
    assert kept.font is not None and kept.font.font_size == 24.0

    # Title placeholder or Title N -> untouched
    title_shape = body.model_copy(update={"shape_name": "Title 3"})
    kept_title = scripture.sanitize_scripture_block_font(title_shape, is_scripture=True)
    assert kept_title.is_scripture is False
    assert kept_title.font is not None and kept_title.font.bold is True


def test_scripture_overlay_detection_and_pen_span_derivation() -> None:
    box = BoundingBox(x=80, y=50, width=800, height=300)
    title_el = ShapeElement(shape_id="1", shape_name="Title 1", text="John 3:16", static=True)
    ver_el = ShapeElement(shape_id="2", shape_name="TextBox 2", text="NIV", static=True)
    base_el = ShapeElement(
        shape_id="10",
        shape_name="Rectangle 5",
        static=True,
        layout=box,
        text="<sup>16</sup> For God so loved the world<br>that he gave his one and only Son.",
        is_scripture=True,
    )
    overlay_1 = ShapeElement(
        shape_id="11",
        shape_name="Rectangle 5",
        static=False,
        layout=BoundingBox(x=82, y=51, width=798, height=300),
        text=(
            "<sup>16</sup> For God so <u>loved the world</u><br>that he gave "
            "<strong><em><u>his one and only Son</u></em></strong>."
        ),
        is_scripture=True,
        animation=AnimationSpec(sequence=1, step=1, timing="click"),
    )
    overlay_2 = ShapeElement(
        shape_id="12",
        shape_name="Rectangle 6",
        static=False,
        layout=BoundingBox(x=110, y=50, width=770, height=300),  # IoU overlap (>0.65)
        text=(
            "<sup>16</sup> For <mark>God</mark> so loved the world<br>that he gave "
            "his one and only Son."
        ),
        is_scripture=True,
        animation=AnimationSpec(sequence=2, step=2, timing="click"),
    )
    distant_el = base_el.model_copy(
        update={"shape_id": "99", "layout": BoundingBox(x=0, y=400, width=200, height=50)}
    )
    # Competing SVG element drops scale from lg -> md
    svg_el = ShapeElement(
        shape_id="100",
        shape_name="Arrow 1",
        shape_type="connector",
        line_endpoints=LineEndpoints(start=Point2D(x=0, y=0), end=Point2D(x=100, y=0)),
    )

    annotated = scripture.annotate_slide_scripture_elements(
        [title_el, ver_el, base_el, overlay_1, overlay_2, distant_el, svg_el]
    )
    out_base = annotated[2]
    out_ov1 = annotated[3]
    out_ov2 = annotated[4]
    out_distant = annotated[5]
    assert isinstance(out_base, ShapeElement) and out_base.scripture is not None
    assert isinstance(out_ov1, ShapeElement) and out_ov1.scripture is not None
    assert isinstance(out_ov2, ShapeElement) and out_ov2.scripture is not None
    assert isinstance(out_distant, ShapeElement) and out_distant.scripture is not None

    assert out_base.scripture.title == "John 3:16"
    assert out_base.scripture.version == "NIV"
    assert out_base.scripture.scale == "md"  # competing SVG shape present
    assert out_base.scripture.overlay_hint is not None
    assert out_base.scripture.overlay_hint.role == "base"
    assert out_base.scripture.overlay_hint.paired_shape_id == "11"  # step 1 overlay first
    assert set(out_base.scripture.overlay_hint.added_tags) == {"strong", "em", "u", "mark"}

    assert out_ov1.scripture.overlay_hint is not None
    assert out_ov1.scripture.overlay_hint.role == "overlay"
    assert out_ov1.scripture.overlay_hint.paired_shape_id == "10"
    assert len(out_ov1.scripture.pens) == 2
    pen_u, pen_biu = out_ov1.scripture.pens
    assert pen_u.text == "loved the world"
    assert pen_u.highlight is True and pen_u.bold is False and pen_u.step == 1
    assert pen_biu.text == "his one and only Son"
    assert pen_biu.highlight is True and pen_biu.bold is True and pen_biu.italic is True

    assert out_ov2.scripture.overlay_hint is not None
    assert out_ov2.scripture.overlay_hint.role == "overlay"
    assert out_ov2.scripture.overlay_hint.added_tags == ["mark"]
    assert len(out_ov2.scripture.pens) == 1
    assert out_ov2.scripture.pens[0].text == "God"
    assert out_ov2.scripture.pens[0].highlight is True
    assert out_ov2.scripture.pens[0].step == 2

    assert out_distant.scripture.overlay_hint is None


def test_scripture_color_emphasis_overlay_detection() -> None:
    box = BoundingBox(x=100, y=60, width=760, height=400)
    sp_base = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr><p:cNvPr id="5" name="TextBox 3"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:txBody>
            <a:bodyPr/>
            <a:p>
              <a:r>
                <a:rPr><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:rPr>
                <a:t>What is sown is perishable, what is raised is </a:t>
              </a:r>
              <a:r>
                <a:rPr b="1" i="1"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:rPr>
                <a:t>imperishable</a:t>
              </a:r>
              <a:r>
                <a:rPr><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:rPr>
                <a:t>.</a:t>
              </a:r>
            </a:p>
          </p:txBody>
        </p:sp>
        """
    )
    sp_overlay = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr><p:cNvPr id="12" name="TextBox 3"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:txBody>
            <a:bodyPr/>
            <a:p>
              <a:r>
                <a:rPr><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:rPr>
                <a:t>What is sown is perishable, what is raised is </a:t>
              </a:r>
              <a:r>
                <a:rPr b="1" i="1"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:rPr>
                <a:t>imperishable</a:t>
              </a:r>
              <a:r>
                <a:rPr><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:rPr>
                <a:t>.</a:t>
              </a:r>
            </a:p>
          </p:txBody>
        </p:sp>
        """
    )
    base_txt, _ = text.extract_text_and_markup_from_shape_xml(sp_base, scripture_mode=True)
    ov_txt, _ = text.extract_text_and_markup_from_shape_xml(sp_overlay, scripture_mode=True)

    el_overlay = ShapeElement(
        shape_id="12",
        shape_name="TextBox 3",
        static=False,
        layout=box,
        text=ov_txt,
        is_scripture=True,
        animation=AnimationSpec(sequence=1, step=1, timing="with"),
    )
    el_base = ShapeElement(
        shape_id="5",
        shape_name="TextBox 3",
        static=True,
        layout=box,
        text=base_txt,
        is_scripture=True,
    )

    annotated = scripture.annotate_slide_scripture_elements(
        [el_overlay, el_base],
        xml_by_shape_id={"5": sp_base, "12": sp_overlay},
    )
    res_ov, res_base = annotated
    assert isinstance(res_ov, ShapeElement) and res_ov.scripture is not None
    assert isinstance(res_base, ShapeElement) and res_base.scripture is not None
    assert res_base.scripture.overlay_hint is not None
    assert res_base.scripture.overlay_hint.role == "base"
    assert res_ov.scripture.overlay_hint is not None
    assert res_ov.scripture.overlay_hint.role == "overlay"
    assert res_ov.scripture.overlay_hint.added_tags == ["color"]
    assert len(res_ov.scripture.pens) == 1
    assert res_ov.scripture.pens[0].text == "imperishable"
    assert res_ov.scripture.pens[0].color == "#0000FF"
    assert res_ov.scripture.pens[0].highlight is False


# ---------------------------------------------------------------------------
# Bug #1 (non-scripture superscripts), Bug #2 (ECMA-376 cascade), Bug #4 (mixed paragraphs)
# ---------------------------------------------------------------------------


def test_has_scripture_verse_superscript_excludes_ordinals_exponents_and_labels() -> None:
    """Only numeric verse markers with accompanying prose trigger is_scripture."""
    non_scripture_cases = [
        # Ordinals (st, nd, rd, th)
        '<a:r><a:rPr sz="3200" b="1"/><a:t>1</a:t></a:r>'
        '<a:r><a:rPr sz="3200" b="1" baseline="30000"/><a:t>st</a:t></a:r>'
        '<a:r><a:rPr sz="3200" b="1"/><a:t> Adam</a:t></a:r>',
        '<a:r><a:rPr sz="2400"/><a:t>2</a:t></a:r>'
        '<a:r><a:rPr sz="2400" baseline="30000"/><a:t>nd </a:t></a:r>'
        '<a:r><a:rPr sz="2400"/><a:t>Salvation Story</a:t></a:r>',
        '<a:r><a:rPr sz="2400"/><a:t>3</a:t></a:r>'
        '<a:r><a:rPr sz="2400" baseline="30000"/><a:t>RD</a:t></a:r>'
        '<a:r><a:rPr sz="2400"/><a:t> Day</a:t></a:r>',
        '<a:r><a:rPr sz="2400"/><a:t>10</a:t></a:r>'
        '<a:r><a:rPr sz="2400" baseline="30000"/><a:t>th</a:t></a:r>',
        # Math / scientific exponents
        '<a:r><a:rPr sz="6000"/><a:t>c</a:t></a:r>'
        '<a:r><a:rPr sz="6000" baseline="30000"/><a:t>2</a:t></a:r>',
        '<a:r><a:rPr sz="3600"/><a:t>E=MC</a:t></a:r>'
        '<a:r><a:rPr sz="3600" baseline="30000"/><a:t>2</a:t></a:r>',
        '<a:r><a:rPr sz="2400"/><a:t>10</a:t></a:r>'
        '<a:r><a:rPr sz="2400" baseline="30000"/><a:t>3</a:t></a:r>'
        '<a:r><a:rPr sz="2400"/><a:t> meters</a:t></a:r>',
        '<a:r><a:rPr sz="2400"/><a:t>(a+b)</a:t></a:r>'
        '<a:r><a:rPr sz="2400" baseline="30000"/><a:t>2</a:t></a:r>',
        # Time/unit/parenthetical labels
        '<a:r><a:rPr sz="2400"/><a:t>6</a:t></a:r>'
        '<a:r><a:rPr sz="2400" baseline="30000"/><a:t>pm</a:t></a:r>',
        '<a:r><a:rPr sz="2400"/><a:t>Life </a:t></a:r>'
        '<a:r><a:rPr sz="1600" baseline="30000"/><a:t>(true seed)</a:t></a:r>',
        # Standalone numeric superscript with no prose
        '<a:r><a:rPr sz="2400" baseline="30000"/><a:t>1</a:t></a:r>',
    ]
    for runs_xml in non_scripture_cases:
        sp = _xml(f"<p:sp {NS_HEADER}><p:txBody><a:bodyPr/><a:p>{runs_xml}</a:p></p:txBody></p:sp>")
        _, is_scrip = text.extract_text_and_markup_from_shape_xml(sp)
        assert is_scrip is False, f"Expected non-scripture for: {runs_xml}"

    scripture_cases = [
        # Leading bare verse number
        '<a:r><a:rPr sz="2400" baseline="30000"/><a:t>1 </a:t></a:r>'
        '<a:r><a:rPr sz="2400"/><a:t>In the beginning God created the heavens.</a:t></a:r>',
        # Bracketed mid-passage verse number
        '<a:r><a:rPr sz="2400"/><a:t>Then God said, </a:t></a:r>'
        '<a:r><a:rPr sz="2400" baseline="30000"/><a:t>[12] </a:t></a:r>'
        '<a:r><a:rPr sz="2400"/><a:t>Let the land produce vegetation.</a:t></a:r>',
        # Split multi-run verse number ("2" + "8" -> "28")
        '<a:r><a:rPr sz="2400"/><a:t>In Christ. </a:t></a:r>'
        '<a:r><a:rPr sz="2400" baseline="30000"/><a:t>2</a:t></a:r>'
        '<a:r><a:rPr sz="2400" baseline="30000"/><a:t>8</a:t></a:r>'
        '<a:r><a:rPr sz="2400"/><a:t> There is neither Jew nor Greek.</a:t></a:r>',
    ]
    for runs_xml in scripture_cases:
        sp = _xml(f"<p:sp {NS_HEADER}><p:txBody><a:bodyPr/><a:p>{runs_xml}</a:p></p:txBody></p:sp>")
        _, is_scrip = text.extract_text_and_markup_from_shape_xml(sp)
        assert is_scrip is True, f"Expected scripture for: {runs_xml}"

    assert text.has_scripture_verse_superscript(None) is False


def test_ooxml_font_inheritance_cascade_lststyle_layout_and_master() -> None:
    """ECMA-376 cascade resolves lstStyle, layout ph, master ph, title/body/otherStyle."""
    master_root = _xml(
        f"""
        <p:sldMaster {NS_HEADER}>
          <p:cSld>
            <p:spTree>
              <p:sp>
                <p:nvSpPr>
                  <p:cNvPr id="2" name="Master Body"/>
                  <p:nvPr><p:ph type="body" idx="1"/></p:nvPr>
                </p:nvSpPr>
                <p:txBody>
                  <a:bodyPr/>
                  <a:lstStyle>
                    <a:lvl1pPr><a:defRPr sz="2800"/></a:lvl1pPr>
                    <a:lvl2pPr><a:defRPr sz="2200" i="1"/></a:lvl2pPr>
                  </a:lstStyle>
                  <a:p/>
                </p:txBody>
              </p:sp>
            </p:spTree>
          </p:cSld>
          <p:txStyles>
            <p:titleStyle>
              <a:lvl1pPr algn="ctr">
                <a:defRPr sz="4200" b="1">
                  <a:solidFill><a:schemeClr val="tx1"/></a:solidFill>
                </a:defRPr>
              </a:lvl1pPr>
            </p:titleStyle>
            <p:bodyStyle>
              <a:lvl1pPr><a:defRPr sz="3200"/></a:lvl1pPr>
            </p:bodyStyle>
            <p:otherStyle>
              <a:lvl1pPr>
                <a:defRPr sz="2400">
                  <a:solidFill><a:schemeClr val="tx1"/></a:solidFill>
                </a:defRPr>
              </a:lvl1pPr>
            </p:otherStyle>
          </p:txStyles>
        </p:sldMaster>
        """
    )
    layout_root = _xml(
        f"""
        <p:sldLayout {NS_HEADER}>
          <p:cSld>
            <p:spTree>
              <p:sp>
                <p:nvSpPr>
                  <p:cNvPr id="3" name="Layout Body"/>
                  <p:nvPr><p:ph type="body" idx="1"/></p:nvPr>
                </p:nvSpPr>
                <p:txBody>
                  <a:bodyPr/>
                  <a:lstStyle>
                    <a:lvl1pPr><a:defRPr sz="2600"/></a:lvl1pPr>
                  </a:lstStyle>
                  <a:p/>
                </p:txBody>
              </p:sp>
            </p:spTree>
          </p:cSld>
        </p:sldLayout>
        """
    )
    theme = {"tx1": "#000000"}

    # 1. Master titleStyle inheritance (42pt * 96/72 * 0.625 = 35.0px, bold=True, align=center)
    sp_title = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr>
            <p:cNvPr id="10" name="Title"/>
            <p:nvPr><p:ph type="title"/></p:nvPr>
          </p:nvSpPr>
          <p:txBody>
            <a:bodyPr/><a:lstStyle/>
            <a:p>
              <a:r>
                <a:rPr><a:latin typeface="Arial"/></a:rPr>
                <a:t>Birthrights</a:t>
              </a:r>
            </a:p>
          </p:txBody>
        </p:sp>
        """
    )
    f_title = text.extract_font_from_shape_xml(
        sp_title,
        scale_factor=0.625,
        theme_colors=theme,
        layout_root=layout_root,
        master_root=master_root,
    )
    assert f_title is not None
    assert f_title.font_size == 35.0
    assert f_title.bold is True
    assert f_title.align == "center"
    assert f_title.color == "#000000"

    # 2. Layout ph overrides master ph (lvl=0 -> 21.7px; lvl=1 -> master 18.3px italic)
    sp_body_l0 = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr>
            <p:cNvPr id="11" name="Body"/>
            <p:nvPr><p:ph type="body" idx="1"/></p:nvPr>
          </p:nvSpPr>
          <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr/><a:t>L0</a:t></a:r></a:p></p:txBody>
        </p:sp>
        """
    )
    f_l0 = text.extract_font_from_shape_xml(
        sp_body_l0,
        scale_factor=0.625,
        theme_colors=theme,
        layout_root=layout_root,
        master_root=master_root,
    )
    assert f_l0 is not None and f_l0.font_size == 21.7

    sp_body_l1 = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr>
            <p:cNvPr id="12" name="Body L1"/>
            <p:nvPr><p:ph type="body" idx="1"/></p:nvPr>
          </p:nvSpPr>
          <p:txBody>
            <a:bodyPr/><a:lstStyle/>
            <a:p><a:pPr lvl="1"/><a:r><a:rPr/><a:t>Level 1</a:t></a:r></a:p>
          </p:txBody>
        </p:sp>
        """
    )
    f_l1 = text.extract_font_from_shape_xml(
        sp_body_l1,
        scale_factor=0.625,
        theme_colors=theme,
        layout_root=layout_root,
        master_root=master_root,
    )
    assert f_l1 is not None and f_l1.font_size == 18.3 and f_l1.italic is True

    # 3. Shape a:lstStyle Arial Rounded MT Bold overridden by run Arial -> bold NOT leaked
    sp_lst = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr><p:cNvPr id="13" name="Heavens"/><p:nvPr/></p:nvSpPr>
          <p:txBody>
            <a:bodyPr/>
            <a:lstStyle>
              <a:lvl1pPr>
                <a:defRPr sz="6300"><a:latin typeface="Arial Rounded MT Bold"/></a:defRPr>
              </a:lvl1pPr>
            </a:lstStyle>
            <a:p><a:r><a:rPr><a:latin typeface="Arial"/></a:rPr><a:t>Plain</a:t></a:r></a:p>
          </p:txBody>
        </p:sp>
        """
    )
    f_lst = text.extract_font_from_shape_xml(
        sp_lst,
        scale_factor=0.625,
        theme_colors=theme,
        layout_root=layout_root,
        master_root=master_root,
    )
    assert f_lst is not None
    assert f_lst.font_size == 52.5
    assert f_lst.bold is None
    assert f_lst.font_name is None

    # 4. Non-placeholder without sz uses p:otherStyle; explicit sz does NOT pull otherStyle
    sp_other = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr><p:cNvPr id="14" name="NoSz"/><p:nvPr/></p:nvSpPr>
          <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr/><a:t>FB</a:t></a:r></a:p></p:txBody>
        </p:sp>
        """
    )
    f_other = text.extract_font_from_shape_xml(
        sp_other, scale_factor=0.625, theme_colors=theme, master_root=master_root
    )
    assert f_other is not None and f_other.font_size == 20.0

    sp_explicit = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr><p:cNvPr id="15" name="ExplicitSz"/><p:nvPr/></p:nvSpPr>
          <p:txBody>
            <a:bodyPr/><a:lstStyle/>
            <a:p><a:r><a:rPr sz="1800"/><a:t>Explicit</a:t></a:r></a:p>
          </p:txBody>
        </p:sp>
        """
    )
    f_exp = text.extract_font_from_shape_xml(
        sp_explicit, scale_factor=0.625, theme_colors=theme, master_root=master_root
    )
    assert f_exp is not None and f_exp.font_size == 15.0 and f_exp.color is None

    # 5. Presentation p:defaultTextStyle supplies fallback align for non-placeholder shapes
    pres_left = _xml(
        f"""
        <p:presentation {NS_HEADER}>
          <p:defaultTextStyle><a:lvl1pPr algn="l"/></p:defaultTextStyle>
        </p:presentation>
        """
    )
    pres_ctr = _xml(
        f"""
        <p:presentation {NS_HEADER}>
          <p:defaultTextStyle><a:lvl1pPr algn="ctr"/></p:defaultTextStyle>
        </p:presentation>
        """
    )
    sp_no_algn = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr><p:cNvPr id="16" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
          <p:txBody>
            <a:bodyPr wrap="none"/><a:lstStyle/>
            <a:p><a:r><a:rPr sz="2400"/><a:t>Hello</a:t></a:r></a:p>
          </p:txBody>
        </p:sp>
        """
    )
    f_left = text.extract_font_from_shape_xml(
        sp_no_algn, scale_factor=0.625, presentation_root=pres_left
    )
    assert f_left is not None and f_left.align == "left" and f_left.word_wrap is False
    f_ctr = text.extract_font_from_shape_xml(
        sp_no_algn, scale_factor=0.625, presentation_root=pres_ctr
    )
    assert f_ctr is not None and f_ctr.align == "center" and f_ctr.word_wrap is False


def test_mixed_paragraphs_and_partial_bold_non_leakage() -> None:
    """Block bold/italic/underline require all non-whitespace runs; mixed runs emit paragraphs."""
    # Partial bold with soft break <a:br/> and spellcheck-split runs
    sp_mixed = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr><p:cNvPr id="20" name="Circumcision"/><p:nvPr/></p:nvSpPr>
          <p:txBody>
            <a:bodyPr/>
            <a:lstStyle/>
            <a:p>
              <a:pPr algn="ctr"/>
              <a:r><a:rPr sz="2800" b="1"/><a:t>Circumcision</a:t></a:r>
              <a:br/>
              <a:r><a:rPr sz="1400"/><a:t>Jer. 9:25, 1 </a:t></a:r>
              <a:r><a:rPr sz="1400" err="1"/><a:t>Cor</a:t></a:r>
              <a:r><a:rPr sz="1400"/><a:t> 7:19</a:t></a:r>
            </a:p>
          </p:txBody>
        </p:sp>
        """
    )
    markup, font, _ = text.extract_shape_text_and_font(
        sp_mixed, scale_factor=0.625, has_hyperlink=True
    )
    assert markup == "<strong>Circumcision</strong><br>Jer. 9:25, 1 Cor 7:19"
    assert font is not None
    assert font.bold is None  # no bold leakage onto non-bold body run!
    assert font.wrap is True

    paras = text.extract_styled_paragraphs_from_shape_xml(sp_mixed, scale_factor=0.625)
    assert len(paras) == 2
    assert paras[0].align == "center"
    assert len(paras[0].runs) == 1
    assert (paras[0].runs[0].text, paras[0].runs[0].font_size, paras[0].runs[0].bold) == (
        "Circumcision",
        23.3,
        True,
    )
    # Identically styled adjacent runs coalesce cleanly
    assert len(paras[1].runs) == 1
    assert (paras[1].runs[0].text, paras[1].runs[0].font_size, paras[1].runs[0].bold) == (
        "Jer. 9:25, 1 Cor 7:19",
        11.7,
        None,
    )

    # Whitespace-only run without bold does NOT defeat whole-block bold
    sp_ws_bold = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr><p:cNvPr id="21" name="Fed by Woman"/><p:nvPr/></p:nvSpPr>
          <p:txBody>
            <a:bodyPr/>
            <a:lstStyle/>
            <a:p>
              <a:pPr algn="ctr"/>
              <a:r><a:rPr sz="1800" b="1"/><a:t>Fed by</a:t></a:r>
              <a:r><a:rPr sz="1800"/><a:t> </a:t></a:r>
            </a:p>
            <a:p>
              <a:pPr algn="ctr"/>
              <a:r><a:rPr sz="3600" b="1"/><a:t>Woman</a:t></a:r>
            </a:p>
          </p:txBody>
        </p:sp>
        """
    )
    _, f_ws, _ = text.extract_shape_text_and_font(sp_ws_bold, scale_factor=0.625)
    assert f_ws is not None and f_ws.bold is True
    p_ws = text.extract_styled_paragraphs_from_shape_xml(sp_ws_bold, scale_factor=0.625)
    assert len(p_ws) == 2
    assert p_ws[0].runs[0].font_size == 15.0
    assert p_ws[1].runs[0].font_size == 30.0

    # Uniformly styled shape returns [] for paragraphs
    sp_uniform = _xml(
        f"""
        <p:sp {NS_HEADER}>
          <p:nvSpPr><p:cNvPr id="22" name="Uniform"/><p:nvPr/></p:nvSpPr>
          <p:txBody>
            <a:bodyPr/><a:lstStyle/>
            <a:p><a:r><a:rPr sz="2400" b="1"/><a:t>Plain</a:t></a:r></a:p>
          </p:txBody>
        </p:sp>
        """
    )
    assert text.extract_styled_paragraphs_from_shape_xml(sp_uniform, scale_factor=0.625) == []
    assert text.extract_styled_paragraphs_from_txbody(None) == []


# ---------------------------------------------------------------------------
# Focal calibration spot-checks on 14-Exodus.pptx & 02-Physical_Spiritual.pptx
# ---------------------------------------------------------------------------


def test_calibration_exodus_text_wrap_bold_and_scripture_overlay(exodus_pptx: Path) -> None:
    arch = PptxArchive.from_source(exodus_pptx, load_media_dimensions=False)
    sw = round(arch.slide_width_emu / tables.EMU_PER_PIXEL)
    sh = round(arch.slide_height_emu / tables.EMU_PER_PIXEL)
    scale, _, _ = tables.get_canvas_transform(sw, sh)
    custom_shows, _ = links.parse_custom_shows_from_archive(arch)

    s1 = arch.get_slide(1)
    s1_by_id = {get_shape_id(sp): sp for sp in findall(s1.root, ".//p:sp")}
    gen_hl = links.extract_hyperlink_from_element(
        s1_by_id["6151"], slide_ctx=s1, custom_shows=custom_shows
    )
    gen_txt, gen_font, _ = text.extract_shape_text_and_font(
        s1_by_id["6151"], scale_factor=scale, has_hyperlink=(gen_hl is not None)
    )
    assert gen_txt == "Genesis 15:5-14"
    assert gen_font is not None and gen_font.bold is True and gen_font.wrap is None

    s2 = arch.get_slide(2)
    s2_by_id = {get_shape_id(sp): sp for sp in findall(s2.root, ".//p:sp")}

    sal_txt, sal_font, sal_is_scrip = text.extract_shape_text_and_font(
        s2_by_id["2059"], scale_factor=scale
    )
    assert sal_txt == "2<sup>nd</sup> Salvation Story"
    assert sal_is_scrip is False
    assert sal_font is not None and sal_font.font_size == 20.0 and sal_font.wrap is True

    egypt_txt, egypt_font, _ = text.extract_shape_text_and_font(
        s2_by_id["2061"], scale_factor=scale
    )
    assert egypt_txt == "Egypt"
    assert egypt_font is not None and egypt_font.bold is True and egypt_font.wrap is None

    ecclesia_txt, ecclesia_font, _ = text.extract_shape_text_and_font(
        s2_by_id["2096"], scale_factor=scale
    )
    assert ecclesia_txt == 'Called out:<br>"Ecclesia"'
    assert ecclesia_font is not None and ecclesia_font.bold is True and ecclesia_font.wrap is True

    moses_txt, moses_font, _ = text.extract_shape_text_and_font(
        s2_by_id["2095"], scale_factor=scale
    )
    assert moses_txt == "<strong>Moses</strong><br><em>Leader &amp; Mediator</em>"
    assert moses_font is not None and moses_font.wrap is True and moses_font.bold is None

    # Locate a stacked scripture highlight overlay slide resiliently by custom show name
    overlay_show = next(
        show for show in custom_shows.values() if show.name == "Exodus14.29-30"
    )
    ov_slide = arch.get_slide(overlay_show.slide_numbers[0])
    elements: list[ShapeElement] = []
    xml_by_id: dict[str, etree._Element] = {}
    for sp in findall(ov_slide.root, ".//p:sp"):
        sid = get_shape_id(sp)
        if not sid:
            continue
        xml_by_id[sid] = sp
        layout = tables.extract_layout_from_xfrm(
            find(sp, "p:spPr/a:xfrm"), slide_width=sw, slide_height=sh
        )
        txt, font, is_scrip = text.extract_shape_text_and_font(
            sp, scale_factor=scale, layout=layout
        )
        el = ShapeElement(
            shape_id=sid,
            shape_name=get_shape_name(sp),
            static=(sid != "4"),
            layout=layout,
            text=txt or None,
            font=font if txt else None,
            animation=AnimationSpec(sequence=1, step=1, timing="click") if sid == "4" else None,
        )
        elements.append(scripture.sanitize_scripture_block_font(el, is_scripture=is_scrip))

    annotated = scripture.annotate_slide_scripture_elements(elements, xml_by_shape_id=xml_by_id)
    overlay_shapes = [
        el
        for el in annotated
        if isinstance(el, ShapeElement)
        and el.scripture is not None
        and el.scripture.overlay_hint is not None
    ]
    roles = {
        el.scripture.overlay_hint.role
        for el in overlay_shapes
        if el.scripture and el.scripture.overlay_hint
    }
    assert roles == {"base", "overlay"}
    overlay_el = next(
        el
        for el in overlay_shapes
        if el.scripture
        and el.scripture.overlay_hint
        and el.scripture.overlay_hint.role == "overlay"
    )
    assert overlay_el.scripture is not None
    assert overlay_el.scripture.title == "Exodus 14:29-30"
    assert len(overlay_el.scripture.pens) >= 1


def test_calibration_physical_spiritual_typography_and_color_overlay(
    physical_spiritual_pptx: Path,
) -> None:
    arch = PptxArchive.from_source(physical_spiritual_pptx, load_media_dimensions=False)
    sw = round(arch.slide_width_emu / tables.EMU_PER_PIXEL)
    sh = round(arch.slide_height_emu / tables.EMU_PER_PIXEL)
    scale, _, _ = tables.get_canvas_transform(sw, sh)
    custom_shows, _ = links.parse_custom_shows_from_archive(arch)

    s1 = arch.get_slide(1)
    s1_by_id = {get_shape_id(sp): sp for sp in findall(s1.root, ".//p:sp")}

    sp_txt, sp_font, _ = text.extract_shape_text_and_font(s1_by_id["7275"], scale_factor=scale)
    assert sp_txt == "SPIRITUAL"
    assert sp_font is not None and sp_font.font_size == 39.2 and sp_font.bold is True
    assert sp_font.wrap is None

    # Heavens & Earth inherit 63pt (52.5px) from shape <a:lstStyle>
    heavens_txt, heavens_font, _ = text.extract_shape_text_and_font(
        s1_by_id["7175"], scale_factor=scale
    )
    assert heavens_txt == "Heavens"
    assert heavens_font is not None and heavens_font.font_size == 52.5 and heavens_font.bold is True

    fl_txt, fl_font, _ = text.extract_shape_text_and_font(s1_by_id["7272"], scale_factor=scale)
    assert fl_txt.startswith("<strong>First Law of Thermodynamics</strong><br>")
    assert fl_font is not None and fl_font.wrap is True and fl_font.bold is None
    fl_paras = text.extract_styled_paragraphs_from_shape_xml(s1_by_id["7272"], scale_factor=scale)
    assert len(fl_paras) == 2
    assert fl_paras[0].runs[0].font_size == 11.7 and fl_paras[0].runs[0].bold is True
    assert fl_paras[1].runs[0].font_size == 10.0 and fl_paras[1].runs[0].bold is None

    c2_txt, c2_font, c2_is_scrip = text.extract_shape_text_and_font(
        s1_by_id["7268"], scale_factor=scale
    )
    assert c2_txt == "c<sup>2</sup>"
    assert c2_is_scrip is False
    assert c2_font is not None and c2_font.font_size == 50.0 and c2_font.wrap is True

    # Locate 1 Corinthians 15:40-45 resiliently via custom show name; check mixed-color runs
    cor_show = next(show for show in custom_shows.values() if show.name == "1Corinthians15.40")
    cor_slide = arch.get_slide(cor_show.slide_numbers[0])
    cor_by_id = {get_shape_id(sp): sp for sp in findall(cor_slide.root, ".//p:sp")}
    assert "12291" in cor_by_id
    cor_paras = text.extract_styled_paragraphs_from_shape_xml(
        cor_by_id["12291"], scale_factor=scale
    )
    blue_texts = [r.text for p in cor_paras for r in p.runs if r.color == "#0000FF"]
    for expected_phrase in ("imperishable", "glory", "power", "spiritual body", "heaven"):
        assert any(expected_phrase in txt for txt in blue_texts)

    # Locate Hebrews 11:1-3 resiliently via custom show name; verify inline (NKJV) extraction
    heb_show = next(show for show in custom_shows.values() if show.name == "Hebrews11.1")
    heb_slide = arch.get_slide(heb_show.slide_numbers[0])
    heb_els: list[ShapeElement] = []
    for sp in findall(heb_slide.root, ".//p:sp"):
        sid = get_shape_id(sp)
        if not sid:
            continue
        txt, font, is_scrip = text.extract_shape_text_and_font(sp, scale_factor=scale)
        el = ShapeElement(
            shape_id=sid,
            shape_name=get_shape_name(sp),
            static=True,
            text=txt or None,
            font=font if txt else None,
        )
        heb_els.append(scripture.sanitize_scripture_block_font(el, is_scripture=is_scrip))
    heb_annotated = scripture.annotate_slide_scripture_elements(heb_els)
    heb_scrip = next(
        el
        for el in heb_annotated
        if isinstance(el, ShapeElement) and el.scripture is not None and el.scripture.version
    )
    assert heb_scrip.scripture is not None
    assert heb_scrip.scripture.title == "Hebrews 11:1-3"
    assert heb_scrip.scripture.version == "NKJV"
