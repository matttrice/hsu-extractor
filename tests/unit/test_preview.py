"""Unit tests for the pure-Python HTML/SVG preview renderer, DeckService, FastAPI, and CLI."""

from __future__ import annotations

import ast
import base64
import json
import re
import subprocess
import sys
import zipfile
from pathlib import Path
from typing import Any

import pytest
import typer
from fastapi.testclient import TestClient
from typer.testing import CliRunner

from hsu_extractor.cli.app import (
    _default_preview_output_path,
    _normalize_cli_args,
    create_cli_app,
)
from hsu_extractor.domain import (
    AnimationSpec,
    ArcPath,
    ArrowEnds,
    AssetRef,
    BoundingBox,
    CircleMarker,
    CustomShowDef,
    DeckDocument,
    Dimensions,
    ExitEvent,
    FontSpec,
    Hyperlink,
    LineEndpoints,
    MediaBlob,
    MotionPath,
    PenSpan,
    PictureElement,
    Point2D,
    ScriptureMeta,
    ScriptureOverlayHint,
    ShapeElement,
    SlideBackground,
    SlideNode,
    StrokeSpec,
)
from hsu_extractor.formats import (
    render_deck_preview_html,
    render_mbs_json_preview_html,
    write_deck_preview_html,
)
from hsu_extractor.formats.preview import (
    _compute_elliptical_arc_params,
    _compute_quad_control_point,
    _dash_array,
    _sanitize_inline_html,
)
from hsu_extractor.service.engine import DeckService
from hsu_extractor.service.http import create_app
from hsu_extractor.service.ports import ExtractRequest, ExtractResult

PNG_BYTES = b"\x89PNG\r\n\x1a\npreview-test-png"


def _make_sample_extract_result(
    *,
    file_name: str = "11-Birthrights.pptx",
) -> ExtractResult:
    """Build a multi-slide ExtractResult with duplicate-named shapes, media, links, and exits."""
    asset_ref = AssetRef(
        id="image1.png",
        filename="image1.png",
        media_path="media/image1.png",
        mime_type="image/png",
        byte_size=len(PNG_BYTES),
    )

    oval_lower = ShapeElement(
        shape_id="101",
        shape_name="Oval 93",
        shape_type="oval (9)",
        preset_geometry="ellipse",
        z_index=2,
        layout=BoundingBox(x=100, y=100, width=80, height=60, rotation=0),
        fill="#FFFFFF",
        line=StrokeSpec(width=2, color="#000000"),
        animation=AnimationSpec(sequence=1, timing="click"),
    )
    oval_upper = ShapeElement(
        shape_id="102",
        shape_name="Oval 93",
        shape_type="oval (9)",
        preset_geometry="ellipse",
        z_index=9,
        layout=BoundingBox(x=100, y=100, width=80, height=60, rotation=0),
        fill="#FF0000",
        line=StrokeSpec(width=2, color="#000000"),
        animation=AnimationSpec(sequence=2, timing="with"),
    )
    # Exit specifically targets the LOWER z-index Oval 93 by shape_id="101".
    exit_lower = ExitEvent(
        shape_id="101",
        shape_name="Oval 93",
        sequence=3,
        timing="click",
        exit_effect="fade",
    )
    linked_box = ShapeElement(
        shape_id="103",
        shape_name="Drill Trigger",
        shape_type="text_box",
        z_index=5,
        layout=BoundingBox(x=220, y=80, width=200, height=50, rotation=0),
        text="Open <strong>Drill</strong>",
        font=FontSpec(font_size=20, color="#0000FF", align="center", v_align="middle"),
        hyperlink=Hyperlink(type="customshow", id=0, name="Genesis25"),
        animation=AnimationSpec(
            sequence=4,
            timing="after",
            delay=500,
            motion_path=MotionPath(dx=25, dy=-10, duration=750, easing="ease-out"),
        ),
    )
    pic = PictureElement(
        shape_id="104",
        shape_name="Water Picture",
        image="image1.png",
        asset_ref=asset_ref,
        description="Water line",
        static=True,
        z_index=1,
        layout=BoundingBox(x=60, y=300, width=300, height=80, rotation=0),
        line=StrokeSpec(width=1, color="#00AAFF"),
    )
    scripture = ShapeElement(
        shape_id="105",
        shape_name="Scripture Box",
        shape_type="text_box",
        static=True,
        z_index=3,
        layout=BoundingBox(x=460, y=100, width=420, height=160, rotation=0),
        text="<strong>Genesis 25:27</strong> The boys grew up.",
        font=FontSpec(wrap=True, color="#000000"),
        is_scripture=True,
        scripture=ScriptureMeta(
            is_scripture=True,
            title="Genesis 25:27",
            version="NASB",
            scale="md",
            overlay_hint=ScriptureOverlayHint(role="base", paired_shape_id="106"),
            pens=[PenSpan(text="grew up", step=2, highlight=True)],
        ),
    )
    arc = ShapeElement(
        shape_id="107",
        shape_name="Curved Arrow",
        shape_type="connector",
        static=True,
        z_index=4,
        layout=BoundingBox(x=180, y=200, width=120, height=60, rotation=0),
        line=StrokeSpec(width=3, color="#FD8017"),
        arrow_ends=ArrowEnds(tail_end="triangle", head_size=3),
        arc_path=ArcPath(start=Point2D(x=180, y=260), end=Point2D(x=300, y=200), curve=-40),
        start_marker=CircleMarker(radius=4, fill="#FD8017"),
    )
    connector = ShapeElement(
        shape_id="108",
        shape_name="Straight Connector",
        shape_type="connector",
        static=True,
        z_index=4,
        layout=BoundingBox(x=320, y=200, width=100, height=40, rotation=0),
        line=StrokeSpec(width=2, color="#0000CC", dash="sysDash"),
        arrow_ends=ArrowEnds(head_end="oval", tail_end="stealth", head_size=3),
        line_endpoints=LineEndpoints(start=Point2D(x=320, y=200), end=Point2D(x=420, y=240)),
    )

    slide1 = SlideNode(
        slide_number=1,
        title="Birthrights Main",
        background=SlideBackground(fill="#F4F4F4", image="image1.png", fit="cover"),
        animation_sequence=[oval_lower, oval_upper, exit_lower, linked_box],
        static_content=[pic, scripture, arc, connector],
    )
    drill_slide = SlideNode(
        slide_number=4,
        hidden=True,
        title="Genesis 25 Drill",
        animation_sequence=[
            ShapeElement(
                shape_id="201",
                shape_name="Return Box",
                shape_type="text_box",
                layout=BoundingBox(x=40, y=40, width=160, height=40, rotation=0),
                text="Return to Main",
                hyperlink=Hyperlink(type="slide", slide_number=1),
                animation=AnimationSpec(sequence=1, timing="click"),
            )
        ],
    )

    doc = DeckDocument(
        deck_id="birthrights",
        title="Birthrights",
        file_name=file_name,
        images_folder=Path(file_name).stem,
        total_slides=1,
        total_custom_shows=1,
        total_linked_slides=1,
        source_dimensions=Dimensions(width=1344, height=864),
        scale_factor=0.625,
        theme_colors={"BACKGROUND_1 (14)": "#F4F4F4"},
        custom_shows={"0": CustomShowDef(id=0, name="Genesis25", slide_numbers=[4])},
        linked_slides={"4": drill_slide},
        slides=[slide1],
        assets=[asset_ref],
    )
    return ExtractResult(
        document=doc,
        assets=[MediaBlob(ref=asset_ref, data=PNG_BYTES)],
    )


class _MockReader:
    def __init__(
        self,
        *,
        result: ExtractResult | None = None,
        error: Exception | None = None,
    ) -> None:
        self._result = result
        self._error = error
        self.requests: list[ExtractRequest] = []

    def read(self, request: ExtractRequest) -> ExtractResult:
        self.requests.append(request)
        if self._error is not None:
            raise self._error
        if self._result is not None:
            return self._result
        file_name = request.file_name or (
            Path(request.source).name if isinstance(request.source, (str, Path)) else "deck.pptx"
        )
        return _make_sample_extract_result(file_name=file_name)


# ---------------------------------------------------------------------------
# 1. Architecture Boundary & Sanitizer Unit Checks
# ---------------------------------------------------------------------------


def test_preview_module_has_zero_pptx_imports_and_stays_lazy() -> None:
    """formats/preview.py contains zero `import pptx` statements and never loads python-pptx."""
    preview_py = (
        Path(__file__).resolve().parents[2]
        / "src"
        / "hsu_extractor"
        / "formats"
        / "preview.py"
    )
    tree = ast.parse(preview_py.read_text(encoding="utf-8"), filename=str(preview_py))
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                assert alias.name != "pptx" and not alias.name.startswith("pptx.")
        elif isinstance(node, ast.ImportFrom) and node.module:
            assert node.module != "pptx" and not node.module.startswith("pptx.")

    code = (
        "import sys, hsu_extractor.formats.preview; "
        "assert 'pptx' not in sys.modules; "
        "assert 'hsu_extractor.pptx.reader' not in sys.modules"
    )
    proc = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, check=False)
    assert proc.returncode == 0, proc.stderr


def test_inline_html_sanitizer_preserves_safe_tags_and_strips_scripts() -> None:
    """Sanitizer preserves inline typography tags while removing scripts, styles, and handlers."""
    raw = (
        '<script>alert("xss")</script>'
        "<style>body{display:none}</style>"
        '<strong onclick="evil()">1<sup>st</sup></strong> &amp; '
        '<em>2<sub>nd</sub></em><br/><u data-x="1">Adam</u>'
        '<img src=x onerror="evil()" /> < 5'
    )
    cleaned = _sanitize_inline_html(raw)
    assert "<script" not in cleaned
    assert "alert" not in cleaned
    assert "<style" not in cleaned
    assert "onclick" not in cleaned
    assert "<img" not in cleaned
    assert "<strong>1<sup>st</sup></strong>" in cleaned
    assert "&amp;" in cleaned
    assert "<em>2<sub>nd</sub></em><br><u>Adam</u>" in cleaned
    assert "&lt; 5" in cleaned
    assert _sanitize_inline_html("") == ""


def test_geometry_helpers_match_mbs_arc_formulas() -> None:
    """Quadratic control point, elliptical arc params, and dash patterns match MBS specs."""
    cx, cy = _compute_quad_control_point(100.0, 200.0, 300.0, 200.0, -50.0, 10.0)
    assert cx == pytest.approx(210.0)
    assert cy == pytest.approx(150.0)

    # Degenerate zero-length endpoints handled cleanly
    z_cx, z_cy = _compute_quad_control_point(50.0, 50.0, 50.0, 50.0, 20.0, 5.0)
    assert z_cx == pytest.approx(30.0)
    assert z_cy == pytest.approx(55.0)

    rx, ry, ecx, ecy, theta1, dtheta = _compute_elliptical_arc_params(
        100.0, 200.0, 100.0, 260.0, 40.0, 50.0, 1, 1
    )
    assert rx >= 40.0
    assert ry >= 50.0
    assert dtheta > 0.0
    assert math_isfinite_all(ecx, ecy, theta1)

    # Degenerate zero-radius elliptical arc
    drx, dry, _dcx, _dcy, _dt1, ddtheta = _compute_elliptical_arc_params(
        10.0, 10.0, 20.0, 20.0, 0.0, 50.0, 1, 0
    )
    assert drx == 0.0
    assert dry == 50.0
    assert ddtheta == 0.0

    # Dash mappings
    assert _dash_array(None, 2.0) is None
    assert _dash_array("solid", 2.0) is None
    assert _dash_array("dot", 2.0) is not None
    assert _dash_array("dash", 2.0) is not None
    assert _dash_array("lgDash", 2.0) is not None
    assert _dash_array("dashDot", 2.0) is not None
    assert _dash_array("dashDotDot", 2.0) is not None
    assert _dash_array("customDash", 2.0) is not None


def math_isfinite_all(*values: float) -> bool:
    import math

    return all(math.isfinite(v) for v in values)


# ---------------------------------------------------------------------------
# 2. MBS JSON Preview Renderer Tests (Paragraphs, Exits, Shapes, Escaping)
# ---------------------------------------------------------------------------


def test_render_mbs_json_paragraphs_per_run_and_fallbacks() -> None:
    """Mixed-style paragraphs render per-paragraph align and per-run font/style/sup/sub."""
    mbs_data: dict[str, Any] = {
        "file_name": "mixed-runs.pptx",
        "source_dimensions": {"width": 1344, "height": 864},
        "scale_factor": 0.625,
        "slides": [
            {
                "slide_number": 1,
                "animation_sequence": [
                    {
                        "sequence": 1,
                        "shape_id": "76",
                        "shape_name": "Text Box 76",
                        "shape_type": "text_box",
                        "timing": "click",
                        "layout": {"x": 100, "y": 80, "width": 300, "height": 120, "rotation": 0},
                        "text": "Circumcision<br>Jer. 9:25",
                        "font": {
                            "align": "center",
                            "v_align": "top",
                            "font_size": 14.0,
                            "color": "#111111",
                            "bold": True,
                            "wrap": True,
                        },
                        # Borderless ghost line (no color) must be ignored
                        "line": {"width": 1, "linejoin": "miter"},
                        "paragraphs": [
                            {
                                "align": None,
                                "runs": [
                                    {
                                        "text": "Circumcision",
                                        "font_size": 23.3,
                                        "font_name": "Arial Black",
                                        "bold": True,
                                        "color": "#000000",
                                    }
                                ],
                            },
                            {
                                "align": "left",
                                "runs": [
                                    {
                                        "text": "Jer. 9:25 ",
                                        "font_size": 11.7,
                                        "bold": False,
                                        "italic": True,
                                        "underline": True,
                                        "color": None,
                                    },
                                    {"text": "1", "superscript": True},
                                    {"text": "a", "subscript": True},
                                ],
                            },
                            {"align": "right", "runs": []},
                        ],
                    }
                ],
            }
        ],
    }

    html_out = render_mbs_json_preview_html(mbs_data)
    assert 'id="preview-canvas"' in html_out
    # First paragraph sets explicit font-size to avoid CSS strut inflation and maps Arial Black
    assert '<div class="para" style="text-align:center;font-size:23.3px;">' in html_out
    assert "font-size:23.3px" in html_out
    assert "'Archivo Black'" in html_out
    assert "Circumcision</span>" in html_out
    # Second paragraph sets its own smaller 11.7px strut, explicit bold:false -> font-weight:400,
    # italic, underline, inherits block color #111111, and scales sup/sub runs by 0.65x
    assert '<div class="para" style="text-align:left;font-size:11.7px;">' in html_out
    assert "font-size:11.7px" in html_out
    assert "font-weight:400" in html_out
    assert "font-style:italic" in html_out
    assert "text-decoration:underline" in html_out
    assert "color:#111111" in html_out
    assert (
        '<sup class="run" style="font-size:9.1px;font-weight:700;color:#111111;">1</sup>'
        in html_out
    )
    assert (
        '<sub class="run" style="font-size:9.1px;font-weight:700;color:#111111;">a</sub>'
        in html_out
    )
    # Empty paragraph emits line break placeholder
    assert '<div class="para" style="text-align:right;"><br></div>' in html_out
    # Borderless ghost line without color must NOT add an inline border; omitted padding stays 0
    box_match = re.search(
        r'<div class="el el-box"[^>]*data-shape-id="76"[^>]*style="([^"]+)"',
        html_out,
    )
    assert box_match is not None
    box_style = box_match.group(1)
    assert "border:" not in box_style
    assert "padding:" not in box_style
    assert "overflow-wrap:normal" in box_style
    assert "word-wrap:break-word" not in box_style


def test_preview_box_defaults_valign_top_explicit_padding_and_word_wrap_false() -> None:
    """Omitted v_align defaults to top, padding is opt-in, and word_wrap=False keeps nowrap."""
    mbs_data: dict[str, Any] = {
        "file_name": "layout-precision.pptx",
        "slides": [
            {
                "slide_number": 1,
                "static_content": [
                    {
                        "shape_id": "2091",
                        "shape_name": "NoWrap Multiline",
                        "shape_type": "text_box",
                        "layout": {"x": 10, "y": 20, "width": 88, "height": 90},
                        "text": "How do <br><strong>you</strong> know<br>1<sup>st</sup> Adam",
                        "font": {"font_size": 13.3, "wrap": True, "word_wrap": False},
                    },
                    {
                        "shape_id": "2092",
                        "shape_name": "Padded Box",
                        "shape_type": "text_box",
                        "layout": {"x": 120, "y": 20, "width": 100, "height": 50, "padding": 6},
                        "text": "Padded",
                        "font": {"font_size": 14, "wrap": True},
                    },
                    {
                        "shape_id": "2093",
                        "shape_name": "Sup Only Para",
                        "shape_type": "text_box",
                        "layout": {"x": 240, "y": 20, "width": 120, "height": 40},
                        "text": "Life <sup>(true seed)</sup>",
                        "font": {"font_size": 16.7, "wrap": True},
                        "paragraphs": [
                            {
                                "align": "left",
                                "runs": [
                                    {"text": "(true seed)", "font_size": 16.7, "superscript": True},
                                ],
                            }
                        ],
                    },
                ],
            }
        ],
    }

    html_out = render_mbs_json_preview_html(mbs_data)
    m_nowrap = re.search(
        r'<div class="el el-box"[^>]*data-shape-id="2091"[^>]*style="([^"]+)"',
        html_out,
    )
    assert m_nowrap is not None
    style_2091 = m_nowrap.group(1)
    # Omitted v_align defaults to top (flex-start), word_wrap=False forces nowrap, no padding,
    # and inline flow HTML (<br>/<strong>/<sup>) stays inside <span class="wrap-content">.
    assert "align-items:flex-start" in style_2091
    assert "white-space:nowrap" in style_2091
    assert "white-space:pre-wrap" not in style_2091
    assert "padding:" not in style_2091
    assert (
        '<span class="wrap-content">How do <br><strong>you</strong> know<br>'
        "1<sup>st</sup> Adam</span>" in html_out
    )

    m_padded = re.search(
        r'<div class="el el-box"[^>]*data-shape-id="2092"[^>]*style="([^"]+)"',
        html_out,
    )
    assert m_padded is not None
    assert "padding:6px" in m_padded.group(1)

    # Superscript-only paragraph uses 0.65x scaled font size (10.86px) on both para and sup
    assert '<div class="para" style="text-align:left;font-size:10.86px;">' in html_out
    assert '<sup class="run" style="font-size:10.86px;color:#000000;">(true seed)</sup>' in html_out


def test_exit_event_matches_by_shape_id_first_and_falls_back_to_shape_name() -> None:
    """Exits match shape_id precisely even on duplicate names, falling back to shape_name."""
    mbs_data: dict[str, Any] = {
        "file_name": "exit-matching.pptx",
        "slides": [
            {
                "slide_number": 1,
                "animation_sequence": [
                    {
                        "sequence": 1,
                        "shape_id": "10",
                        "shape_name": "AutoShape 75",
                        "shape_type": "rectangle",
                        "timing": "click",
                        "z_index": 2,
                        "layout": {"x": 10, "y": 10, "width": 50, "height": 50},
                        "fill": "#FF0000",
                    },
                    {
                        "sequence": 2,
                        "shape_id": "20",
                        "shape_name": "AutoShape 75",
                        "shape_type": "rectangle",
                        "timing": "with",
                        "z_index": 10,
                        "layout": {"x": 70, "y": 10, "width": 50, "height": 50},
                        "fill": "#00FF00",
                    },
                    # Targets lower z-index shape_id="10" explicitly
                    {
                        "sequence": 3,
                        "kind": "exit",
                        "shape_id": "10",
                        "shape_name": "AutoShape 75",
                        "timing": "click",
                        "exit_effect": "fade",
                    },
                    # Two shapes without shape_id on exit -> falls back to highest z_index by name
                    {
                        "sequence": 4,
                        "shape_id": "30",
                        "shape_name": "Dup Box",
                        "shape_type": "rectangle",
                        "timing": "click",
                        "z_index": 3,
                        "layout": {"x": 140, "y": 10, "width": 50, "height": 50},
                        "fill": "#0000FF",
                    },
                    {
                        "sequence": 5,
                        "shape_id": "31",
                        "shape_name": "Dup Box",
                        "shape_type": "rectangle",
                        "timing": "with",
                        "z_index": 15,
                        "layout": {"x": 200, "y": 10, "width": 50, "height": 50},
                        "fill": "#FFFF00",
                    },
                    {
                        "sequence": 6,
                        "kind": "exit",
                        "shape_name": "Dup Box",
                        "timing": "click",
                        "exit_effect": "fade",
                    },
                ],
            }
        ],
    }

    html_out = render_mbs_json_preview_html(mbs_data)
    # shape_id="10" gets exit-step="2"; shape_id="20" stays visible (no exit-step)
    tag_10 = re.search(r'<div[^>]*data-shape-id="10"[^>]*>', html_out)
    assert tag_10 is not None
    assert 'data-step="1"' in tag_10.group(0)
    assert 'data-exit-step="2"' in tag_10.group(0)
    tag_20 = re.search(r'<div[^>]*data-shape-id="20"[^>]*>', html_out)
    assert tag_20 is not None
    assert "data-exit-step=" not in tag_20.group(0)

    # Name fallback targets shape_id="31" (z_index 15 > 3) at step 4
    tag_31 = re.search(r'<div[^>]*data-shape-id="31"[^>]*>', html_out)
    tag_30 = re.search(r'<div[^>]*data-shape-id="30"[^>]*>', html_out)
    assert tag_31 is not None and 'data-exit-step="4"' in tag_31.group(0)
    assert tag_30 is not None and "data-exit-step=" not in tag_30.group(0)


def test_render_all_geometry_tables_pictures_links_and_script_escaping() -> None:
    """Covers SVG arcs (quad + elliptical), arrows, freeforms, polygons, tables, pics, XSS."""
    mbs_data: dict[str, Any] = {
        "file_name": "Evil </script><script>alert(1)</script> Deck.pptx",
        "theme_colors": {"BACKGROUND_1 (14)": "#EEEEEE"},
        "custom_shows": {
            "0": {"id": 0, "name": "Show </script>", "slide_numbers": [2]},
        },
        "slides": [
            {
                "slide_number": 1,
                "title": "Main <!-- Title -->",
                "background": {
                    "fill": "#FAFAFA",
                    "elements": [
                        {
                            "shape_name": "Bg Strip",
                            "shape_type": "rectangle",
                            "layout": {"x": 0, "y": 0, "width": 960, "height": 20},
                            "fill": "#222222",
                        }
                    ],
                },
                "static_content": [
                    # Freeform SVG path
                    {
                        "shape_id": "1",
                        "shape_name": "Heart",
                        "shape_type": "freeform",
                        "layout": {"x": 20, "y": 30, "width": 60, "height": 60, "rotation": 15},
                        "svg_path": "M 30 55 L 5 25 L 55 25 Z",
                        "fill": "#CC0000",
                        "line": {"width": 2, "color": "#000000", "dash": "dot"},
                    },
                    # Polygon points
                    {
                        "shape_id": "2",
                        "shape_name": "Poly",
                        "shape_type": "freeform",
                        "layout": {"x": 100, "y": 30, "width": 50, "height": 50},
                        "polygon_points": [
                            {"x": 100, "y": 30},
                            {"x": 150, "y": 30},
                            {"x": 125, "y": 80},
                        ],
                        "fill": "#00AAFF",
                        "line": {"width": 1, "color": "#000000"},
                    },
                    # Elliptical large_arc with explicit rx/ry and head/tail arrowheads
                    {
                        "shape_id": "3",
                        "shape_name": "Big Arc",
                        "shape_type": "arc",
                        "layout": {"x": 200, "y": 40, "width": 100, "height": 100},
                        "line": {"width": 4, "color": "#0000CC", "dash": "lgDash"},
                        "arc_path": {
                            "from": {"x": 220, "y": 50},
                            "to": {"x": 220, "y": 110},
                            "curve": -60,
                            "large_arc": True,
                            "rx": 35,
                            "ry": 45,
                        },
                        "arrow_ends": {"headEnd": "arrow", "tailEnd": "diamond", "head_size": 3},
                        "end_marker": {"radius": 4, "fill": "#0000CC"},
                    },
                    # Elliptical large_arc with sagitta-derived radius
                    {
                        "shape_id": "4",
                        "shape_name": "Sagitta Arc",
                        "shape_type": "arc",
                        "layout": {"x": 320, "y": 40, "width": 100, "height": 80},
                        "line": {"width": 3, "color": "#048902"},
                        "arc_path": {
                            "from": {"x": 320, "y": 80},
                            "to": {"x": 420, "y": 80},
                            "curve": 70,
                            "large_arc": True,
                        },
                        "arrow_ends": {"tailEnd": "triangle"},
                    },
                    # Block arrow without explicit line width
                    {
                        "shape_id": "5",
                        "shape_name": "Down Arrow 1",
                        "shape_type": "arrow",
                        "preset_geometry": "downArrow",
                        "layout": {"x": 460, "y": 40, "width": 30, "height": 80},
                        "fill": "#FD8017",
                        "line_endpoints": {"from": {"x": 475, "y": 40}, "to": {"x": 475, "y": 120}},
                        "arrow_ends": {"tailEnd": "triangle"},
                        "start_marker": {"radius": 3},
                        "end_marker": {"radius": 3},
                    },
                    # RoundRect with rect_stroke per-side + external URL hyperlink
                    {
                        "shape_id": "6",
                        "shape_name": "Rounded Card",
                        "shape_type": "roundRect",
                        "preset_geometry": "roundRect",
                        "layout": {"x": 20, "y": 140, "width": 180, "height": 60, "padding": 6},
                        "text": "Card",
                        "font": {
                            "font_size": 16,
                            "font_name": "Georgia",
                            "italic": True,
                            "underline": True,
                        },
                        "fill": "#FFFFFF",
                        "rect_stroke": {
                            "width": 1,
                            "color": "#CCCCCC",
                            "top": {"width": 3, "color": "#B01A1A", "dash": "dash"},
                        },
                        "hyperlink": {"type": "url", "url": "https://example.com/study"},
                    },
                    # Missing image placeholder + embedded image
                    {
                        "shape_id": "7",
                        "shape_name": "Missing Pic",
                        "shape_type": "picture",
                        "image": "missing.png",
                        "layout": {"x": 220, "y": 140, "width": 80, "height": 60, "rotation": 5},
                    },
                    {
                        "shape_id": "8",
                        "shape_name": "Present Pic",
                        "shape_type": "picture",
                        "image": "hero.png",
                        "fit": "contain",
                        "description": "Hero graphic",
                        "layout": {"x": 310, "y": 140, "width": 80, "height": 60},
                        "line": {"width": 2, "color": "#000000"},
                    },
                    # Table with merges, fills, per-side borders, and cell paragraphs
                    {
                        "shape_id": "9",
                        "shape_name": "Table 1",
                        "shape_type": "table",
                        "layout": {"x": 20, "y": 230, "width": 400, "height": 140},
                        "table": {
                            "rows": 2,
                            "cols": 2,
                            "col_widths": [200, 200],
                            "row_heights": [50, 90],
                            "cells": [
                                [
                                    {
                                        "text": "Merged Header",
                                        "col_span": 2,
                                        "fill": "#E8E8E8",
                                        "font": {"font_size": 16, "bold": True, "align": "center"},
                                        "borders": {
                                            "bottom": {
                                                "width": 2,
                                                "color": "#000000",
                                                "dash": "solid",
                                            },
                                        },
                                    },
                                    {"h_merge": True},
                                ],
                                [
                                    {
                                        "text": "Row Span",
                                        "row_span": 2,
                                        "font": {
                                            "font_size": 12,
                                            "italic": True,
                                            "underline": True,
                                        },
                                        "borders": {
                                            "left": {"width": 1, "color": "#333333", "dash": "dot"},
                                        },
                                    },
                                    {
                                        "paragraphs": [
                                            {
                                                "align": "right",
                                                "runs": [{"text": "Styled Cell", "bold": True}],
                                            }
                                        ],
                                    },
                                ],
                            ],
                        },
                    },
                ],
                "animation_sequence": [
                    {
                        "sequence": 1,
                        "shape_id": "10",
                        "shape_name": "Show Link By Name",
                        "shape_type": "text_box",
                        "timing": "click",
                        "layout": {"x": 520, "y": 140, "width": 160, "height": 40},
                        "text": "Jump",
                        "hyperlink": {"type": "customshow", "name": "Show </script>"},
                        "keyframes": [{"step": 3, "x": 10, "y": 20}],
                    },
                    {
                        "sequence": 2,
                        "shape_id": "11",
                        "shape_name": "Action Link",
                        "shape_type": "text_box",
                        "timing": "with",
                        "layout": {"x": 520, "y": 200, "width": 160, "height": 40},
                        "text": "Action",
                        "hyperlink": {"type": "action", "action": "ppaction://hlinkshowjump"},
                    },
                ],
            }
        ],
        "linked_slides": {
            "2": {"slide_number": 2, "error": "Corrupt XML fragment"},
        },
    }

    html_out = render_mbs_json_preview_html(
        mbs_data,
        media_by_filename={"hero.png": (PNG_BYTES, "image/png")},
    )

    # Embedded JSON script must never contain unescaped </script>
    config_match = re.search(
        r'<script id="preview-config" type="application/json">(.*?)</script>',
        html_out,
        flags=re.DOTALL,
    )
    assert config_match is not None
    raw_config_block = config_match.group(1)
    assert "</script>" not in raw_config_block
    assert "<\\/script>" in raw_config_block
    parsed_cfg = json.loads(raw_config_block.replace("<\\/", "</").replace("<\\!--", "<!--"))
    assert parsed_cfg["slides"][0]["max_step"] == 3

    # Verify rendered features
    assert "el-freeform" in html_out
    assert "M 30 55 L 5 25 L 55 25 Z" in html_out
    assert "el-polygon" in html_out
    assert "A 35.00 45.00 0 1 0 220.00,110.00" in html_out
    assert "el-line" in html_out
    assert "border-top:3.00px dashed #B01A1A" in html_out
    assert 'data-link-url="https://example.com/study"' in html_out
    assert "[IMG: missing.png]" in html_out
    expected_b64 = base64.b64encode(PNG_BYTES).decode("ascii")
    assert f"data:image/png;base64,{expected_b64}" in html_out
    assert 'colspan="2"' in html_out
    assert 'rowspan="2"' in html_out
    assert "Styled Cell</span>" in html_out
    assert 'data-link-slide="2"' in html_out
    assert "Slide 2 error: Corrupt XML fragment" in html_out


def test_render_mbs_json_filtering_empty_and_validation() -> None:
    """Supports slide filtering, include_linked=False, empty decks, and invalid slide errors."""
    empty_html = render_mbs_json_preview_html({"file_name": "empty.pptx", "slides": []})
    assert "No slides available in deck." in empty_html

    result = _make_sample_extract_result()
    html_only_main = render_deck_preview_html(
        result,
        include_linked=False,
        initial_slide=1,
        initial_step=1,
        title="Custom Title",
    )
    assert "<title>Custom Title</title>" in html_only_main
    assert 'data-slide-number="1"' in html_only_main
    assert 'data-slide-number="4"' not in html_only_main

    # Selecting only linked slide 4 works when include_linked=True
    html_only_drill = render_deck_preview_html(result, slide_numbers=[4], include_linked=True)
    assert 'data-slide-number="4"' in html_only_drill
    assert 'data-slide-number="1"' not in html_only_drill

    with pytest.raises(ValueError, match="not found in deck"):
        render_deck_preview_html(result, slide_numbers=[99])

    with pytest.raises(ValueError, match="Initial slide 99"):
        render_deck_preview_html(result, initial_slide=99)


# ---------------------------------------------------------------------------
# 3. ExtractResult Integration (IR Immutability + Shape ID Enrichment + File Write)
# ---------------------------------------------------------------------------


def test_render_and_write_deck_preview_html_enriches_shape_ids_without_mutating_ir(
    tmp_path: Path,
) -> None:
    """render_deck_preview_html embeds media & resolves ExitEvent.shape_id without mutating IR."""
    result = _make_sample_extract_result()
    before_dump = result.document.model_dump(mode="json")

    html_out = render_deck_preview_html(result)
    assert result.document.model_dump(mode="json") == before_dump

    # Media embedded as base64 data URI in HTML only
    expected_b64 = base64.b64encode(PNG_BYTES).decode("ascii")
    assert f"data:image/png;base64,{expected_b64}" in html_out
    assert expected_b64 not in result.document.model_dump_json()

    # ExitEvent targeting shape_id="101" hits the lower z-index Oval 93 (NOT shape_id="102")
    oval_101 = re.search(r'<svg[^>]*data-shape-id="101"[^>]*>', html_out)
    oval_102 = re.search(r'<svg[^>]*data-shape-id="102"[^>]*>', html_out)
    assert oval_101 is not None and 'data-exit-step="2"' in oval_101.group(0)
    assert oval_102 is not None and "data-exit-step=" not in oval_102.group(0)

    # Scripture badge, motion path, and hyperlink jump present
    assert "Scripture · Genesis 25:27 (NASB) · scale:md · overlay:base · 1 pen" in html_out
    assert 'data-motion-dx="25"' in html_out
    assert 'data-motion-dy="-10"' in html_out
    assert 'data-link-slide="4"' in html_out

    out_path = tmp_path / "nested" / "birthrights-preview.html"
    written = write_deck_preview_html(result, out_path)
    assert written == out_path
    assert out_path.read_text(encoding="utf-8") == html_out


# ---------------------------------------------------------------------------
# 4. DeckService & FastAPI POST /v1/preview Tests
# ---------------------------------------------------------------------------


def test_deck_service_render_preview_and_preview_to_file(tmp_path: Path) -> None:
    """DeckService.render_preview_html and preview_to_file delegate cleanly to preview helpers."""
    reader = _MockReader()
    service = DeckService(reader=reader)

    pptx_path = tmp_path / "11-Birthrights.pptx"
    pptx_path.write_bytes(b"mock-pptx")

    html_str = service.render_preview_html(pptx_path, slide_numbers=[1], initial_step=2)
    assert 'id="preview-canvas"' in html_str
    assert 'data-slide-number="1"' in html_str
    assert 'data-slide-number="4"' not in html_str

    out_html = tmp_path / "out" / "preview.html"
    extract_result, written = service.preview_to_file(pptx_path, out_html)
    assert written == out_html
    assert extract_result.document.file_name == "11-Birthrights.pptx"
    assert out_html.is_file()
    assert 'data-slide-number="4"' in out_html.read_text(encoding="utf-8")


def test_http_post_v1_preview_endpoint() -> None:
    """POST /v1/preview returns HTMLResponse and validates uploads and query parameters."""
    fastapi_app = create_app(service=DeckService(reader=_MockReader()))
    client = TestClient(fastapi_app)

    resp = client.post(
        "/v1/preview",
        files={"file": ("11-Birthrights.pptx", b"PK\x03\x04payload", "application/octet-stream")},
    )
    assert resp.status_code == 200
    assert resp.headers["content-type"].startswith("text/html")
    assert 'id="preview-canvas"' in resp.text
    assert 'data-slide-number="4"' in resp.text

    # Filtered single slide + include_linked=false
    filtered = client.post(
        "/v1/preview?slide=1&step=1&include_linked=false",
        files={"file": ("11-Birthrights.pptx", b"PK\x03\x04payload", "application/octet-stream")},
    )
    assert filtered.status_code == 200
    assert 'data-slide-number="1"' in filtered.text
    assert 'data-slide-number="4"' not in filtered.text

    # Non-existent slide -> 400
    missing_slide = client.post(
        "/v1/preview?slide=99",
        files={"file": ("11-Birthrights.pptx", b"PK\x03\x04payload", "application/octet-stream")},
    )
    assert missing_slide.status_code == 400

    # Bad extension & empty file -> 400
    assert (
        client.post(
            "/v1/preview",
            files={"file": ("notes.txt", b"hello", "text/plain")},
        ).status_code
        == 400
    )
    assert (
        client.post(
            "/v1/preview",
            files={"file": ("empty.pptx", b"", "application/octet-stream")},
        ).status_code
        == 400
    )

    # Corrupt archive -> 400
    bad_client = TestClient(
        create_app(service=DeckService(reader=_MockReader(error=zipfile.BadZipFile("corrupt"))))
    )
    corrupt_resp = bad_client.post(
        "/v1/preview",
        files={"file": ("corrupt.pptx", b"bad", "application/octet-stream")},
    )
    assert corrupt_resp.status_code == 400


# ---------------------------------------------------------------------------
# 5. CLI `hsu preview` Tests
# ---------------------------------------------------------------------------


def test_cli_preview_command_flags_default_paths_picker_and_open(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """hsu preview handles output paths, --slide/--step/--no-linked/--open, and deck picker."""
    assert _normalize_cli_args(["preview", "deck.pptx"]) == ["preview", "deck.pptx"]

    # Default output path inside repo vs outside repo
    repo_root = Path(__file__).resolve().parents[2]
    assert _default_preview_output_path(Path("14-Exodus.pptx"), cwd=repo_root) == (
        repo_root / ".tmp" / "previews" / "14-Exodus-preview.html"
    )
    assert _default_preview_output_path(Path("14-Exodus.pptx"), cwd=tmp_path) == (
        tmp_path.resolve() / "14-Exodus-preview.html"
    )

    corpus = tmp_path / "hsu-pptx"
    corpus.mkdir()
    deck = corpus / "11-Birthrights.pptx"
    deck.write_bytes(b"pptx-bytes")

    cli = create_cli_app(service_factory=lambda: DeckService(reader=_MockReader()))
    runner = CliRunner()

    launched: list[str] = []
    monkeypatch.setattr(typer, "launch", lambda url: launched.append(url))

    # Direct invocation with --output, --slide, --step, --no-linked, --open
    out_file = tmp_path / "previews" / "custom.html"
    res = runner.invoke(
        cli,
        [
            "preview",
            str(deck),
            "--output",
            str(out_file),
            "--slide",
            "1",
            "--step",
            "1",
            "--no-linked",
            "--open",
        ],
    )
    assert res.exit_code == 0, res.output
    assert out_file.is_file()
    content = out_file.read_text(encoding="utf-8")
    assert 'data-slide-number="1"' in content
    assert 'data-slide-number="4"' not in content
    assert launched == [str(out_file.resolve())]

    # Default output path when running outside repo
    monkeypatch.chdir(tmp_path)
    res_default = runner.invoke(cli, ["preview", str(deck)])
    assert res_default.exit_code == 0, res_default.output
    assert (tmp_path / "11-Birthrights-preview.html").is_file()

    # Interactive picker via HSU_PPTX_DIR
    monkeypatch.setenv("HSU_PPTX_DIR", str(corpus))
    picked_out = tmp_path / "picked.html"
    res_pick = runner.invoke(
        cli,
        ["preview", "--output", str(picked_out)],
        input="1\n",
    )
    assert res_pick.exit_code == 0, res_pick.output
    assert picked_out.is_file()

    # Interactive picker cancel (0)
    res_cancel = runner.invoke(cli, ["preview"], input="0\n")
    assert res_cancel.exit_code == 0

    # Validation errors exit 1
    assert runner.invoke(cli, ["preview", str(tmp_path / "missing.pptx")]).exit_code == 1
    bad_txt = tmp_path / "notes.txt"
    bad_txt.write_text("hi", encoding="utf-8")
    assert runner.invoke(cli, ["preview", str(bad_txt)]).exit_code == 1
    assert runner.invoke(cli, ["preview", str(deck), "--slide", "0"]).exit_code == 1
    assert runner.invoke(cli, ["preview", str(deck), "--step", "-1"]).exit_code == 1
    assert runner.invoke(cli, ["preview", str(deck), "--slide", "999"]).exit_code == 1


def test_preview_end_to_end_on_golden_pptx_fixture(tmp_path: Path) -> None:
    """Real golden .pptx fixture renders end-to-end through DeckService.preview_to_file."""
    golden_dir = Path(__file__).resolve().parents[1] / "fixtures" / "golden"
    pptx_files = sorted(golden_dir.glob("*.pptx"))
    assert pptx_files, "Expected at least one portable golden .pptx fixture"

    out_path = tmp_path / "golden-preview.html"
    result, written = DeckService().preview_to_file(pptx_files[0], out_path)
    assert written == out_path
    assert result.document.total_slides >= 1
    html_text = out_path.read_text(encoding="utf-8")
    assert 'id="preview-canvas"' in html_text
    assert 'id="preview-config"' in html_text


def test_scripture_scale_font_size_fallback() -> None:
    """Scripture blocks without explicit font_size fall back to scripture.scale (sm/md/lg/20px)."""
    mbs_data: dict[str, Any] = {
        "file_name": "scripture-scale.pptx",
        "source_dimensions": {"width": 960, "height": 540},
        "scale_factor": 1.0,
        "slides": [
            {
                "slide_number": 1,
                "static_content": [
                    {
                        "shape_id": "1",
                        "shape_name": "Scripture SM",
                        "shape_type": "text_box",
                        "static": True,
                        "layout": {"x": 20, "y": 20, "width": 400, "height": 80, "rotation": 0},
                        "text": "Small scripture",
                        "font": {"wrap": True, "color": "#000000"},
                        "is_scripture": True,
                        "scripture": {"is_scripture": True, "scale": "sm"},
                    },
                    {
                        "shape_id": "2",
                        "shape_name": "Scripture MD",
                        "shape_type": "text_box",
                        "static": True,
                        "layout": {"x": 20, "y": 110, "width": 400, "height": 80, "rotation": 0},
                        "text": "Medium scripture",
                        "font": {"wrap": True, "color": "#000000"},
                        "is_scripture": True,
                        "scripture": {"is_scripture": True, "scale": "md"},
                    },
                    {
                        "shape_id": "3",
                        "shape_name": "Scripture LG Paragraphs",
                        "shape_type": "text_box",
                        "static": True,
                        "layout": {"x": 20, "y": 200, "width": 400, "height": 80, "rotation": 0},
                        "text": "27 The boys grew up.",
                        "font": {"wrap": True, "color": "#000000"},
                        "scripture": {"is_scripture": True, "scale": "lg"},
                        "paragraphs": [
                            {
                                "align": "left",
                                "runs": [
                                    {"text": "27", "superscript": True},
                                    {"text": " The boys grew up."},
                                ],
                            }
                        ],
                    },
                    {
                        "shape_id": "4",
                        "shape_name": "Scripture Default",
                        "shape_type": "text_box",
                        "static": True,
                        "layout": {"x": 20, "y": 290, "width": 400, "height": 80, "rotation": 0},
                        "text": "Default scale scripture",
                        "font": {"wrap": True, "color": "#000000"},
                        "is_scripture": True,
                    },
                    {
                        "shape_id": "5",
                        "shape_name": "Scripture Explicit Size",
                        "shape_type": "text_box",
                        "static": True,
                        "layout": {"x": 20, "y": 380, "width": 400, "height": 60, "rotation": 0},
                        "text": "Explicit size wins",
                        "font": {"font_size": 28, "wrap": True, "color": "#000000"},
                        "is_scripture": True,
                        "scripture": {"is_scripture": True, "scale": "sm"},
                    },
                    {
                        "shape_id": "6",
                        "shape_name": "Plain Box",
                        "shape_type": "text_box",
                        "static": True,
                        "layout": {"x": 460, "y": 20, "width": 200, "height": 60, "rotation": 0},
                        "text": "Plain text",
                        "font": {"color": "#000000"},
                    },
                ],
            }
        ],
    }

    html_out = render_mbs_json_preview_html(mbs_data)

    def _box_style(shape_id: str) -> str:
        match = re.search(
            rf'data-shape-id="{shape_id}"[^>]*style="([^"]+)"',
            html_out,
        )
        assert match is not None, f"Box with data-shape-id={shape_id!r} not found"
        return match.group(1)

    assert "font-size:16px" in _box_style("1")
    assert "font-size:20px" in _box_style("2")
    assert "font-size:24px" in _box_style("3")
    assert "font-size:15.6px" in html_out  # 24 * 0.65 superscript run inherits lg fallback
    assert "font-size:20px" in _box_style("4")
    assert "font-size:28px" in _box_style("5")
    assert "font-size:" not in _box_style("6")
