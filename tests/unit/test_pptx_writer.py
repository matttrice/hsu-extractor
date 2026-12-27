"""Unit tests for pure-lxml PptxDeckWriter and ooxml_write modules."""

from __future__ import annotations

import io
import zipfile
from types import SimpleNamespace
from typing import Any

import pytest
from lxml import etree
from PIL import Image
from pptx import Presentation

from hsu_extractor.domain.assets import AssetRef, MediaBlob
from hsu_extractor.domain.document import (
    CustomShowDef,
    DeckDocument,
    SlideBackground,
    SlideNode,
)
from hsu_extractor.domain.elements import (
    AnimatedElement,
    ExitEvent,
    Hyperlink,
    PenSpan,
    PictureElement,
    ScriptureMeta,
    ScriptureOverlayHint,
    ShapeElement,
    StaticElement,
    TableCell,
    TableData,
    TableElement,
    TextParagraph,
    TextRun,
)
from hsu_extractor.domain.geometry import (
    ArcPath,
    BoundingBox,
    Dimensions,
    KeyframeSpec,
    LineEndpoints,
    MotionPath,
    Point2D,
)
from hsu_extractor.domain.styles import (
    AnimationPreset,
    AnimationSpec,
    ArrowEnds,
    CellBorders,
    CircleMarker,
    ColorValue,
    FontSpec,
    RectStroke,
    SlideTransition,
    StrokeSpec,
    TransitionSpec,
)
from hsu_extractor.pptx.namespaces import (
    A_NS,
    P14_NS,
    P_NS,
    R_NS,
    find,
    findall,
    get_shape_name,
    qn,
)
from hsu_extractor.pptx.ooxml_write.package import DEFAULT_MBS_THEME_SCHEME
from hsu_extractor.pptx.ooxml_write.text import (
    DEFAULT_SLIDE_HEIGHT_EMU,
    DEFAULT_SLIDE_WIDTH_EMU,
    EMU_PER_CANVAS_PX,
    SlideMetrics,
    map_export_font_name,
    parse_padding_px,
    resolve_color,
    sanitize_xml_text,
)
from hsu_extractor.pptx.reader import PptxDeckReader
from hsu_extractor.pptx.writer import PptxDeckWriter
from hsu_extractor.service.ports import ExportOptions, ExportRequest, ExtractRequest


def _make_png_bytes(
    width: int = 16,
    height: int = 12,
    color: tuple[int, int, int] = (0, 170, 255),
) -> bytes:
    """Create a valid in-memory PNG image payload."""
    buf = io.BytesIO()
    Image.new("RGB", (width, height), color).save(buf, format="PNG")
    return buf.getvalue()


def _make_jpeg_bytes(width: int = 10, height: int = 10) -> bytes:
    """Create a valid in-memory JPEG image payload."""
    buf = io.BytesIO()
    Image.new("RGB", (width, height), (255, 128, 0)).save(buf, format="JPEG")
    return buf.getvalue()


def _make_media_blob(filename: str, data: bytes, mime_type: str = "image/png") -> MediaBlob:
    """Build a MediaBlob with matching AssetRef metadata."""
    return MediaBlob(
        ref=AssetRef(
            id=filename,
            filename=filename,
            media_path=f"media/{filename}",
            mime_type=mime_type,
            byte_size=len(data),
        ),
        data=data,
    )


def _make_doc(
    slides: list[SlideNode] | None = None,
    *,
    linked_slides: dict[str, SlideNode] | None = None,
    custom_shows: dict[str, CustomShowDef] | None = None,
    theme_colors: dict[str, str] | None = None,
    file_name: str = "sample.pptx",
    deck_id: str | None = "sample",
    title: str | None = "Sample Deck",
) -> DeckDocument:
    """Create a minimal schema-valid DeckDocument for writer unit tests."""
    vis = slides if slides is not None else []
    hid = linked_slides if linked_slides is not None else {}
    shows = custom_shows if custom_shows is not None else {}
    return DeckDocument(
        deck_id=deck_id,
        title=title,
        file_name=file_name,
        images_folder=deck_id or "sample",
        total_slides=len(vis),
        total_custom_shows=len(shows),
        total_linked_slides=len(hid),
        source_dimensions=Dimensions(width=960, height=540),
        scale_factor=1.0,
        theme_colors=theme_colors or {},
        custom_shows=shows,
        linked_slides=hid,
        slides=vis,
    )


def _find_shape_by_name(slide_root: etree._Element, name: str) -> etree._Element:
    """Locate a p:sp or p:cxnSp element on a slide by exact cNvPr@name."""
    for tag in ("p:sp", "p:cxnSp", "p:pic", "p:graphicFrame"):
        for elem in findall(slide_root, f".//{tag}"):
            if get_shape_name(elem) == name:
                return elem
    raise AssertionError(f"Shape {name!r} not found in slide XML")


def _write_and_open(
    doc: DeckDocument,
    assets: list[MediaBlob] | None = None,
    options: ExportOptions | None = None,
) -> tuple[bytes, Any, dict[str, bytes], list[Any]]:
    """Write a DeckDocument to PPTX, open with python-pptx, and return parts + diagnostics."""
    writer = PptxDeckWriter()
    req = ExportRequest(
        document=doc,
        assets=assets or [],
        options=options or ExportOptions(),
    )
    res = writer.write(req)
    prs = Presentation(io.BytesIO(res.pptx_bytes))
    parts: dict[str, bytes] = {}
    with zipfile.ZipFile(io.BytesIO(res.pptx_bytes), "r") as zf:
        for name in zf.namelist():
            parts[name] = zf.read(name)
    return res.pptx_bytes, prs, parts, res.diagnostics


def test_text_helpers_color_padding_font_and_sanitization() -> None:
    """Helper functions normalize colors, CSS padding, fonts, and invalid XML chars cleanly."""
    assert resolve_color("var(--bg-level-2)") == ("00AAFF", None)
    assert resolve_color("--stroke-cmd-law") == ("FD8017", None)
    assert resolve_color("#0f8") == ("00FF88", None)
    assert resolve_color("rgba(255, 0, 128, 0.5)") == ("FF0080", 0.5)
    assert resolve_color("rgb(10, 20, 30)") == ("0A141E", None)
    assert resolve_color("transparent") == (None, None)
    assert resolve_color("crimson") == ("DC143C", None)
    assert resolve_color(
        None,
        ColorValue(mbs_token="--bg-danger", opacity=0.25),
    ) == ("FF0000", 0.25)
    assert resolve_color(
        None,
        ColorValue(theme_color="accent1"),
        theme_colors={"accent1": "#1EA8F2"},
    ) == ("1EA8F2", None)
    assert resolve_color("not-a-color", default_hex="#123456") == ("123456", None)

    assert parse_padding_px(None) == (0.0, 0.0, 0.0, 0.0)
    assert parse_padding_px(8) == (8.0, 8.0, 8.0, 8.0)
    assert parse_padding_px("10px") == (10.0, 10.0, 10.0, 10.0)
    assert parse_padding_px("4px 12px") == (4.0, 12.0, 4.0, 12.0)
    assert parse_padding_px("2 4 6") == (2.0, 4.0, 6.0, 4.0)
    assert parse_padding_px("1px 2px 3px 4px") == (1.0, 2.0, 3.0, 4.0)
    assert parse_padding_px("invalid") == (0.0, 0.0, 0.0, 0.0)

    assert map_export_font_name(None) == "Arial"
    assert map_export_font_name("Arimo") == "Arial"
    assert map_export_font_name("Archivo Black") == "Arial Black"
    assert map_export_font_name("+mj-lt") == "Arial"
    assert map_export_font_name("Georgia") == "Georgia"

    assert sanitize_xml_text("A\x00B\x0bC\r\nD\x07") == "AB\nC\nD"

    metrics = SlideMetrics()
    assert metrics.emu_per_x == EMU_PER_CANVAS_PX
    assert metrics.x_emu(960) == DEFAULT_SLIDE_WIDTH_EMU
    assert metrics.y_emu(540) == DEFAULT_SLIDE_HEIGHT_EMU
    assert metrics.font_sz_centipt(24.0) == 2400


def test_package_defaults_widescreen_theme_custom_dimensions_and_filenames() -> None:
    """OPC package emits 16:9 widescreen dimensions, MBS theme, empty deck, and filenames."""
    doc = _make_doc(slides=[], file_name="11-Birthrights.ir.json", deck_id="11-Birthrights")
    writer = PptxDeckWriter()
    res = writer.write(ExportRequest(document=doc))
    assert res.file_name == "11-Birthrights.pptx"
    assert res.diagnostics == []

    prs = Presentation(io.BytesIO(res.pptx_bytes))
    assert prs.slide_width == DEFAULT_SLIDE_WIDTH_EMU
    assert prs.slide_height == DEFAULT_SLIDE_HEIGHT_EMU
    assert len(prs.slides) == 0

    with zipfile.ZipFile(io.BytesIO(res.pptx_bytes), "r") as zf:
        pres_root = etree.fromstring(zf.read("ppt/presentation.xml"))
        sld_sz = find(pres_root, "p:sldSz")
        assert sld_sz is not None
        assert sld_sz.get("cx") == "12192000"
        assert sld_sz.get("cy") == "6858000"
        assert sld_sz.get("type") == "screen16x9"

        theme_root = etree.fromstring(zf.read("ppt/theme/theme1.xml"))
        lt1 = find(theme_root, ".//a:clrScheme/a:lt1/a:srgbClr")
        accent1 = find(theme_root, ".//a:clrScheme/a:accent1/a:srgbClr")
        assert lt1 is not None and lt1.get("val") == DEFAULT_MBS_THEME_SCHEME["lt1"].lstrip("#")
        assert (
            accent1 is not None
            and accent1.get("val") == DEFAULT_MBS_THEME_SCHEME["accent1"].lstrip("#")
        )

    # Custom slide dimensions via duck-typed options object & embed_media=False.
    doc_themed = _make_doc(
        slides=[SlideNode(slide_number=1)],
        theme_colors={"ACCENT_1 (5)": "#ABCDEF"},
        file_name="deck.json",
    )
    custom_opts = SimpleNamespace(
        preserve_theme=True,
        embed_media=False,
        slide_width_emu=9_144_000,
        slide_height_emu=6_858_000,
    )
    req_custom = ExportRequest.model_construct(
        document=doc_themed,
        assets=[_make_media_blob("unused.png", _make_png_bytes())],
        options=custom_opts,  # type: ignore[arg-type]
    )
    res_custom = writer.write(req_custom)
    assert res_custom.file_name == "deck.pptx"
    prs_custom = Presentation(io.BytesIO(res_custom.pptx_bytes))
    assert prs_custom.slide_width == 9_144_000
    assert prs_custom.slide_height == 6_858_000
    with zipfile.ZipFile(io.BytesIO(res_custom.pptx_bytes), "r") as zf:
        assert not any(n.startswith("ppt/media/") for n in zf.namelist())
        theme_root = etree.fromstring(zf.read("ppt/theme/theme1.xml"))
        acc1 = find(theme_root, ".//a:clrScheme/a:accent1/a:srgbClr")
        assert acc1 is not None and acc1.get("val") == "ABCDEF"

    # Empty file_name falls back to deck_id or presentation.pptx.
    res_fallback = writer.write(
        ExportRequest(document=_make_doc(file_name="", deck_id=None))
    )
    assert res_fallback.file_name == "presentation.pptx"


def test_standard_shapes_roundrect_per_side_rect_stroke_and_z_order() -> None:
    """Emits preset shapes, roundRect adj, per-side RectStroke connectors, and explicit z-order."""
    static_items: list[StaticElement] = [
        ShapeElement(
            shape_name="Top Z Label",
            shape_type="text_box",
            z_index=10,
            layout=BoundingBox(x=10, y=10, width=200, height=40),
            text="On Top",
            font=FontSpec(font_size=20, bold=True),
        ),
        ShapeElement(
            shape_name="Rounded Card",
            shape_type="rect",
            preset_geometry="rect",
            z_index=2,
            layout=BoundingBox(x=50, y=60, width=200, height=100, rotation=15),
            corner_radius=20,
            fill="var(--bg-level-2)",
            rect_stroke=RectStroke(width=2, color="var(--stroke-level-0)", dash="dash"),
        ),
        ShapeElement(
            shape_name="Per-Side Box",
            shape_type="rect",
            z_index=3,
            layout=BoundingBox(x=300, y=60, width=160, height=80, rotation=30),
            fill="#E8E8E8",
            rect_stroke=RectStroke(
                width=2,
                color="#000000",
                top=StrokeSpec(width=4, color="#FF0000"),
                right=StrokeSpec(width=0),
                bottom=StrokeSpec(width=2, color="#0000CC", dash="dot"),
                left=StrokeSpec(width=3, color="#FD8017"),
            ),
        ),
        ShapeElement(
            shape_name="Circle Shape",
            shape_type="circle",
            z_index=4,
            layout=BoundingBox(x=520, y=60, width=80, height=80),
            fill="#05D000",
            line=StrokeSpec(width=3, color="#000000", linecap="round", linejoin="round"),
        ),
        ShapeElement(
            shape_name="Diamond Shape",
            shape_type="diamond",
            z_index=5,
            layout=BoundingBox(x=640, y=60, width=80, height=80),
            fill=None,
            line=StrokeSpec(width=2, color="#B01A1A", linejoin="bevel"),
        ),
        ShapeElement(
            shape_name="Block Arrow",
            shape_type="arrow",
            preset_geometry="rightArrow",
            z_index=6,
            layout=BoundingBox(x=50, y=220, width=140, height=40),
            fill="#0000CC",
        ),
    ]
    doc = _make_doc(slides=[SlideNode(slide_number=1, static_content=static_items)])
    pptx_bytes, prs, parts, diags = _write_and_open(doc)
    assert diags == []
    assert len(prs.slides) == 1

    s1 = etree.fromstring(parts["ppt/slides/slide1.xml"])
    sp_tree = find(s1, ".//p:spTree")
    assert sp_tree is not None

    # Verify explicit z-order: Rounded Card (z=2) precedes Per-Side Box (z=3) and Top Z Label.
    names_in_order = [
        cnv.get("name")
        for cnv in findall(sp_tree, ".//p:cNvPr")
        if cnv.get("id") != "1"
    ]
    assert names_in_order.index("Rounded Card") < names_in_order.index("Per-Side Box")
    assert names_in_order.index("Per-Side Box") < names_in_order.index("Top Z Label")

    # Verify roundRect adj calculation: 20 / min(200, 100) * 100000 = 20000.
    rounded_sp = _find_shape_by_name(s1, "Rounded Card")
    rounded_gd = find(rounded_sp, './/a:prstGeom[@prst="roundRect"]/a:avLst/a:gd')
    assert rounded_gd is not None
    assert rounded_gd.get("fmla") == "val 20000"

    # Verify Per-Side Box emits border noFill on p:sp + 3 edge connectors (right width=0 skipped).
    per_side_sp = _find_shape_by_name(s1, "Per-Side Box")
    assert find(per_side_sp, "p:spPr/a:ln/a:noFill") is not None
    edge_names = [n for n in names_in_order if n and n.startswith("Per-Side Box (")]
    assert edge_names == [
        "Per-Side Box (top border)",
        "Per-Side Box (bottom border)",
        "Per-Side Box (left border)",
    ]

    # Verify Diamond Shape has explicit a:noFill so PowerPoint keeps it transparent.
    diamond_sp = _find_shape_by_name(s1, "Diamond Shape")
    assert find(diamond_sp, "p:spPr/a:noFill") is not None

    # Round-trip check with PptxDeckReader.
    rt = PptxDeckReader().read(ExtractRequest(source=pptx_bytes)).document
    by_name = {el.shape_name: el for el in rt.slides[0].static_content}
    assert by_name["Circle Shape"].kind == "shape"
    assert by_name["Circle Shape"].preset_geometry == "ellipse"
    assert by_name["Block Arrow"].kind == "shape"
    assert by_name["Block Arrow"].preset_geometry == "rightArrow"


def test_connectors_arcs_freeform_svg_and_polygons() -> None:
    """Connectors, quadratic & elliptical arcs, freeform SVG paths, and polygons round-trip."""
    static_items: list[StaticElement] = [
        ShapeElement(
            shape_name="Diag Connector FlipHV",
            shape_type="connector",
            line_endpoints=LineEndpoints(start=Point2D(x=300, y=200), end=Point2D(x=100, y=80)),
            line=StrokeSpec(width=4, color="#0000CC", dash="sysDash", linecap="round"),
            arrow_ends=ArrowEnds(head_end="oval", tail_end="triangle", head_size=4),
            start_marker=CircleMarker(radius=6, fill="#0000CC"),
        ),
        ShapeElement(
            shape_name="Quad Arc With Shift",
            shape_type="arc",
            arc_path=ArcPath(
                start=Point2D(x=100, y=350),
                end=Point2D(x=340, y=350),
                curve=-120,
                shift=30,
                large_arc=False,
            ),
            line=StrokeSpec(width=4, color="#FD8017"),
            arrow_ends=ArrowEnds(tail_end="triangle"),
        ),
        ShapeElement(
            shape_name="Elliptical Large Arc",
            shape_type="arc",
            arc_path=ArcPath(
                start=Point2D(x=460, y=300),
                end=Point2D(x=532, y=372),
                curve=120,
                large_arc=True,
                rx=72,
                ry=72,
            ),
            line=StrokeSpec(width=3, color="#00AAFF"),
            arrow_ends=ArrowEnds(tail_end="triangle"),
        ),
        ShapeElement(
            shape_name="Elliptical Sagitta Arc",
            shape_type="arc",
            arc_path=ArcPath(
                start=Point2D(x=640, y=300),
                end=Point2D(x=700, y=300),
                curve=-50,
                large_arc=True,
            ),
            line=StrokeSpec(width=3, color="#B01A1A"),
        ),
        ShapeElement(
            shape_name="Freeform SVG",
            shape_type="freeform",
            layout=BoundingBox(x=50, y=410, width=120, height=80),
            svg_path=(
                "M 0,80 L 40,20 H 80 V 60 Q 100,10 120,40 T 120,80 "
                "C 100,80 60,70 40,80 S 10,80 0,80 Z"
            ),
            fill="#E8E8E8",
            line=StrokeSpec(width=2, color="#000000"),
        ),
        ShapeElement(
            shape_name="Triangle Polygon",
            shape_type="polygon",
            layout=BoundingBox(x=240, y=410, width=100, height=86),
            polygon_points=[Point2D(x=50, y=0), Point2D(x=100, y=86), Point2D(x=0, y=86)],
            fill="#FFFF00",
            line=StrokeSpec(width=2, color="#000000"),
        ),
        ShapeElement(
            shape_name="NoLayout Polygon",
            shape_type="polygon",
            polygon_points=[Point2D(x=400, y=410), Point2D(x=480, y=450), Point2D(x=400, y=490)],
            fill="#00AAFF",
        ),
        ShapeElement(
            shape_name="SVG Elliptical Cmd",
            shape_type="freeform",
            layout=BoundingBox(x=540, y=410, width=100, height=80),
            svg_path="M 10,40 A 40 30 0 1 1 90,40",
            line=StrokeSpec(width=2, color="#0000CC"),
        ),
    ]
    doc = _make_doc(slides=[SlideNode(slide_number=1, static_content=static_items)])
    pptx_bytes, prs, parts, diags = _write_and_open(doc)
    assert diags == []
    assert len(prs.slides) == 1

    # Verify elliptical large arc emits 2..4 a:cubicBezTo segments inside a:custGeom.
    s1 = etree.fromstring(parts["ppt/slides/slide1.xml"])
    larc_sp = _find_shape_by_name(s1, "Elliptical Large Arc")
    large_arc_cubics = findall(larc_sp, ".//a:cubicBezTo")
    assert 2 <= len(large_arc_cubics) <= 4

    # Round-trip check via PptxDeckReader.
    rt = PptxDeckReader().read(ExtractRequest(source=pptx_bytes)).document
    by_name = {el.shape_name: el for el in rt.slides[0].static_content}

    cxn = by_name["Diag Connector FlipHV"]
    assert isinstance(cxn, ShapeElement)
    expected_ep = LineEndpoints(start=Point2D(x=300, y=200), end=Point2D(x=100, y=80))
    assert cxn.line_endpoints == expected_ep
    assert cxn.arrow_ends is not None
    assert cxn.arrow_ends.head_end == "oval"
    assert cxn.arrow_ends.tail_end == "triangle"
    assert cxn.start_marker is not None

    qarc = by_name["Quad Arc With Shift"]
    assert isinstance(qarc, ShapeElement)
    assert qarc.arc_path is not None
    assert qarc.arc_path.start == Point2D(x=100, y=350)
    assert qarc.arc_path.end == Point2D(x=340, y=350)
    assert abs(float(qarc.arc_path.curve) - (-120)) <= 2
    assert qarc.arc_path.shift is not None and abs(float(qarc.arc_path.shift) - 30) <= 2

    larc = by_name["Elliptical Large Arc"]
    assert isinstance(larc, ShapeElement)
    assert larc.arc_path is not None
    assert larc.arc_path.start == Point2D(x=460, y=300)
    assert larc.arc_path.end == Point2D(x=532, y=372)

    poly = by_name["Triangle Polygon"]
    assert isinstance(poly, ShapeElement)
    assert poly.svg_path is not None
    assert "Z" in poly.svg_path


def test_pictures_missing_assets_backgrounds_and_transitions() -> None:
    """Pictures embed deduplicated media, emit MISSING_ASSET placeholder, plus bg & transitions."""
    png_bytes = _make_png_bytes()
    jpg_bytes = _make_jpeg_bytes()
    assets = [
        _make_media_blob("photo.png", png_bytes, "image/png"),
        _make_media_blob("photo.png", png_bytes, "image/png"),  # Duplicate filename deduped
        _make_media_blob("bg.jpg", jpg_bytes, "image/jpeg"),
    ]

    slide1 = SlideNode(
        slide_number=1,
        background=SlideBackground(
            image="bg.jpg",
            elements=[
                ShapeElement(
                    shape_name="BG Watermark",
                    layout=BoundingBox(x=0, y=0, width=960, height=540),
                    fill="#F4F4F4",
                )
            ],
        ),
        transition=SlideTransition(
            effect="wipe-right",
            raw_type="wipe",
            direction="r",
            duration_ms=400,
            advance_on_click=True,
        ),
        static_content=[
            PictureElement(
                shape_name="Main Photo",
                image="photo.png",
                description="Diagram photo",
                layout=BoundingBox(x=60, y=60, width=200, height=150, rotation=5),
                line=StrokeSpec(width=2, color="#000000"),
                hyperlink=Hyperlink(type="url", url="https://example.org"),
            ),
            PictureElement(
                shape_name="Missing Photo",
                image="does_not_exist.png",
                layout=BoundingBox(x=320, y=60, width=200, height=150),
            ),
        ],
    )
    slide2 = SlideNode(
        slide_number=2,
        background=SlideBackground(image="missing_bg.png", fill="#E8E8E8"),
        transition=SlideTransition(effect="fly-left", duration_ms=900, advance_on_click=False),
    )
    doc = _make_doc(slides=[slide1, slide2])
    pptx_bytes, prs, parts, diags = _write_and_open(doc, assets=assets)
    assert len(prs.slides) == 2

    # Missing asset diagnostics for both Missing Photo and missing_bg.png.
    missing_codes = [d for d in diags if d.code == "MISSING_ASSET"]
    assert len(missing_codes) == 2

    # Media deduplicated & Content_Types has png and jpg defaults.
    media_parts = [k for k in parts if k.startswith("ppt/media/")]
    assert sorted(media_parts) == ["ppt/media/bg.jpg", "ppt/media/photo.png"]
    ct_text = parts["[Content_Types].xml"].decode("utf-8")
    assert 'Extension="png"' in ct_text and 'ContentType="image/png"' in ct_text
    assert 'Extension="jpg"' in ct_text and 'ContentType="image/jpeg"' in ct_text

    # Slide 1 background blipFill + watermark at bottom of spTree + transition p14:dur="400".
    s1 = etree.fromstring(parts["ppt/slides/slide1.xml"])
    assert find(s1, "p:cSld/p:bg/p:bgPr/a:blipFill/a:blip") is not None
    trans1 = find(s1, "p:transition")
    assert trans1 is not None
    assert trans1.get(f"{{{P14_NS}}}dur") == "400"
    assert trans1.get("advClick") == "1"
    cnv_names = [c.get("name") for c in findall(s1, ".//p:spTree//p:cNvPr") if c.get("id") != "1"]
    assert cnv_names[0] == "BG Watermark"

    # Slide 2 fell back to solid fill #E8E8E8 and slow push transition.
    s2 = etree.fromstring(parts["ppt/slides/slide2.xml"])
    bg2_clr = find(s2, "p:cSld/p:bg/p:bgPr/a:solidFill/a:srgbClr")
    assert bg2_clr is not None and bg2_clr.get("val") == "E8E8E8"
    trans2 = find(s2, "p:transition")
    assert trans2 is not None and trans2.get("spd") == "slow"
    assert find(trans2, "p:push") is not None

    # Round-trip check with PptxDeckReader.
    rt = PptxDeckReader().read(ExtractRequest(source=pptx_bytes)).document
    assert rt.slides[0].background is not None and rt.slides[0].background.image == "bg.jpg"
    assert rt.slides[0].transition is not None and rt.slides[0].transition.duration_ms == 400
    rt_pics = [e for e in rt.slides[0].static_content if isinstance(e, PictureElement)]
    assert len(rt_pics) == 1
    assert rt_pics[0].description == "Diagram photo"
    assert rt_pics[0].hyperlink is not None and rt_pics[0].hyperlink.url == "https://example.org"


def test_table_merges_borders_fills_and_typography() -> None:
    """Tables preserve col_span, row_span, h_merge, v_merge, cell borders, fills, and fonts."""
    border = StrokeSpec(width=2, color="#000000")
    table_elem = TableElement(
        shape_name="Study Matrix",
        layout=BoundingBox(x=80, y=80, width=400, height=180),
        table=TableData(
            rows=3,
            cols=2,
            col_widths=[200, 200],
            row_heights=[60, 60, 60],
            cells=[
                [
                    TableCell(
                        text="Header",
                        font=FontSpec(font_size=16, bold=True, align="center", v_align="middle"),
                        fill="#E8E8E8",
                        borders=CellBorders(left=border, right=border, top=border, bottom=border),
                        col_span=2,
                    ),
                    TableCell(h_merge=True),
                ],
                [
                    TableCell(
                        text="Spanning Row",
                        font=FontSpec(font_size=14, color="#0000CC", v_align="top"),
                        row_span=2,
                        borders=CellBorders(left=border),
                    ),
                    TableCell(
                        text="Line 1<br><em>Line 2</em>",
                        font=FontSpec(font_size=12, align="right"),
                    ),
                ],
                [
                    TableCell(v_merge=True),
                    # Intentionally omit second cell to test row padding
                ],
            ],
        ),
    )
    doc = _make_doc(slides=[SlideNode(slide_number=1, static_content=[table_elem])])
    pptx_bytes, prs, _, diags = _write_and_open(doc)
    assert diags == []
    assert len(prs.slides) == 1

    rt = PptxDeckReader().read(ExtractRequest(source=pptx_bytes)).document
    rt_tbl = rt.slides[0].static_content[0]
    assert isinstance(rt_tbl, TableElement)
    assert rt_tbl.table.rows == 3
    assert rt_tbl.table.cols == 2
    assert rt_tbl.table.col_widths == [200, 200]
    assert rt_tbl.table.row_heights == [60, 60, 60]
    assert rt_tbl.table.cells[0][0].col_span == 2
    assert rt_tbl.table.cells[0][1].h_merge is True
    assert rt_tbl.table.cells[1][0].row_span == 2
    assert rt_tbl.table.cells[2][0].v_merge is True
    assert rt_tbl.table.cells[0][0].fill == "#E8E8E8"
    assert rt_tbl.table.cells[0][0].borders is not None
    assert rt_tbl.table.cells[0][0].borders.top is not None
    assert rt_tbl.table.cells[1][1].text == "Line 1<br><em>Line 2</em>"


def test_typography_paragraphs_html_padding_and_font_mapping() -> None:
    """Mixed paragraphs, HTML inline tags, padding, word_wrap, and font names serialize cleanly."""
    static_items: list[StaticElement] = [
        ShapeElement(
            shape_name="Mixed Paragraphs",
            shape_type="text_box",
            layout=BoundingBox(x=40, y=40, width=360, height=120, padding="4px 8px 6px 10px"),
            font=FontSpec(font_name="Arimo", v_align="middle", word_wrap=False),
            paragraphs=[
                TextParagraph(
                    align="center",
                    runs=[
                        TextRun(
                            text="Bold Header",
                            font_size=24,
                            font_name="Archivo Black",
                            bold=True,
                            color="#0000CC",
                        )
                    ],
                ),
                TextParagraph(
                    align="left",
                    runs=[
                        TextRun(text="H", font_size=16),
                        TextRun(text="2", font_size=16, subscript=True),
                        TextRun(text="O & 1", font_size=16),
                        TextRun(text="st", font_size=16, superscript=True),
                        TextRun(text=" underlined", font_size=16, italic=True, underline=True),
                    ],
                ),
            ],
        ),
        ShapeElement(
            shape_name="HTML Markup Box",
            shape_type="text_box",
            layout=BoundingBox(x=40, y=200, width=360, height=120, padding=8),
            text=(
                "<strong>Bold</strong> <em>Italic</em> <u>Under</u> <s>Strike</s> "
                '<mark style="background:#00FF00">Marked</mark> '
                '<span style="color:#FF0000">Red</span><br>Line <sup>2</sup> and <sub>3</sub>'
            ),
            font=FontSpec(font_size=18, color="#000000", wrap=True),
        ),
    ]
    doc = _make_doc(slides=[SlideNode(slide_number=1, static_content=static_items)])
    pptx_bytes, _, parts, diags = _write_and_open(doc)
    assert diags == []

    s1 = etree.fromstring(parts["ppt/slides/slide1.xml"])
    mixed_sp = _find_shape_by_name(s1, "Mixed Paragraphs")
    mixed_body = find(mixed_sp, "p:txBody/a:bodyPr")
    assert mixed_body is not None
    assert mixed_body.get("wrap") == "none"
    assert mixed_body.get("anchor") == "ctr"
    assert mixed_body.get("tIns") == str(round(4 * EMU_PER_CANVAS_PX))
    assert mixed_body.get("rIns") == str(round(8 * EMU_PER_CANVAS_PX))
    assert mixed_body.get("bIns") == str(round(6 * EMU_PER_CANVAS_PX))
    assert mixed_body.get("lIns") == str(round(10 * EMU_PER_CANVAS_PX))

    latin_fonts = [el.get("typeface") for el in findall(mixed_sp, ".//a:latin")]
    assert "Arial Black" in latin_fonts
    assert "Arial" in latin_fonts

    html_sp = _find_shape_by_name(s1, "HTML Markup Box")
    hl = find(html_sp, ".//a:highlight/a:srgbClr")
    assert hl is not None and hl.get("val") == "00FF00"

    rt = PptxDeckReader().read(ExtractRequest(source=pptx_bytes)).document
    by_name = {el.shape_name: el for el in rt.slides[0].static_content}
    mixed_rt = by_name["Mixed Paragraphs"]
    assert isinstance(mixed_rt, ShapeElement)
    assert len(mixed_rt.paragraphs) == 2
    assert mixed_rt.paragraphs[0].runs[0].font_name == "Arial Black"
    assert mixed_rt.paragraphs[0].runs[0].font_size == 24.0


def test_scripture_title_static_pen_and_stepped_pen_overlays() -> None:
    """ScriptureBlock renders title/scale, static Pen styles, and stepped Pen overlay shapes."""
    static_items: list[StaticElement] = [
        ShapeElement(
            shape_name="Scripture Block",
            shape_type="text_box",
            layout=BoundingBox(x=40, y=60, width=880, height=220),
            text="<sup>16</sup> For God so loved the world that He gave His only begotten Son.",
            font=FontSpec(color="#000000"),
            is_scripture=True,
            scripture=ScriptureMeta(
                is_scripture=True,
                title="John 3:16",
                version="NKJV",
                scale="lg",
                inline=False,
                pens=[
                    PenSpan(
                        text="so loved",
                        step=None,
                        highlight=True,
                        underline="#FF0000",
                        bold=True,
                    ),
                    PenSpan(
                        text="the world",
                        step=1,
                        exit_step=2,
                        highlight="#00FF00",
                        italic=True,
                        color="#0000CC",
                    ),
                    PenSpan(
                        text="begotten Son",
                        step=2,
                        highlight=True,
                        bold=True,
                    ),
                    PenSpan(
                        start_offset=3,
                        end_offset=10,
                        step=None,
                        highlight=False,
                        italic=True,
                    ),
                ],
            ),
        ),
        ShapeElement(
            shape_name="Inline Scripture",
            shape_type="text_box",
            layout=BoundingBox(x=40, y=280, width=880, height=60),
            text="<sup>23</sup> for all have sinned and fall short of the glory of God.",
            is_scripture=True,
            scripture=ScriptureMeta(
                is_scripture=True,
                title="Romans 3:23",
                version="NIV",
                scale="sm",
                inline=True,
            ),
        ),
        # Existing PPTX overlay_hint pair must NOT synthesize duplicate overlays.
        ShapeElement(
            shape_name="PPTX Base",
            shape_type="text_box",
            layout=BoundingBox(x=40, y=320, width=880, height=120),
            text="<sup>1</sup> In the beginning God created the heavens.",
            is_scripture=True,
            scripture=ScriptureMeta(
                is_scripture=True,
                title="Genesis 1:1",
                scale="sm",
                inline=True,
                overlay_hint=ScriptureOverlayHint(role="base", paired_shape_id="99"),
                pens=[PenSpan(text="heavens", step=1, highlight=True)],
            ),
        ),
    ]
    doc = _make_doc(slides=[SlideNode(slide_number=1, static_content=static_items)])
    pptx_bytes, prs, parts, diags = _write_and_open(doc)
    assert diags == []
    assert len(prs.slides) == 1

    s1 = etree.fromstring(parts["ppt/slides/slide1.xml"])
    names = [c.get("name") for c in findall(s1, ".//p:spTree//p:cNvPr") if c.get("id") != "1"]
    assert "Scripture Block" in names
    assert "Scripture Block Pen Overlay 1" in names
    assert "Scripture Block Pen Overlay 2" in names
    # No duplicate overlay emitted for PPTX Base because overlay_hint is set.
    assert not any(n and n.startswith("PPTX Base Pen Overlay") for n in names)

    # Verify Scripture Block rendered title header + lg scale (24pt = 2400) + static highlight.
    base_sp = _find_shape_by_name(s1, "Scripture Block")
    base_texts = [t.text for t in findall(base_sp, ".//a:t") if t.text]
    assert base_texts[0] == "John 3:16 (NKJV)"
    base_hl = find(base_sp, ".//a:highlight/a:srgbClr")
    assert base_hl is not None and base_hl.get("val") == "FFFF00"

    # Verify Overlay 1 has opaque backing fill (#F4F4F4 theme lt1), green highlight on
    # "the world", static yellow highlight retained, and full-opacity text (zero alpha="0").
    ov1_sp = _find_shape_by_name(s1, "Scripture Block Pen Overlay 1")
    ov1_fill = find(ov1_sp, "p:spPr/a:solidFill/a:srgbClr")
    assert ov1_fill is not None and ov1_fill.get("val") == "F4F4F4"
    ov1_hls = [el.get("val") for el in findall(ov1_sp, ".//a:highlight/a:srgbClr")]
    assert "00FF00" in ov1_hls
    assert "FFFF00" in ov1_hls
    ov1_alphas = [a.get("val") for a in findall(ov1_sp, ".//a:alpha")]
    assert "0" not in ov1_alphas

    # Verify Overlay 2 retains static pen and activates step 2 pen after step 1 pen exited.
    ov2_sp = _find_shape_by_name(s1, "Scripture Block Pen Overlay 2")
    ov2_fill = find(ov2_sp, "p:spPr/a:solidFill/a:srgbClr")
    assert ov2_fill is not None and ov2_fill.get("val") == "F4F4F4"
    ov2_hls = [el.get("val") for el in findall(ov2_sp, ".//a:highlight/a:srgbClr")]
    assert "00FF00" not in ov2_hls
    assert "FFFF00" in ov2_hls

    # Verify Inline Scripture prepended inline title on paragraph 1.
    inline_sp = _find_shape_by_name(s1, "Inline Scripture")
    inline_texts = [t.text for t in findall(inline_sp, ".//a:t") if t.text]
    assert inline_texts[0] == "Romans 3:23 (NIV) "

    # Verify timing registered Overlay 1 entrance, Overlay 2 entrance, and withEffect hide of Ov1.
    rt = PptxDeckReader().read(ExtractRequest(source=pptx_bytes)).document
    assert any(el.shape_name == "Scripture Block" for el in rt.slides[0].static_content)
    anim_names = [e.shape_name for e in rt.slides[0].animation_sequence]
    assert "Scripture Block Pen Overlay 1" in anim_names
    assert "Scripture Block Pen Overlay 2" in anim_names
    exits = [e for e in rt.slides[0].animation_sequence if isinstance(e, ExitEvent)]
    ov1_exits = [ex for ex in exits if ex.shape_name == "Scripture Block Pen Overlay 1"]
    assert len(ov1_exits) == 1
    assert ov1_exits[0].timing == "with"


def test_animations_all_presets_exits_motion_paths_and_keyframes() -> None:
    """Animations emit mainSeq click groups, presets, easing, exits, motion paths, and keyframes."""
    presets: list[AnimationPreset] = [
        "fade",
        "fly-up",
        "fly-down",
        "fly-left",
        "fly-right",
        "wipe",
        "wipe-up",
        "wipe-down",
        "wipe-left",
        "wipe-right",
        "scale",
        "none",
    ]
    animated: list[AnimatedElement] = []
    for idx, preset in enumerate(presets, start=1):
        animated.append(
            ShapeElement(
                shape_id=str(100 + idx),
                shape_name=f"Preset {preset}",
                layout=BoundingBox(
                    x=20 + (idx % 4) * 200,
                    y=20 + (idx // 4) * 60,
                    width=150,
                    height=40,
                ),
                text=preset,
                animation=AnimationSpec(
                    sequence=idx,
                    step=1 if idx <= 2 else idx - 1,
                    timing="click" if idx != 2 else "with",
                    delay=200 if idx == 3 else 0,
                    entrance_effect=preset,
                    duration=600,
                    easing="ease-in" if idx == 1 else ("ease-out" if idx == 2 else "ease-in-out"),
                ),
            )
        )

    # Connector with draw animation + entrance motion path + exit_step
    animated.append(
        ShapeElement(
            shape_id="200",
            shape_name="Drawn Arrow",
            shape_type="connector",
            line_endpoints=LineEndpoints(start=Point2D(x=100, y=300), end=Point2D(x=400, y=300)),
            line=StrokeSpec(width=4, color="#0000CC"),
            arrow_ends=ArrowEnds(tail_end="triangle"),
            animation=AnimationSpec(
                sequence=20,
                step=12,
                timing="click",
                entrance_effect="draw",
                transition=TransitionSpec(duration=700, easing="ease-out"),
                motion_path=MotionPath(dx=120, dy=-60, duration=900, easing="ease-in-out"),
                exit_step=14,
                exit_effect="fly-down",
            ),
        )
    )
    # Element with BOTH motion_path and translating keyframes deduplicates to keyframes only.
    animated.append(
        ShapeElement(
            shape_id="201",
            shape_name="Keyframe Mover",
            layout=BoundingBox(x=100, y=360, width=120, height=40),
            text="Moves Twice",
            animation=AnimationSpec(
                sequence=21,
                step=12,
                timing="with",
                entrance_effect="fade",
                motion_path=MotionPath(dx=80, dy=40, duration=500),
                keyframes=[
                    KeyframeSpec(step=13, x=80, y=40, duration=500, easing="ease-in"),
                    KeyframeSpec(step=13.5, x=160, y=40, duration=400),
                ],
            ),
        )
    )
    # Explicit ExitEvent targeting Preset fade
    animated.append(
        ExitEvent(
            shape_id="101",
            shape_name="Preset fade",
            sequence=22,
            timing="click",
            delay=100,
            exit_effect="wipe-left",
        )
    )

    doc = _make_doc(slides=[SlideNode(slide_number=1, animation_sequence=animated)])
    pptx_bytes, prs, parts, diags = _write_and_open(doc)
    assert diags == []
    assert len(prs.slides) == 1

    s1 = etree.fromstring(parts["ppt/slides/slide1.xml"])
    motions = findall(s1, ".//p:animMotion")
    # 1 from Drawn Arrow motion_path + 2 from Keyframe Mover keyframes (not 3, deduplicated!)
    assert len(motions) == 3
    assert all(m.get("origin") == "layout" and m.get("ptsTypes") == "AA" for m in motions)

    rt = PptxDeckReader().read(ExtractRequest(source=pptx_bytes)).document
    # Single-keyframe shape never triggers MULTIPLE_MOTION_PATHS on re-extraction.
    by_name = {
        e.shape_name: e
        for e in rt.slides[0].animation_sequence
        if isinstance(e, ShapeElement)
    }
    for preset in presets:
        el = by_name[f"Preset {preset}"]
        assert el.animation is not None
        assert el.animation.entrance_effect == preset

    # Drawn rightward connector maps to wipe-right and preserves motion path delta.
    drawn = by_name["Drawn Arrow"]
    assert drawn.animation is not None
    assert drawn.animation.entrance_effect == "wipe-right"
    assert drawn.animation.motion_path is not None
    assert drawn.animation.motion_path.dx == 120
    assert drawn.animation.motion_path.dy == -60

    # Keyframe Mover received its keyframe delta cleanly without entrance duplication.
    kf_el = by_name["Keyframe Mover"]
    assert kf_el.animation is not None
    assert kf_el.animation.motion_path is not None
    assert kf_el.animation.motion_path.dx == 80
    assert kf_el.animation.motion_path.dy == 40

    exits = [e for e in rt.slides[0].animation_sequence if isinstance(e, ExitEvent)]
    exit_by_name = {e.shape_name: e for e in exits}
    assert "Drawn Arrow" in exit_by_name
    assert exit_by_name["Drawn Arrow"].exit_effect == "fly-down"
    assert "Preset fade" in exit_by_name
    assert exit_by_name["Preset fade"].exit_effect == "wipe-left"


def test_hidden_slides_interleaved_numbering_custom_shows_and_hyperlinks() -> None:
    """Visible slides emit before hidden slides with remapped custom shows and hyperlinks."""
    # Interleaved original slide numbers: visible=[1, 3], hidden=[2, 4]
    # Emitted order: slide1=orig1, slide2=orig3, slide3=orig2(hidden), slide4=orig4(hidden)
    s1 = SlideNode(
        slide_number=1,
        hidden=False,
        static_content=[
            ShapeElement(
                shape_name="CustomShow By Name",
                layout=BoundingBox(x=40, y=40, width=220, height=40),
                text="Open Drill",
                hyperlink=Hyperlink(
                    type="customshow",
                    drill_to="birthrights/satans-seed",
                    return_here=True,
                ),
            ),
            ShapeElement(
                shape_name="Jump To Hidden 4",
                layout=BoundingBox(x=40, y=100, width=220, height=40),
                text="Slide 4",
                hyperlink=Hyperlink(type="slide", slide_number=4),
            ),
            ShapeElement(
                shape_name="Action Next",
                layout=BoundingBox(x=40, y=160, width=220, height=40),
                text="Next",
                hyperlink=Hyperlink(
                    type="action", action="ppaction://hlinkshowjump?jump=nextslide"
                ),
            ),
        ],
    )
    s3 = SlideNode(
        slide_number=3,
        hidden=False,
        static_content=[
            ShapeElement(
                shape_name="Visible Slide 2 Text",
                layout=BoundingBox(x=40, y=40, width=220, height=40),
                text="Main Slide 2",
            )
        ],
    )
    h2 = SlideNode(
        slide_number=2,
        hidden=True,
        static_content=[
            ShapeElement(
                shape_name="Drill 1",
                layout=BoundingBox(x=40, y=40, width=220, height=40),
                text="Drill Page 1",
                # Jump back to orig slide 3 -> remapped to emitted slide 2
                hyperlink=Hyperlink(type="slide", slide_number=3),
            )
        ],
    )
    h4 = SlideNode(
        slide_number=4,
        hidden=True,
        static_content=[
            ShapeElement(
                shape_name="Drill 2",
                layout=BoundingBox(x=40, y=40, width=220, height=40),
                text="Drill Page 2",
            )
        ],
    )
    doc = _make_doc(
        slides=[s1, s3],
        linked_slides={"4": h4, "2": h2},
        custom_shows={
            "0": CustomShowDef(id=0, name="SatansSeed", slide_numbers=[2, 4]),
        },
    )

    pptx_bytes, prs, parts, diags = _write_and_open(doc)
    assert diags == []
    assert len(prs.slides) == 4

    # Verify hidden show="0" strictly on emitted slides 3 and 4.
    for idx, expected_hidden in ((1, False), (2, False), (3, True), (4, True)):
        root = etree.fromstring(parts[f"ppt/slides/slide{idx}.xml"])
        assert (root.get("show") == "0") is expected_hidden

    rt = PptxDeckReader().read(ExtractRequest(source=pptx_bytes)).document
    assert len(rt.slides) == 2
    assert len(rt.linked_slides) == 2
    assert rt.custom_shows["0"].name == "SatansSeed"
    assert rt.custom_shows["0"].slide_numbers == [3, 4]

    s1_links = {
        el.shape_name: el.hyperlink
        for el in rt.slides[0].static_content
        if isinstance(el, ShapeElement)
    }
    assert s1_links["CustomShow By Name"] is not None
    assert s1_links["CustomShow By Name"].type == "customshow"
    assert s1_links["CustomShow By Name"].id == 0
    assert s1_links["CustomShow By Name"].return_here is True
    assert s1_links["Jump To Hidden 4"] is not None
    assert s1_links["Jump To Hidden 4"].slide_number == 4
    assert s1_links["Action Next"] is not None
    assert s1_links["Action Next"].type == "action"

    # Hidden slide 3 (originally 2) jumped to orig slide 3 -> remapped to emitted slide 2.
    h2_el = rt.linked_slides["3"].static_content[0]
    assert isinstance(h2_el, ShapeElement)
    assert h2_el.hyperlink is not None and h2_el.hyperlink.slide_number == 2


def test_svg_dasharrays_heavy_block_arrows_and_cumulative_pen_states() -> None:
    """SVG dasharrays map to ECMA-376 presets, heavy arrows emit rightArrow, pens accumulate."""
    png_bytes = _make_png_bytes()
    assets = [_make_media_blob("photo_bg.png", png_bytes, "image/png")]

    slide1 = SlideNode(
        slide_number=1,
        static_content=[
            ShapeElement(
                shape_name="Dot Line 5_5",
                shape_type="line",
                line_endpoints=LineEndpoints(start=Point2D(x=40, y=40), end=Point2D(x=240, y=40)),
                line=StrokeSpec(width=3, color="#000000", dash="5,5"),
            ),
            ShapeElement(
                shape_name="Dash Line 8_4",
                shape_type="line",
                line_endpoints=LineEndpoints(start=Point2D(x=40, y=80), end=Point2D(x=240, y=80)),
                line=StrokeSpec(width=4, color="#FFFFFF", dash="8,4"),
            ),
            ShapeElement(
                shape_name="Long Dash Line",
                shape_type="line",
                line_endpoints=LineEndpoints(start=Point2D(x=40, y=120), end=Point2D(x=240, y=120)),
                line=StrokeSpec(width=2, color="#000000", dash="14,4"),
            ),
            ShapeElement(
                shape_name="DashDot Line",
                shape_type="line",
                line_endpoints=LineEndpoints(start=Point2D(x=40, y=160), end=Point2D(x=240, y=160)),
                line=StrokeSpec(width=2, color="#000000", dash="8,4,2,4"),
            ),
            ShapeElement(
                shape_name="Heavy Vertical Arrow",
                shape_type="arrow",
                preset_geometry="straightConnector1",
                line_endpoints=LineEndpoints(start=Point2D(x=360, y=430), end=Point2D(x=360, y=80)),
                line=StrokeSpec(width=20, color="#0000CC"),
                arrow_ends=ArrowEnds(tail_end="triangle", head_size=3),
            ),
            ShapeElement(
                shape_name="Heavy Diagonal Arrow",
                shape_type="arrow",
                preset_geometry="straightConnector1",
                line_endpoints=LineEndpoints(
                    start=Point2D(x=600, y=130),
                    end=Point2D(x=680, y=200),
                ),
                line=StrokeSpec(width=8, color="#000000"),
                arrow_ends=ArrowEnds(tail_end="triangle", head_size=3),
            ),
            ShapeElement(
                shape_name="Thin MBS Arrow",
                shape_type="arrow",
                preset_geometry="straightConnector1",
                line_endpoints=LineEndpoints(
                    start=Point2D(x=450, y=120),
                    end=Point2D(x=520, y=120),
                ),
                line=StrokeSpec(width=4, color="#0000CC"),
                arrow_ends=ArrowEnds(tail_end="triangle", head_size=3),
            ),
            ShapeElement(
                shape_name="Cumulative Scripture",
                shape_type="text_box",
                layout=BoundingBox(x=40, y=220, width=280, height=160),
                text="<sup>1</sup> The first word and the second word.",
                is_scripture=True,
                scripture=ScriptureMeta(
                    is_scripture=True,
                    scale="md",
                    pens=[
                        PenSpan(text="first word", step=1, highlight="#FFFF00", bold=True),
                        PenSpan(text="second word", step=2, highlight="#00AAFF", italic=True),
                    ],
                ),
            ),
        ],
    )
    # Photo-backed slide with stepped Pen uses noFill + hides base at step 1, and returns to base.
    slide2 = SlideNode(
        slide_number=2,
        background=SlideBackground(image="photo_bg.png"),
        static_content=[
            ShapeElement(
                shape_name="Photo Scripture",
                shape_type="text_box",
                layout=BoundingBox(x=40, y=40, width=300, height=100),
                text="<sup>1</sup> Light shines in darkness.",
                is_scripture=True,
                scripture=ScriptureMeta(
                    is_scripture=True,
                    scale="md",
                    pens=[PenSpan(text="Light", step=1, exit_step=2, highlight=True)],
                ),
            )
        ],
    )

    doc = _make_doc(slides=[slide1, slide2])
    pptx_bytes, prs, parts, diags = _write_and_open(doc, assets=assets)
    assert diags == []
    assert len(prs.slides) == 2

    s1 = etree.fromstring(parts["ppt/slides/slide1.xml"])
    # Dash presets are valid ECMA-376 tokens (never raw "5,5" or "8,4").
    for name, expected_dash in (
        ("Dot Line 5_5", "sysDot"),
        ("Dash Line 8_4", "dash"),
        ("Long Dash Line", "lgDash"),
        ("DashDot Line", "dashDot"),
    ):
        el = _find_shape_by_name(s1, name)
        prst_dash = find(el, ".//a:prstDash")
        assert prst_dash is not None and prst_dash.get("val") == expected_dash

    # Heavy arrows emit native rotated rightArrow with adj1/adj2 and solid fill.
    heavy_v = _find_shape_by_name(s1, "Heavy Vertical Arrow")
    assert find(heavy_v, './/a:prstGeom[@prst="rightArrow"]') is not None
    gds = {gd.get("name"): gd.get("fmla") for gd in findall(heavy_v, ".//a:avLst/a:gd")}
    assert "adj1" in gds and "adj2" in gds
    fill_clr = find(heavy_v, "p:spPr/a:solidFill/a:srgbClr")
    assert fill_clr is not None and fill_clr.get("val") == "0000CC"

    # Thin MBS arrow uses lg head on straightConnector1 with 12,700 EMU/canvas-px stroke width.
    thin_a = _find_shape_by_name(s1, "Thin MBS Arrow")
    tail = find(thin_a, ".//a:tailEnd")
    assert tail is not None and tail.get("w") == "lg" and tail.get("len") == "lg"
    ln = find(thin_a, "p:spPr/a:ln")
    assert ln is not None and ln.get("w") == str(4 * EMU_PER_CANVAS_PX)

    # Cumulative Scripture Overlay 2 carries BOTH step 1 and step 2 highlights.
    cum_ov2 = _find_shape_by_name(s1, "Cumulative Scripture Pen Overlay 2")
    cum_hls = {el.get("val") for el in findall(cum_ov2, ".//a:highlight/a:srgbClr")}
    assert cum_hls == {"FFFF00", "00AAFF"}

    # Photo-backed slide overlay omits opaque fill so the photo remains visible.
    s2 = etree.fromstring(parts["ppt/slides/slide2.xml"])
    photo_ov1 = _find_shape_by_name(s2, "Photo Scripture Pen Overlay 1")
    assert find(photo_ov1, "p:spPr/a:noFill") is not None

    # Round-trip verifies heavy arrows keep exact start->end endpoints and triangle tail.
    rt = PptxDeckReader().read(ExtractRequest(source=pptx_bytes)).document
    rt_s1 = {
        el.shape_name: el
        for el in rt.slides[0].static_content
        if isinstance(el, ShapeElement)
    }
    assert rt_s1["Heavy Vertical Arrow"].line_endpoints == LineEndpoints(
        start=Point2D(x=360, y=430), end=Point2D(x=360, y=80)
    )
    diag_ep = rt_s1["Heavy Diagonal Arrow"].line_endpoints
    assert diag_ep is not None
    assert abs(float(diag_ep.start.x) - 600) <= 1 and abs(float(diag_ep.start.y) - 130) <= 1
    assert abs(float(diag_ep.end.x) - 680) <= 1 and abs(float(diag_ep.end.y) - 200) <= 1
    assert rt_s1["Dot Line 5_5"].line is not None and rt_s1["Dot Line 5_5"].line.dash == "dot"
    assert rt_s1["Dash Line 8_4"].line is not None and rt_s1["Dash Line 8_4"].line.dash == "dash"


def test_ooxml_write_contains_zero_pptx_imports() -> None:
    """Guardrail verification: PptxDeckWriter imports cleanly without loading python-pptx."""
    import subprocess
    import sys

    code = (
        "import sys; "
        "from hsu_extractor.pptx.writer import PptxDeckWriter; "
        "from hsu_extractor.pptx.ooxml_write import build_pptx_package; "
        "assert 'pptx' not in sys.modules"
    )
    proc = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, check=False)
    assert proc.returncode == 0, proc.stderr
    assert A_NS and P_NS and R_NS  # ensure namespace constants remain accessible
    assert qn("p:sld").endswith("}sld")
    assert pytest is not None
