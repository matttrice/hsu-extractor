"""Unit tests for formats, MBS theme palette, JSON Schema, DeckService, FastAPI HTTP, and CLI."""

from __future__ import annotations

import ast
import asyncio
import builtins
import importlib
import io
import json
import sys
import types
import zipfile
from pathlib import Path
from typing import Any

import httpx
import pytest
from fastapi.testclient import TestClient
from pydantic import ValidationError
from typer.testing import CliRunner

from hsu_extractor.cli.app import (
    _normalize_cli_args,
    app,
    create_cli_app,
    discover_pptx_files,
    run_parity_check,
)
from hsu_extractor.domain import (
    SCHEMA_VERSION,
    AnimationSpec,
    ArcPath,
    ArrowEnds,
    AssetRef,
    BoundingBox,
    CellBorders,
    CircleMarker,
    ColorValue,
    CustomShowDef,
    DeckDocument,
    Diagnostic,
    Dimensions,
    ExitEvent,
    FontSpec,
    Hyperlink,
    KeyframeSpec,
    LineEndpoints,
    MediaBlob,
    MotionPath,
    PenSpan,
    PictureElement,
    Point2D,
    RectStroke,
    ScriptureMeta,
    ScriptureOverlayHint,
    ShapeElement,
    SlideBackground,
    SlideNode,
    SlideTransition,
    StrokeSpec,
    TableCell,
    TableData,
    TableElement,
    TextParagraph,
    TextRun,
    TransitionSpec,
)
from hsu_extractor.formats import (
    DECK_DOCUMENT_SCHEMA_ID,
    JSON_SCHEMA_DRAFT_2020_12,
    MBS_THEME_TOKENS,
    enrich_color_value,
    format_css_var,
    format_display_file_path,
    generate_deck_document_schema,
    hex_to_token,
    hex_to_tokens,
    load_theme_css,
    normalize_hex,
    normalize_token,
    parse_theme_css,
    serialize_mbs_json,
    token_role,
    token_to_hex,
    validate_deck_document,
    write_deck_document_schema,
    write_mbs_json,
)
from hsu_extractor.service.engine import DeckService
from hsu_extractor.service.http import SERVICE_EXTRA_HINT, create_app
from hsu_extractor.service.ports import (
    ExportRequest,
    ExportResult,
    ExtractRequest,
    ExtractResult,
)

MBS_THEME_CSS_CANDIDATES = [
    Path(__file__).resolve().parents[2].parent / "mbs" / "src" / "lib" / "styles" / "theme.css",
    Path("/Users/badger/repos/mbs/src/lib/styles/theme.css"),
]


def _make_sample_document(
    *,
    file_path: str | None = None,
    file_name: str = "14-Exodus.pptx",
    images_folder: str = "14-Exodus",
) -> DeckDocument:
    """Build a rich DeckDocument exercising baseline parity and additive MBS fields."""
    asset_ref = AssetRef(
        id="image1.png",
        filename="image1.png",
        media_path="media/image1.png",
        mime_type="image/png",
        byte_size=12,
        sha256="deadbeef",
        width=100,
        height=50,
    )

    animated_text = ShapeElement(
        shape_id="10",
        shape_name="Title Box",
        shape_type="text_box",
        z_index=2,
        layout=BoundingBox(x=100, y=50, width=400, height=60, rotation=0),
        text="<strong>Exodus</strong> Title",
        font=FontSpec(
            font_name="Arial Black",
            font_size=32,
            bold=True,
            color="#00AAFF",
            color_value=ColorValue(hex="#00aaff"),
            align="center",
            v_align="middle",
            wrap=True,
            word_wrap=False,
        ),
        paragraphs=[
            TextParagraph(
                align="center",
                runs=[
                    TextRun(text="Exodus", font_size=32, bold=True, color="#00AAFF"),
                    TextRun(text=" Title", font_size=18, color="#000000"),
                ],
            )
        ],
        fill="#FFFFFF",
        fill_color=ColorValue(hex="#ffffff"),
        line=StrokeSpec(width=2, color="#FD8017", dash="sysDash", linecap="round"),
        rect_stroke=RectStroke(
            width=1,
            color="#000000",
            top=StrokeSpec(width=2, color="#B01A1A"),
        ),
        corner_radius=6,
        hyperlink=Hyperlink(
            type="customshow",
            id=0,
            name="Exodus12",
            drill_to="exodus/exodus-12",
            return_here=True,
        ),
        animation=AnimationSpec(
            sequence=1,
            timing="click",
            delay=0,
            entrance_effect="fly-up",
            entrance_preset_id="2",
            entrance_preset_subtype="4",
            duration=500,
            easing="ease-out",
            motion_path=MotionPath(dx=10, dy=-25, duration=1000, easing="linear"),
            keyframes=[KeyframeSpec(step=2, x=10, y=-25, opacity=0.8)],
            transition=TransitionSpec(duration=500, easing="ease-out"),
        ),
    )

    connector_arrow = ShapeElement(
        shape_id="11",
        shape_name="Arrow 1",
        shape_type="connector",
        preset_geometry="straightConnector1",
        z_index=3,
        layout=BoundingBox(x=200, y=120, width=100, height=50, rotation=0),
        # Deliberately set font on textless shape to verify serializer omits font.
        font=FontSpec(font_size=14, color="#000000"),
        line=StrokeSpec(width=3, color="#0000CC"),
        arrow_ends=ArrowEnds(head_end="none", tail_end="stealth", head_size=3),
        line_endpoints=LineEndpoints(start=Point2D(x=200, y=120), end=Point2D(x=300, y=170)),
        start_marker=CircleMarker(radius=4, fill="#0000CC"),
        animation=AnimationSpec(sequence=2, timing="after", delay=500),
    )

    curved_arc = ShapeElement(
        shape_id="12",
        shape_name="Arc 1",
        shape_type="freeform",
        z_index=4,
        layout=BoundingBox(x=320, y=120, width=150, height=80, rotation=0),
        line=StrokeSpec(width=2, color="#B01A1A"),
        arc_path=ArcPath(
            start=Point2D(x=320, y=200),
            end=Point2D(x=470, y=160),
            curve=-45,
            shift=0.2,
            large_arc=True,
            rx=90,
            ry=60,
        ),
        animation=AnimationSpec(sequence=3, timing="with", delay=0),
    )

    exit_event = ExitEvent(
        shape_id="10",
        shape_name="Title Box",
        sequence=4,
        timing="after",
        delay=500,
        exit_effect="fade",
        exit_preset_id="10",
        exit_preset_subtype="0",
    )

    scripture_shape = ShapeElement(
        shape_id="20",
        shape_name="TextBox 2",
        shape_type="text_box",
        static=True,
        z_index=1,
        layout=BoundingBox(x=80, y=220, width=760, height=180, rotation=0),
        text="<strong>Exodus 12:13</strong> The blood shall be a sign.",
        font=FontSpec(wrap=True, color="#000000"),
        is_scripture=True,
        scripture=ScriptureMeta(
            is_scripture=True,
            title="Exodus 12:13",
            version="NASB",
            scale="md",
            overlay_hint=ScriptureOverlayHint(
                role="base",
                paired_shape_id="21",
                paired_shape_name="TextBox 3",
                added_tags=["u"],
            ),
            pens=[PenSpan(text="blood", step=2, highlight=True, underline=True)],
        ),
    )

    static_picture = PictureElement(
        shape_id="30",
        shape_name="Picture 1",
        image="image1.png",
        asset_ref=asset_ref,
        description="Banner",
        fit="cover",
        static=True,
        z_index=0,
        layout=BoundingBox(x=0, y=0, width=960, height=120, rotation=0),
        line=StrokeSpec(width=1, color="#000000"),
    )

    static_table = TableElement(
        shape_id="40",
        shape_name="Table 1",
        static=True,
        z_index=5,
        layout=BoundingBox(x=100, y=410, width=300, height=100, rotation=0),
        table=TableData(
            rows=1,
            cols=2,
            col_widths=[150, 150],
            row_heights=[100],
            cells=[
                [
                    TableCell(
                        text="Mon",
                        font=FontSpec(font_size=18, bold=True, color="#000000"),
                        fill="#E8E8E8",
                        borders=CellBorders(
                            left=StrokeSpec(width=1, color="#000000"),
                            right=StrokeSpec(width=1, color="#000000"),
                        ),
                        col_span=2,
                    ),
                    TableCell(
                        text=None,
                        font=FontSpec(font_size=18),
                        h_merge=True,
                    ),
                ]
            ],
        ),
    )

    main_slide = SlideNode(
        slide_number=1,
        title="Overview",
        background=SlideBackground(
            fill="#E8E8E8",
            image="image1.png",
            alt="Backdrop",
            fit="cover",
            transition=SlideTransition(effect="fade", raw_type="fade", duration_ms=500),
        ),
        transition=SlideTransition(effect="wipe-down", raw_type="wipe", duration_ms=400),
        animation_sequence=[animated_text, connector_arrow, curved_arc, exit_event],
        static_content=[scripture_shape, static_picture, static_table],
    )

    linked_slide_10 = SlideNode(
        slide_number=10,
        hidden=True,
        animation_sequence=[],
        static_content=[],
    )
    linked_slide_4 = SlideNode(
        slide_number=4,
        hidden=True,
        animation_sequence=[
            ShapeElement(
                shape_id="50",
                shape_name="Drill Box",
                shape_type="text_box",
                layout=BoundingBox(x=10, y=10, width=100, height=30, rotation=0),
                text="Back",
                hyperlink=Hyperlink(type="slide", slide_number=1),
                animation=AnimationSpec(sequence=1, timing="click"),
            )
        ],
        static_content=[],
    )

    return DeckDocument(
        deck_id="exodus",
        title="Exodus",
        file_path=file_path,
        file_name=file_name,
        images_folder=images_folder,
        total_slides=1,
        total_custom_shows=1,
        total_linked_slides=2,
        source_dimensions=Dimensions(width=1536, height=864),
        scale_factor=0.625,
        theme_colors={"TEXT_1 (13)": "#000000", "BACKGROUND_1 (14)": "#FFFFFF"},
        custom_shows={
            "0": CustomShowDef(id=0, name="Exodus12", slide_numbers=[4, 10]),
        },
        linked_slides={
            "10": linked_slide_10,
            "4": linked_slide_4,
        },
        slides=[main_slide],
        assets=[asset_ref],
        diagnostics=[
            Diagnostic(
                code="MOTION_FIXED",
                severity="info",
                slide_number=1,
                shape_name="Title Box",
                message="Sample diagnostic",
            )
        ],
    )


def _make_minimal_pptx_bytes(*, include_image: bool = True) -> bytes:
    """Create a minimal valid OOXML PPTX archive in memory for archive/image extraction tests."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "ppt/presentation.xml",
            (
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
                ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<p:sldSz cx="12192000" cy="6858000"/>'
                "<p:sldIdLst/>"
                "</p:presentation>"
            ),
        )
        if include_image:
            zf.writestr("ppt/media/image1.png", b"\x89PNG\r\n\x1a\nfake")
            zf.writestr("ppt/media/image2.jpg", b"\xff\xd8\xff\xe0fake")
    return buf.getvalue()


class MockDeckReader:
    """In-memory DeckReader double capturing requests and returning deterministic ExtractResult."""

    def __init__(
        self,
        *,
        document: DeckDocument | None = None,
        assets: list[MediaBlob] | None = None,
        error: Exception | None = None,
    ) -> None:
        self.document = document
        self.assets = assets
        self.error = error
        self.requests: list[ExtractRequest] = []

    def read(self, request: ExtractRequest) -> ExtractResult:
        self.requests.append(request)
        if self.error is not None:
            raise self.error

        if isinstance(request.source, (str, Path)):
            file_path: str | None = str(request.source)
            file_name = request.file_name or Path(request.source).name
        else:
            file_path = None
            file_name = request.file_name or "uploaded.pptx"

        stem = Path(file_name).stem
        doc = (
            self.document.model_copy(
                update={"file_path": file_path, "file_name": file_name, "images_folder": stem}
            )
            if self.document is not None
            else _make_sample_document(file_path=file_path, file_name=file_name, images_folder=stem)
        )
        assets = (
            self.assets
            if self.assets is not None
            else [
                MediaBlob(
                    ref=doc.assets[0],
                    data=b"\x89PNG\r\n\x1a\nfake",
                )
            ]
        )
        return ExtractResult(document=doc, assets=assets)


class MockDeckWriter:
    """In-memory DeckWriter double returning synthetic PPTX bytes."""

    def __init__(self) -> None:
        self.requests: list[ExportRequest] = []

    def write(self, request: ExportRequest) -> ExportResult:
        self.requests.append(request)
        return ExportResult(
            pptx_bytes=b"PK\x03\x04mock-pptx",
            file_name=request.document.file_name,
        )


class StubNotImplementedWriter:
    """DeckWriter double that raises NotImplementedError to test 501 handling."""

    def write(self, request: ExportRequest) -> ExportResult:
        raise NotImplementedError("PPTX export writer is disabled in this stub.")


# ---------------------------------------------------------------------------
# 1. Architecture Boundaries (Zero python-pptx imports & lazy reader import)
# ---------------------------------------------------------------------------


def test_zero_pptx_imports_in_formats_service_cli() -> None:
    """All formats/, service/, and cli/ modules must contain zero `import pptx` statements."""
    src_root = Path(__file__).resolve().parents[2] / "src" / "hsu_extractor"
    target_dirs = [src_root / "formats", src_root / "service", src_root / "cli"]
    checked = 0
    for directory in target_dirs:
        for py_file in sorted(directory.glob("*.py")):
            checked += 1
            tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
            for node in ast.walk(tree):
                if isinstance(node, ast.Import):
                    for alias in node.names:
                        assert alias.name != "pptx" and not alias.name.startswith("pptx."), (
                            f"Forbidden python-pptx import in {py_file}: {alias.name}"
                        )
                elif isinstance(node, ast.ImportFrom) and node.module:
                    assert node.module != "pptx" and not node.module.startswith("pptx."), (
                        f"Forbidden python-pptx import in {py_file}: {node.module}"
                    )
    assert checked >= 8


def test_pptx_reader_not_eagerly_imported() -> None:
    """Importing hsu_extractor, formats, service, and cli never eagerly imports pptx.reader."""
    import subprocess

    code = (
        "import sys, hsu_extractor, hsu_extractor.formats, "
        "hsu_extractor.service.engine, hsu_extractor.cli.app; "
        "assert 'hsu_extractor.pptx.reader' not in sys.modules; "
        "assert 'pptx' not in sys.modules"
    )
    proc = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, check=False)
    assert proc.returncode == 0, proc.stderr


# ---------------------------------------------------------------------------
# 2. MBS Theme Palette Registry Tests
# ---------------------------------------------------------------------------


def test_theme_tokens_bidirectional_roundtrip_all_roles() -> None:
    """Every MBS token maps to a canonical #RRGGBB hex and round-trips via its role."""
    assert len(MBS_THEME_TOKENS) == 35
    for token, hex_val in MBS_THEME_TOKENS.items():
        role = token_role(token)
        assert role is not None
        assert token_to_hex(token) == hex_val
        assert token_to_hex(format_css_var(token)) == hex_val
        assert token_to_hex(token.removeprefix("--")) == hex_val
        assert hex_to_token(hex_val, role=role) == token
        assert hex_to_token(hex_val.lower(), role=role) == token
        assert hex_to_token(hex_val.lstrip("#"), role=role) == token
        # Unscoped lookup always resolves to a valid token with the same hex.
        any_token = hex_to_token(hex_val)
        assert any_token is not None
        assert token_to_hex(any_token) == hex_val


def test_theme_role_disambiguation_and_aliases() -> None:
    """Role-scoped lookups distinguish bg/text/stroke hexes and support optional aliases."""
    assert normalize_hex("#f00") == "#FF0000"
    assert normalize_hex("00aaff") == "#00AAFF"
    assert normalize_hex("not-a-hex") is None
    assert normalize_token(" var(--BG-Level-2) ") == "--bg-level-2"
    assert token_to_hex("--nonexistent") is None
    assert token_to_hex("") is None
    assert token_role("--unknown") is None

    # Disjoint gray and green values between bg/stroke and text
    assert hex_to_token("#666666", role="text") == "--text-level-1"
    assert hex_to_token("#666666", role="bg") is None
    assert hex_to_token("#969696", role="bg") == "--bg-level-1"
    assert hex_to_token("#969696", role="stroke") == "--stroke-level-1"
    assert hex_to_token("#969696", role="text") is None
    assert hex_to_token("#048902", role="text") == "--text-earth"
    assert hex_to_token("#05D000", role="bg") == "--bg-earth"

    assert hex_to_tokens("#00AAFF") == [
        "--bg-level-2",
        "--text-level-2",
        "--stroke-level-2",
    ]
    assert hex_to_tokens("#00AAFF", role="stroke") == ["--stroke-level-2"]
    assert hex_to_tokens("invalid") == []

    # PowerPoint hex aliases are opt-in
    assert hex_to_token("#0000FF", role="text") is None
    assert hex_to_token("#0000FF", role="text", include_aliases=True) == "--text-level-3"
    assert hex_to_token("#33CCFF", role="bg", include_aliases=True) == "--bg-level-2"
    assert hex_to_token("#B3B3B3", role="stroke", include_aliases=True) == "--stroke-level-1"
    assert hex_to_token("#F4F4F4", include_aliases=True) == "--bg-ghost"


def test_enrich_color_value_bidirectional() -> None:
    """enrich_color_value fills missing mbs_token or hex without mutating original model."""
    raw = ColorValue(hex="#00aaff")
    enriched = enrich_color_value(raw, role="text")
    assert raw.mbs_token is None
    assert enriched.hex == "#00AAFF"
    assert enriched.mbs_token == "--text-level-2"

    # Accent highlight fallback for bg role
    yellow = enrich_color_value(ColorValue(hex="#ffff00"), role="bg")
    assert yellow.mbs_token == "--color-highlight"

    # Reverse direction: mbs_token -> canonical hex
    from_token = enrich_color_value(ColorValue(mbs_token="var(--bg-cmd-law)"))
    assert from_token.mbs_token == "--bg-cmd-law"
    assert from_token.hex == "#FD8017"


def test_parse_and_align_with_mbs_theme_css() -> None:
    """MBS_THEME_TOKENS stays 100% aligned with the sibling mbs theme.css stylesheet."""
    sample_css = ":root { --bg-level-2: #00aaff; --color-highlight: #ffff00; --size: 12px; }"
    assert parse_theme_css(sample_css) == {
        "--bg-level-2": "#00AAFF",
        "--color-highlight": "#FFFF00",
    }

    theme_css = next((p for p in MBS_THEME_CSS_CANDIDATES if p.is_file()), None)
    if theme_css is not None:
        parsed = load_theme_css(theme_css)
        assert parsed == MBS_THEME_TOKENS


# ---------------------------------------------------------------------------
# 3. MBS JSON Serializer Tests (Behavioral Parity + Additive MBS Fields)
# ---------------------------------------------------------------------------


def test_format_display_file_path() -> None:
    """Home-relative paths render with ~/... and stream-backed None stays None."""
    home_file = Path.home() / "repos" / "hsu-pptx" / "14-Exodus.pptx"
    assert format_display_file_path(home_file) == "~/repos/hsu-pptx/14-Exodus.pptx"
    assert format_display_file_path("~/already/relative.pptx") == "~/already/relative.pptx"
    assert format_display_file_path(None) is None
    assert format_display_file_path("") is None
    assert format_display_file_path("/tmp/outside-home.pptx") == "/tmp/outside-home.pptx"


def test_serialize_mbs_json_parity_and_extensions(tmp_path: Path) -> None:
    """Serializer preserves parity baseline keys/omissions and emits additive MBS fields."""
    home_pptx = str(Path.home() / "repos" / "hsu-pptx" / "14-Exodus.pptx")
    doc = _make_sample_document(file_path=home_pptx)

    # Full payload with additive MBS extensions
    data = serialize_mbs_json(doc, include_mbs_extensions=True)
    assert data["file_path"] == "~/repos/hsu-pptx/14-Exodus.pptx"
    assert data["file_name"] == "14-Exodus.pptx"
    assert data["images_folder"] == "14-Exodus"
    assert data["total_slides"] == 1
    assert data["total_custom_shows"] == 1
    assert data["total_linked_slides"] == 2
    assert data["source_dimensions"] == {"width": 1536, "height": 864}
    assert data["target_canvas"] == {"width": 960, "height": 540}
    assert data["scale_factor"] == 0.625
    assert data["theme_colors"]["TEXT_1 (13)"] == "#000000"
    assert list(data["linked_slides"].keys()) == ["4", "10"]

    # Empty static_content omitted on linked slides
    assert "static_content" not in data["linked_slides"]["4"]
    assert "static_content" not in data["linked_slides"]["10"]

    slide1 = data["slides"][0]
    assert slide1["title"] == "Overview"
    assert slide1["background"]["fill"] == "#E8E8E8"
    assert slide1["background"]["fill_token"] == "--bg-light"
    assert slide1["background"]["image"] == "image1.png"
    assert slide1["transition"]["effect"] == "wipe-down"

    anim = slide1["animation_sequence"]
    assert len(anim) == 4

    # Entry 0: animated text box with additive fields
    e0 = anim[0]
    assert e0["sequence"] == 1
    assert e0["shape_id"] == "10"
    assert e0["timing"] == "click"
    assert "delay" not in e0
    assert e0["font"]["font_name"] == "Arial Black"
    assert e0["font"]["color_token"] == "--text-level-2"
    assert e0["font"]["word_wrap"] is False
    assert e0["paragraphs"] == [
        {
            "align": "center",
            "runs": [
                {"text": "Exodus", "font_size": 32, "bold": True, "color": "#00AAFF"},
                {"text": " Title", "font_size": 18, "color": "#000000"},
            ],
        }
    ]
    assert e0["fill"] == "#FFFFFF"
    assert e0["fill_token"] == "--bg-ghost"
    assert e0["line"]["color_token"] == "--stroke-cmd-law"
    assert e0["entrance_effect"] == "fly-up"
    assert e0["entrance_duration"] == 500
    assert e0["motion_path"] == {"dx": 10, "dy": -25, "duration": 1000, "easing": "linear"}
    assert e0["keyframes"] == [{"step": 2, "x": 10, "y": -25, "opacity": 0.8}]
    assert e0["hyperlink"]["drill_to"] == "exodus/exodus-12"
    assert e0["hyperlink"]["return_here"] is True
    assert "path" not in e0

    # Entry 1: textless connector omits font and never emits dead unscaled `path`
    e1 = anim[1]
    assert e1["shape_id"] == "11"
    assert "font" not in e1
    assert "path" not in e1
    assert e1["delay"] == 500
    assert e1["line_endpoints"] == {"from": {"x": 200, "y": 120}, "to": {"x": 300, "y": 170}}
    assert e1["arrow_ends"] == {"tailEnd": "stealth", "head_size": 3}
    assert e1["start_marker"] == {"radius": 4, "fill": "#0000CC"}

    # Entry 2: curved arc
    e2 = anim[2]
    assert e2["arc_path"] == {
        "from": {"x": 320, "y": 200},
        "to": {"x": 470, "y": 160},
        "curve": -45,
        "shift": 0.2,
        "large_arc": True,
        "rx": 90,
        "ry": 60,
    }

    # Entry 3: exit event emits shape_id for unambiguous duplicate-name targeting
    e3 = anim[3]
    assert e3 == {
        "sequence": 4,
        "kind": "exit",
        "shape_id": "10",
        "shape_name": "Title Box",
        "timing": "after",
        "delay": 500,
        "exit_effect": "fade",
        "exit_preset_id": "10",
        "exit_preset_subtype": "0",
    }

    # Static content: scripture, picture, table
    static = slide1["static_content"]
    assert static[0]["is_scripture"] is True
    assert static[0]["scripture"]["title"] == "Exodus 12:13"
    assert static[0]["scripture"]["overlay_hint"]["role"] == "base"
    assert static[0]["scripture"]["pens"][0]["text"] == "blood"

    assert static[1]["shape_type"] == "picture"
    assert static[1]["image"] == "image1.png"
    assert static[1]["description"] == "Banner"

    table_entry = static[2]
    assert table_entry["shape_type"] == "table"
    cells = table_entry["table"]["cells"][0]
    assert cells[0]["text"] == "Mon"
    assert cells[0]["col_span"] == 2
    assert cells[0]["fill_token"] == "--bg-light"
    assert "font" not in cells[1]
    assert cells[1]["h_merge"] is True

    # Baseline-only mode strips additive MBS extensions cleanly
    baseline = serialize_mbs_json(doc, include_mbs_extensions=False)
    b_slide1 = baseline["slides"][0]
    assert "background" not in b_slide1
    assert "transition" not in b_slide1
    b_e0 = b_slide1["animation_sequence"][0]
    assert "shape_id" not in b_e0
    assert "paragraphs" not in b_e0
    assert "fill_token" not in b_e0
    assert "color_token" not in b_e0["font"]
    assert "word_wrap" not in b_e0["font"]
    assert "entrance_effect" not in b_e0
    assert "keyframes" not in b_e0
    assert "drill_to" not in b_e0["hyperlink"]
    assert b_e0["motion_path"] == {"dx": 10, "dy": -25, "duration": 1000}
    assert b_slide1["animation_sequence"][1]["arrow_ends"] == {"tailEnd": "stealth"}
    assert b_slide1["animation_sequence"][2]["arc_path"] == {
        "from": {"x": 320, "y": 200},
        "to": {"x": 470, "y": 160},
        "curve": -45,
    }
    assert "scripture" not in b_slide1["static_content"][0]

    # Stream-backed deck omits file_path
    stream_doc = _make_sample_document(file_path=None)
    stream_data = serialize_mbs_json(stream_doc)
    assert "file_path" not in stream_data

    # Disk write round-trip
    out_file = tmp_path / "nested" / "14-Exodus.json"
    written = write_mbs_json(doc, out_file)
    assert written == out_file
    assert json.loads(out_file.read_text(encoding="utf-8")) == data


def test_serialize_error_only_slide() -> None:
    """Slides with only an error emit concise {slide_number, error} objects."""
    doc = _make_sample_document()
    doc.slides = [SlideNode(slide_number=1, error="Corrupt XML")]
    payload = serialize_mbs_json(doc)
    assert payload["slides"] == [{"slide_number": 1, "error": "Corrupt XML"}]


def test_serialize_animated_picture_table_and_extended_fields() -> None:
    """Animated pictures, animated tables, theme_color fallbacks, and markers serialize cleanly."""
    anim_pic = PictureElement(
        shape_name="Anim Pic",
        image="photo.png",
        description="Hero",
        z_index=2,
        group_id="grp1",
        layout=BoundingBox(x=10, y=20, width=100, height=80, rotation=5, padding=4),
        line=StrokeSpec(width=2, theme_color="accent1", linejoin="round"),
        hyperlink=Hyperlink(
            type="url",
            url="https://example.com",
            click_to="exodus/romans-1",
            auto_drill=True,
        ),
        animation=AnimationSpec(
            sequence=1,
            timing="after",
            delay=500,
            exit_step=3,
            exit_effect="fade",
            motion_path=MotionPath(dx=5, dy=10, duration=400, path_edit_mode="fixed"),
        ),
    )
    anim_table = TableElement(
        shape_name="Anim Table",
        z_index=3,
        group_id="grp2",
        layout=BoundingBox(x=20, y=100, width=200, height=60, rotation=0),
        table=TableData(
            rows=1,
            cols=1,
            col_widths=[200],
            row_heights=[60],
            cells=[
                [
                    TableCell(
                        text="Cell",
                        font=FontSpec(
                            italic=True,
                            underline=True,
                            theme_color="dk1",
                            color_value=ColorValue(theme_color="dk1"),
                        ),
                        row_span=2,
                        v_merge=True,
                    )
                ]
            ],
        ),
        animation=AnimationSpec(sequence=2, timing="after", delay=1000),
    )
    poly_shape = ShapeElement(
        shape_name="Poly 1",
        shape_type="freeform",
        text="Label",
        font=FontSpec(color_value=ColorValue(theme_color="tx1")),
        # Borderless ghost line (no color, theme_color, or dash) must be suppressed.
        line=StrokeSpec(width=1, linejoin="miter"),
        end_marker=CircleMarker(radius=3),
        svg_path="M0 0 L10 10",
        polygon_points=[Point2D(x=0, y=0), Point2D(x=10, y=10)],
        scripture=ScriptureMeta(is_scripture=True),  # default-only metadata omitted
        hyperlink=Hyperlink(type="action", action="ppaction://hlinkshowjump", r_id="rId9"),
        animation=AnimationSpec(sequence=3, timing="click"),
    )
    bg_elem = ShapeElement(shape_name="Bg Rect", static=True, fill="#000000")
    doc = DeckDocument(
        file_name="ext.pptx",
        images_folder="ext",
        total_slides=1,
        source_dimensions=Dimensions(width=960, height=540),
        scale_factor=1.0,
        slides=[
            SlideNode(
                slide_number=1,
                background=SlideBackground(
                    fill_color=ColorValue(hex="#00AAFF"),
                    fit="contain",
                    elements=[bg_elem],
                ),
                animation_sequence=[anim_pic, anim_table, poly_shape],
                error="Partial warning",
            )
        ],
    )
    payload = serialize_mbs_json(doc, include_mbs_extensions=True)
    slide = payload["slides"][0]
    assert slide["error"] == "Partial warning"
    assert slide["background"]["fill"] == "#00AAFF"
    assert slide["background"]["fill_token"] == "--bg-level-2"
    assert slide["background"]["fit"] == "contain"
    assert len(slide["background"]["elements"]) == 1

    pic_out, tbl_out, poly_out = slide["animation_sequence"]
    assert pic_out["sequence"] == 1
    assert pic_out["delay"] == 500
    assert pic_out["layout"]["padding"] == 4
    assert pic_out["line"]["theme_color"] == "accent1"
    assert pic_out["line"]["linejoin"] == "round"
    assert pic_out["hyperlink"]["url"] == "https://example.com"
    assert pic_out["hyperlink"]["click_to"] == "exodus/romans-1"
    assert pic_out["hyperlink"]["auto_drill"] is True
    assert pic_out["motion_path"]["path_edit_mode"] == "fixed"
    assert pic_out["exit_step"] == 3

    assert tbl_out["sequence"] == 2
    assert tbl_out["delay"] == 1000
    cell0 = tbl_out["table"]["cells"][0][0]
    assert cell0["font"]["italic"] is True
    assert cell0["font"]["underline"] is True
    assert cell0["font"]["theme_color"] == "dk1"
    assert cell0["row_span"] == 2
    assert cell0["v_merge"] is True

    assert poly_out["end_marker"] == {"radius": 3}
    assert poly_out["svg_path"] == "M0 0 L10 10"
    assert poly_out["polygon_points"] == [{"x": 0, "y": 0}, {"x": 10, "y": 10}]
    assert poly_out["font"]["theme_color"] == "tx1"
    assert "scripture" not in poly_out


def test_cli_error_paths_and_serve_missing_extra(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """CLI commands exit 1 with clear diagnostics on bad paths, bad extensions, or missing extra."""
    runner = CliRunner()
    cli = create_cli_app(service_factory=lambda: DeckService(reader=MockDeckReader()))

    # Non-.pptx file to extract and extract-images
    txt_file = tmp_path / "notes.txt"
    txt_file.write_text("hi", encoding="utf-8")
    assert runner.invoke(cli, ["extract", str(txt_file)]).exit_code == 1
    assert runner.invoke(cli, ["extract-images", str(txt_file)]).exit_code == 1
    assert runner.invoke(cli, ["extract-images", str(tmp_path / "missing.pptx")]).exit_code == 1

    # Empty directory to extract and verify-parity
    empty_dir = tmp_path / "empty"
    empty_dir.mkdir()
    assert runner.invoke(cli, ["extract", str(empty_dir)]).exit_code == 1
    assert runner.invoke(cli, ["verify-parity", "--corpus-dir", str(empty_dir)]).exit_code == 1
    assert (
        runner.invoke(cli, ["verify-parity", "--corpus-dir", str(tmp_path / "nope")]).exit_code
        == 1
    )

    # verify-parity exit code 1 when oracle mismatch occurs
    corpus = tmp_path / "bad_corpus"
    corpus.mkdir()
    (corpus / "01.pptx").write_bytes(b"pptx")
    cli_fail = create_cli_app(
        service_factory=lambda: DeckService(reader=MockDeckReader()),
        oracle_extractor=lambda _p: {"total_slides": 999},
    )
    assert runner.invoke(cli_fail, ["verify-parity", "--corpus-dir", str(corpus)]).exit_code == 1

    # serve when uvicorn is missing
    real_import_module = importlib.import_module

    def _fail_uvicorn(name: str, *args: Any, **kwargs: Any) -> Any:
        if name == "uvicorn":
            raise ImportError("No module named 'uvicorn'")
        return real_import_module(name, *args, **kwargs)

    monkeypatch.setattr(importlib, "import_module", _fail_uvicorn)
    res_serve = runner.invoke(cli, ["serve"])
    assert res_serve.exit_code == 1
    normalized_output = " ".join(res_serve.output.split())
    assert "uv sync --extra service" in normalized_output
    assert "hsu-extractor[service]" in normalized_output


# ---------------------------------------------------------------------------
# 4. Standalone Draft 2020-12 JSON Schema & Validation Tests
# ---------------------------------------------------------------------------


def test_generate_write_and_validate_deck_document_schema(tmp_path: Path) -> None:
    """JSON Schema uses Draft 2020-12, has no binary types, and validates IR payloads."""
    schema = generate_deck_document_schema()
    assert schema["$schema"] == JSON_SCHEMA_DRAFT_2020_12
    assert schema["$id"] == DECK_DOCUMENT_SCHEMA_ID
    assert "$defs" in schema
    serialized_schema = json.dumps(schema)
    assert '"format": "binary"' not in serialized_schema
    assert '"contentEncoding": "base64"' not in serialized_schema
    assert "MediaBlob" not in serialized_schema

    schema_path = tmp_path / "schemas" / "deck-document.schema.json"
    written = write_deck_document_schema(schema_path)
    assert written == schema_path
    assert json.loads(schema_path.read_text(encoding="utf-8")) == schema

    doc = _make_sample_document()
    validated_dict = validate_deck_document(doc.model_dump(mode="json"))
    validated_str = validate_deck_document(doc.model_dump_json())
    assert validated_dict == doc
    assert validated_str == doc

    with pytest.raises(ValidationError):
        validate_deck_document({"file_name": "incomplete.pptx"})


# ---------------------------------------------------------------------------
# 5. DeckService Engine Tests
# ---------------------------------------------------------------------------


def test_deck_service_extract_sources_and_directory_output(tmp_path: Path) -> None:
    """DeckService supports Path, bytes, and BinaryIO sources and writes MBS/IR + media."""
    reader = MockDeckReader()
    service = DeckService(reader=reader)

    pptx_path = tmp_path / "sample.pptx"
    pptx_path.write_bytes(b"mock-bytes")

    # Path, bytes, and BytesIO sources
    res_path = service.extract(pptx_path)
    res_bytes = service.extract(b"mock-bytes", file_name="from_bytes.pptx")
    res_stream = service.extract(io.BytesIO(b"mock-bytes"), file_name="from_stream.pptx")
    with pptx_path.open("rb") as fh:
        res_fileobj = service.extract(fh)
    assert res_path.document.file_name == "sample.pptx"
    assert res_bytes.document.file_name == "from_bytes.pptx"
    assert res_stream.document.file_name == "from_stream.pptx"
    assert res_fileobj.document.file_name == "sample.pptx"
    assert len(reader.requests) == 4
    assert service.serialize_mbs(res_path.document)["file_name"] == "sample.pptx"

    # Write both MBS JSON and IR JSON + media
    out_dir = tmp_path / "out" / "sample"
    result, primary = service.extract_to_directory(
        pptx_path,
        out_dir,
        write_mbs=True,
        write_ir=True,
    )
    assert primary == out_dir / "sample.json"
    assert primary.is_file()
    assert (out_dir / "sample.ir.json").is_file()
    assert (out_dir / "image1.png").read_bytes() == b"\x89PNG\r\n\x1a\nfake"
    assert validate_deck_document((out_dir / "sample.ir.json").read_text(encoding="utf-8")) == (
        result.document
    )

    # IR-only mode
    ir_dir = tmp_path / "ir_only"
    _, ir_primary = service.extract_to_directory(
        pptx_path,
        ir_dir,
        write_mbs=False,
        write_ir=True,
    )
    assert ir_primary == ir_dir / "sample.ir.json"
    assert not (ir_dir / "sample.json").exists()

    with pytest.raises(ValueError, match="write_mbs or write_ir"):
        service.extract_to_directory(pptx_path, tmp_path / "none", write_mbs=False, write_ir=False)


def test_deck_service_extract_images_archive_and_mock(tmp_path: Path) -> None:
    """extract_images extracts media via pure PptxArchive by default or injected DeckReader."""
    # Default pure archive mode (no reader required)
    service = DeckService()
    pptx_with_media = _make_minimal_pptx_bytes(include_image=True)
    img_dir = tmp_path / "imgs"
    written = service.extract_images(pptx_with_media, img_dir)
    assert [p.name for p in written] == ["image1.png", "image2.jpg"]
    assert (img_dir / "image1.png").read_bytes() == b"\x89PNG\r\n\x1a\nfake"

    # Archive with no embedded images returns empty list without creating dir
    empty_dir = tmp_path / "no_imgs"
    assert service.extract_images(_make_minimal_pptx_bytes(include_image=False), empty_dir) == []
    assert not empty_dir.exists()

    # Injected reader mode
    mock_service = DeckService(reader=MockDeckReader())
    mock_out = tmp_path / "mock_imgs"
    mock_written = mock_service.extract_images(b"any", mock_out)
    assert [p.name for p in mock_written] == ["image1.png"]


def test_deck_service_export_and_lazy_reader_boundary(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Stub writer raises NotImplementedError; custom writer works; lazy reader is deferred."""
    doc = _make_sample_document()
    default_service = DeckService()
    assert default_service.get_schema()["$schema"] == JSON_SCHEMA_DRAFT_2020_12

    stub_service = DeckService(writer=StubNotImplementedWriter())
    with pytest.raises(NotImplementedError):
        stub_service.export(ExportRequest(document=doc))

    with pytest.raises(zipfile.BadZipFile):
        default_service.extract(b"abc")

    real_import = importlib.import_module

    def _missing_reader(name: str, *args: Any, **kwargs: Any) -> Any:
        if name == "hsu_extractor.pptx.reader":
            raise ModuleNotFoundError("No module named 'hsu_extractor.pptx.reader'")
        return real_import(name, *args, **kwargs)

    monkeypatch.setattr(importlib, "import_module", _missing_reader)
    with pytest.raises(RuntimeError, match="PptxDeckReader"):
        DeckService().extract(b"abc")

    writer = MockDeckWriter()
    export_service = DeckService(writer=writer)
    exported = export_service.export(ExportRequest(document=doc))
    assert exported.pptx_bytes == b"PK\x03\x04mock-pptx"
    assert len(writer.requests) == 1


# ---------------------------------------------------------------------------
# 6. FastAPI HTTP Service Tests (TestClient + httpx.AsyncClient)
# ---------------------------------------------------------------------------


def test_http_endpoints_with_testclient() -> None:
    """FastAPI app serves healthz, schema, extract (mbs_json & ir), and export (501 & 422)."""
    reader = MockDeckReader()
    fastapi_app = create_app(
        service=DeckService(reader=reader, writer=StubNotImplementedWriter())
    )
    client = TestClient(fastapi_app)

    # GET /healthz
    health = client.get("/healthz")
    assert health.status_code == 200
    assert health.json() == {"status": "ok", "schema_version": SCHEMA_VERSION}

    # GET /v1/schema/deck-document
    schema_resp = client.get("/v1/schema/deck-document")
    assert schema_resp.status_code == 200
    schema_body = schema_resp.json()
    assert schema_body["$schema"] == JSON_SCHEMA_DRAFT_2020_12
    assert schema_body["$id"] == DECK_DOCUMENT_SCHEMA_ID

    # POST /v1/extract (default mbs_json)
    extract_resp = client.post(
        "/v1/extract",
        files={"file": ("14-Exodus.pptx", b"PK\x03\x04payload", "application/octet-stream")},
    )
    assert extract_resp.status_code == 200
    body = extract_resp.json()
    assert body["format"] == "mbs_json"
    assert body["schema_version"] == SCHEMA_VERSION
    assert body["document"]["file_name"] == "14-Exodus.pptx"
    assert body["document"]["slides"][0]["background"]["fill_token"] == "--bg-light"
    assert len(body["assets"]) == 1
    assert body["assets"][0]["filename"] == "image1.png"
    assert "data" not in body["assets"][0]
    assert len(body["diagnostics"]) == 1

    # POST /v1/extract?format=ir
    ir_resp = client.post(
        "/v1/extract?format=ir",
        files={"file": ("14-Exodus.pptx", b"PK\x03\x04payload", "application/octet-stream")},
    )
    assert ir_resp.status_code == 200
    ir_body = ir_resp.json()
    assert ir_body["format"] == "ir"
    assert validate_deck_document(ir_body["document"]).file_name == "14-Exodus.pptx"

    # POST /v1/extract validation errors
    bad_ext = client.post(
        "/v1/extract",
        files={"file": ("notes.txt", b"hello", "text/plain")},
    )
    assert bad_ext.status_code == 400

    empty_upload = client.post(
        "/v1/extract",
        files={"file": ("empty.pptx", b"", "application/octet-stream")},
    )
    assert empty_upload.status_code == 400

    # POST /v1/export -> 501 Not Implemented on valid IR
    valid_doc_json = _make_sample_document().model_dump(mode="json")
    export_501 = client.post("/v1/export", json=valid_doc_json)
    assert export_501.status_code == 501
    detail = export_501.json()["detail"]
    assert detail["code"] == "export_not_implemented"
    assert detail["phase"] == 2
    assert detail["schema_version"] == SCHEMA_VERSION

    # POST /v1/export -> 422 Unprocessable Entity on invalid IR
    export_422 = client.post("/v1/export", json={"file_name": "missing-fields.pptx"})
    assert export_422.status_code == 422


def test_http_async_client_and_custom_writer() -> None:
    """Async httpx client works against ASGI app and supports active DeckWriter export."""

    async def _run() -> None:
        service = DeckService(reader=MockDeckReader(), writer=MockDeckWriter())
        fastapi_app = create_app(service=service)
        transport = httpx.ASGITransport(app=fastapi_app)
        async with httpx.AsyncClient(transport=transport, base_url="http://test") as client:
            health = await client.get("/healthz")
            assert health.status_code == 200

            doc_json = _make_sample_document().model_dump(mode="json")
            exported = await client.post("/v1/export", json=doc_json)
            assert exported.status_code == 200
            assert exported.content == b"PK\x03\x04mock-pptx"
            assert "14-Exodus.pptx" in exported.headers["content-disposition"]

    asyncio.run(_run())


def test_http_corrupt_archive_returns_400() -> None:
    """BadZipFile or ValueError from DeckReader translates to HTTP 400."""
    bad_reader = MockDeckReader(error=zipfile.BadZipFile("not a zip"))
    client = TestClient(create_app(service=DeckService(reader=bad_reader)))
    resp = client.post(
        "/v1/extract",
        files={"file": ("corrupt.pptx", b"bad-data", "application/octet-stream")},
    )
    assert resp.status_code == 400
    assert "Invalid PPTX archive" in resp.json()["detail"]


def test_http_create_app_graceful_import_error(monkeypatch: pytest.MonkeyPatch) -> None:
    """create_app raises an actionable ImportError when optional fastapi extra is unavailable."""
    real_import = builtins.__import__

    def _blocked_import(name: str, *args: Any, **kwargs: Any) -> Any:
        if name == "fastapi" or name.startswith("fastapi."):
            raise ImportError("No module named 'fastapi'")
        return real_import(name, *args, **kwargs)

    monkeypatch.setattr(builtins, "__import__", _blocked_import)
    with pytest.raises(ImportError, match="uv sync --extra service"):
        create_app()
    assert "uv sync --extra service" in SERVICE_EXTRA_HINT


# ---------------------------------------------------------------------------
# 7. Typer + Rich CLI Tests
# ---------------------------------------------------------------------------


def test_cli_no_args_help_and_arg_normalization(tmp_path: Path) -> None:
    """Invoking hsu with no args exits 0 with help; bare .pptx paths normalize to extract."""
    runner = CliRunner()
    result = runner.invoke(app, [])
    assert result.exit_code == 0
    assert "extract" in result.output
    assert "schema" in result.output
    assert "serve" in result.output

    assert _normalize_cli_args([]) == []
    assert _normalize_cli_args(["extract", "deck.pptx"]) == ["extract", "deck.pptx"]
    assert _normalize_cli_args(["--help"]) == ["--help"]
    assert _normalize_cli_args(["14-Exodus.pptx"]) == ["extract", "14-Exodus.pptx"]
    deck_dir = tmp_path / "decks"
    deck_dir.mkdir()
    assert _normalize_cli_args([str(deck_dir)]) == ["extract", str(deck_dir)]


def test_cli_schema_command(tmp_path: Path) -> None:
    """hsu schema prints valid Draft 2020-12 JSON to stdout and writes --output cleanly."""
    runner = CliRunner()
    stdout_res = runner.invoke(app, ["schema"])
    assert stdout_res.exit_code == 0
    parsed = json.loads(stdout_res.stdout)
    assert parsed["$schema"] == JSON_SCHEMA_DRAFT_2020_12

    out_path = tmp_path / "deck.schema.json"
    file_res = runner.invoke(app, ["schema", "--output", str(out_path)])
    assert file_res.exit_code == 0
    assert json.loads(out_path.read_text(encoding="utf-8")) == parsed


def test_cli_extract_single_dir_all_and_interactive(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """hsu extract handles single files, directories, --all, interactive picker, and ~$ filter."""
    corpus = tmp_path / "hsu-pptx"
    corpus.mkdir()
    deck1 = corpus / "01-Intro.pptx"
    deck2 = corpus / "02-Physical.pptx"
    lock_file = corpus / "~$01-Intro.pptx"
    deck1.write_bytes(b"pptx-1")
    deck2.write_bytes(b"pptx-2")
    lock_file.write_bytes(b"lock")

    assert [p.name for p in discover_pptx_files(corpus)] == ["01-Intro.pptx", "02-Physical.pptx"]

    reader = MockDeckReader()
    cli = create_cli_app(service_factory=lambda: DeckService(reader=reader))
    runner = CliRunner()

    # Single file with --format both
    out_single = tmp_path / "out_single"
    res_single = runner.invoke(
        cli,
        ["extract", str(deck1), "--output-dir", str(out_single), "--format", "both"],
    )
    assert res_single.exit_code == 0
    assert (out_single / "01-Intro" / "01-Intro.json").is_file()
    assert (out_single / "01-Intro" / "01-Intro.ir.json").is_file()
    assert (out_single / "01-Intro" / "image1.png").is_file()

    # Directory extraction filters out ~$ lock file
    out_dir = tmp_path / "out_dir"
    res_dir = runner.invoke(cli, ["extract", str(corpus), "--output-dir", str(out_dir)])
    assert res_dir.exit_code == 0
    assert (out_dir / "01-Intro" / "01-Intro.json").is_file()
    assert (out_dir / "02-Physical" / "02-Physical.json").is_file()
    assert not (out_dir / "~$01-Intro").exists()

    # --all using HSU_PPTX_DIR
    monkeypatch.setenv("HSU_PPTX_DIR", str(corpus))
    out_all = tmp_path / "out_all"
    res_all = runner.invoke(
        cli,
        ["extract", "--all", "--output-dir", str(out_all), "--format", "ir"],
    )
    assert res_all.exit_code == 0
    assert (out_all / "01-Intro" / "01-Intro.ir.json").is_file()
    assert (out_all / "02-Physical" / "02-Physical.ir.json").is_file()

    # Interactive picker selecting deck 2 (after an invalid choice)
    out_pick = tmp_path / "out_pick"
    res_pick = runner.invoke(
        cli,
        ["extract", "--output-dir", str(out_pick)],
        input="99\n2\n",
    )
    assert res_pick.exit_code == 0
    assert (out_pick / "02-Physical" / "02-Physical.json").is_file()
    assert not (out_pick / "01-Intro").exists()

    # Interactive picker exiting with 0
    res_exit = runner.invoke(
        cli,
        ["extract", "--output-dir", str(tmp_path / "unused")],
        input="0\n",
    )
    assert res_exit.exit_code == 0

    # Missing file returns exit 1
    res_missing = runner.invoke(cli, ["extract", str(tmp_path / "missing.pptx")])
    assert res_missing.exit_code == 1


def test_cli_extract_images_command(tmp_path: Path) -> None:
    """hsu extract-images extracts media directly from a .pptx archive."""
    pptx_file = tmp_path / "media_deck.pptx"
    pptx_file.write_bytes(_make_minimal_pptx_bytes(include_image=True))
    out_imgs = tmp_path / "extracted_imgs"

    runner = CliRunner()
    res = runner.invoke(
        app,
        ["extract-images", str(pptx_file), "--output-dir", str(out_imgs)],
    )
    assert res.exit_code == 0
    assert (out_imgs / "image1.png").is_file()
    assert (out_imgs / "image2.jpg").is_file()

    # Empty media deck exits 0 with warning
    empty_pptx = tmp_path / "empty_deck.pptx"
    empty_pptx.write_bytes(_make_minimal_pptx_bytes(include_image=False))
    res_empty = runner.invoke(
        app,
        ["extract-images", str(empty_pptx), "--output-dir", str(tmp_path / "none")],
    )
    assert res_empty.exit_code == 0
    assert "No embedded media" in res_empty.output


def test_cli_verify_parity_command(tmp_path: Path) -> None:
    """hsu verify-parity verifies corpus decks, writes JSON reports, and surfaces mismatches."""
    corpus = tmp_path / "corpus"
    corpus.mkdir()
    (corpus / "01-Deck.pptx").write_bytes(b"pptx-1")
    (corpus / "~$01-Deck.pptx").write_bytes(b"lock")

    reader = MockDeckReader()
    matching_oracle = lambda _p: {  # noqa: E731
        "total_slides": 1,
        "total_linked_slides": 2,
        "total_custom_shows": 1,
        "linked_slides": {"4": {}, "10": {}},
    }
    cli_ok = create_cli_app(
        service_factory=lambda: DeckService(reader=reader),
        oracle_extractor=matching_oracle,
    )
    report_path = tmp_path / "parity-report.json"
    runner = CliRunner()
    res_ok = runner.invoke(
        cli_ok,
        ["verify-parity", "--corpus-dir", str(corpus), "--report", str(report_path)],
    )
    assert res_ok.exit_code == 0
    report = json.loads(report_path.read_text(encoding="utf-8"))
    assert report["decks_checked"] == 1
    assert report["passed"] == 1
    assert report["failed"] == 0

    # Mismatching oracle fails cleanly with exit 1
    mismatch_summary = run_parity_check(
        corpus,
        service=DeckService(reader=reader),
        oracle_extractor=lambda _p: {
            "total_slides": 99,
            "total_linked_slides": 2,
            "total_custom_shows": 1,
            "linked_slides": {"4": {}},
        },
    )
    assert mismatch_summary["failed"] == 1
    assert len(mismatch_summary["results"][0]["issues"]) == 2


def test_cli_serve_invokes_uvicorn(monkeypatch: pytest.MonkeyPatch) -> None:
    """hsu serve constructs the FastAPI app and hands it to uvicorn.run."""
    captured: dict[str, Any] = {}
    fake_uvicorn = types.SimpleNamespace(
        run=lambda fastapi_app, host, port: captured.update(
            {"app": fastapi_app, "host": host, "port": port}
        )
    )
    monkeypatch.setitem(sys.modules, "uvicorn", fake_uvicorn)

    cli = create_cli_app(service_factory=lambda: DeckService(reader=MockDeckReader()))
    runner = CliRunner()
    res = runner.invoke(cli, ["serve", "--host", "0.0.0.0", "--port", "9001"])
    assert res.exit_code == 0
    assert captured["host"] == "0.0.0.0"
    assert captured["port"] == 9001
    assert captured["app"].title == "hsu-extractor"


def test_http_and_cli_preview_smoke(tmp_path: Path) -> None:
    """POST /v1/preview and hsu preview render HTML and validate bad inputs."""
    reader = MockDeckReader()
    client = TestClient(create_app(service=DeckService(reader=reader)))

    ok_resp = client.post(
        "/v1/preview?slide=1&step=0",
        files={"file": ("14-Exodus.pptx", b"PK\x03\x04payload", "application/octet-stream")},
    )
    assert ok_resp.status_code == 200
    assert "<!doctype html>" in ok_resp.text.lower()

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

    bad_client = TestClient(
        create_app(service=DeckService(reader=MockDeckReader(error=ValueError("bad slide"))))
    )
    assert (
        bad_client.post(
            "/v1/preview",
            files={"file": ("bad.pptx", b"PK", "application/octet-stream")},
        ).status_code
        == 400
    )

    src_pptx = tmp_path / "14-Exodus.pptx"
    src_pptx.write_bytes(b"PK\x03\x04payload")
    out_html = tmp_path / "preview.html"
    cli = create_cli_app(service_factory=lambda: DeckService(reader=MockDeckReader()))
    runner = CliRunner()

    res_ok = runner.invoke(
        cli,
        ["preview", str(src_pptx), "--slide", "1", "--step", "0", "--output", str(out_html)],
    )
    assert res_ok.exit_code == 0, res_ok.output
    assert out_html.is_file()
    assert runner.invoke(cli, ["preview", str(src_pptx), "--slide", "0"]).exit_code == 1
    assert runner.invoke(cli, ["preview", str(src_pptx), "--step", "-1"]).exit_code == 1
    assert runner.invoke(cli, ["preview", str(tmp_path / "missing.pptx")]).exit_code == 1
    bad_txt = tmp_path / "notes.txt"
    bad_txt.write_text("hi", encoding="utf-8")
    assert runner.invoke(cli, ["preview", str(bad_txt)]).exit_code == 1
