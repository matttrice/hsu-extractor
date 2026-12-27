"""Unit tests for the PPTX export service, HTTP endpoints, CLI commands, and SDK."""

from __future__ import annotations

import asyncio
import hashlib
import io
import json
import subprocess
import sys
import zipfile
from pathlib import Path
from typing import Any

import httpx
import pytest
from fastapi.testclient import TestClient
from PIL import Image
from pydantic import ValidationError
from typer.testing import CliRunner

import hsu_extractor
from hsu_extractor import (
    DEFAULT_EXPORT_SLIDE_HEIGHT_EMU,
    DEFAULT_EXPORT_SLIDE_WIDTH_EMU,
    DeckService,
    ExportOptions,
    ExportRequest,
    ExportResult,
    export_pptx,
    load_media_blobs_from_dir,
)
from hsu_extractor.cli.app import (
    _default_export_output_path,
    _format_validation_error,
    _normalize_cli_args,
    create_cli_app,
)
from hsu_extractor.domain import (
    SCHEMA_VERSION,
    AssetRef,
    BoundingBox,
    CustomShowDef,
    DeckDocument,
    Diagnostic,
    Dimensions,
    MediaBlob,
    PictureElement,
    ShapeElement,
    SlideBackground,
    SlideNode,
)
from hsu_extractor.service.engine import discover_assets_dir
from hsu_extractor.service.http import (
    PPTX_MEDIA_TYPE,
    _safe_content_disposition_filename,
    create_app,
)
from hsu_extractor.service.ports import ExtractRequest, ExtractResult


def _make_png_bytes(
    width: int = 16,
    height: int = 12,
    color: tuple[int, int, int] = (0, 170, 255),
) -> bytes:
    """Generate a valid in-memory PNG image of the requested dimensions."""
    buf = io.BytesIO()
    Image.new("RGB", (width, height), color).save(buf, format="PNG")
    return buf.getvalue()


def _make_export_document(
    *,
    file_name: str = "11-Birthrights.pptx",
    images_folder: str = "11-Birthrights",
    include_declared_asset: bool = True,
    extra_picture_name: str | None = None,
    background_image: str | None = None,
    bg_element_image: str | None = None,
    linked_picture_name: str | None = None,
) -> DeckDocument:
    """Create a realistic DeckDocument fixture covering visible slides, drills, and images."""
    assets: list[AssetRef] = []
    static_elements: list[Any] = [
        ShapeElement(
            shape_id="2",
            shape_name="Title",
            shape_type="text_box",
            static=True,
            layout=BoundingBox(x=40, y=20, width=880, height=60, rotation=0),
            text="Birthrights",
        )
    ]

    if include_declared_asset:
        hero_ref = AssetRef(
            id="image1.png",
            filename="image1.png",
            media_path="media/image1.png",
            mime_type="image/png",
        )
        assets.append(hero_ref)
        static_elements.append(
            PictureElement(
                shape_id="3",
                shape_name="Hero Picture",
                image="image1.png",
                asset_ref=hero_ref,
                static=True,
                layout=BoundingBox(x=100, y=100, width=200, height=150, rotation=0),
            )
        )

    if extra_picture_name is not None:
        static_elements.append(
            PictureElement(
                shape_id="4",
                shape_name="Extra Picture",
                image=extra_picture_name,
                static=True,
                layout=BoundingBox(x=320, y=100, width=180, height=120, rotation=0),
            )
        )

    bg_elements: list[Any] = []
    if bg_element_image is not None:
        bg_elements.append(
            PictureElement(
                shape_id="5",
                shape_name="Bg Watermark",
                image=bg_element_image,
                static=True,
                layout=BoundingBox(x=0, y=0, width=960, height=540, rotation=0),
            )
        )

    background = (
        SlideBackground(
            fill="#F4F4F4",
            image=background_image,
            elements=bg_elements,
        )
        if background_image is not None or bg_elements
        else None
    )

    linked_static: list[Any] = []
    if linked_picture_name is not None:
        linked_static.append(
            PictureElement(
                shape_id="15",
                shape_name="Linked Picture",
                image=linked_picture_name,
                static=True,
                layout=BoundingBox(x=50, y=50, width=120, height=90, rotation=0),
            )
        )

    return DeckDocument(
        deck_id="birthrights",
        title="Birthrights",
        file_name=file_name,
        images_folder=images_folder,
        total_slides=1,
        total_custom_shows=1,
        total_linked_slides=1,
        source_dimensions=Dimensions(width=960, height=540),
        scale_factor=1.0,
        custom_shows={
            "0": CustomShowDef(id=0, name="satans-seed", slide_numbers=[2]),
        },
        linked_slides={
            "2": SlideNode(
                slide_number=2,
                hidden=True,
                static_content=linked_static,
            )
        },
        slides=[
            SlideNode(
                slide_number=1,
                title="Main Slide",
                background=background,
                static_content=static_elements,
            )
        ],
        assets=assets,
    )


class RecordingWriter:
    """Mock DeckWriter capturing ExportRequest objects and returning deterministic PPTX bytes."""

    def __init__(
        self,
        *,
        pptx_bytes: bytes = b"PK\x03\x04exported-pptx-payload",
        diagnostics: list[Diagnostic] | None = None,
        file_name_override: str | None = None,
        error: Exception | None = None,
    ) -> None:
        self.pptx_bytes = pptx_bytes
        self.diagnostics = diagnostics or []
        self.file_name_override = file_name_override
        self.error = error
        self.requests: list[ExportRequest] = []

    def write(self, request: ExportRequest) -> ExportResult:
        self.requests.append(request)
        if self.error is not None:
            raise self.error
        return ExportResult(
            pptx_bytes=self.pptx_bytes,
            file_name=self.file_name_override or request.document.file_name,
            diagnostics=list(self.diagnostics),
        )


class StubNotImplementedWriter:
    """Mock DeckWriter that explicitly raises NotImplementedError."""

    def write(self, request: ExportRequest) -> ExportResult:
        raise NotImplementedError("Writer unavailable in stub configuration.")


class RecordingReader:
    """Mock DeckReader returning a deterministic ExtractResult."""

    def __init__(
        self,
        *,
        document: DeckDocument | None = None,
        assets: list[MediaBlob] | None = None,
        error: Exception | None = None,
        fail_on_call: int | None = None,
    ) -> None:
        self.document = document
        self.assets = assets
        self.error = error
        self.fail_on_call = fail_on_call
        self.requests: list[ExtractRequest] = []

    def read(self, request: ExtractRequest) -> ExtractResult:
        self.requests.append(request)
        if self.error is not None and (
            self.fail_on_call is None or len(self.requests) == self.fail_on_call
        ):
            raise self.error
        file_name = request.file_name or (
            Path(request.source).name if isinstance(request.source, (str, Path)) else "deck.pptx"
        )
        doc = (
            self.document.model_copy(update={"file_name": file_name})
            if self.document is not None
            else _make_export_document(file_name=file_name)
        )
        png = _make_png_bytes(8, 8)
        blobs = (
            self.assets
            if self.assets is not None
            else [
                MediaBlob(
                    ref=AssetRef(
                        id="image1.png",
                        filename="image1.png",
                        media_path="media/image1.png",
                        mime_type="image/png",
                        byte_size=len(png),
                        sha256=hashlib.sha256(png).hexdigest(),
                        width=8,
                        height=8,
                    ),
                    data=png,
                )
            ]
        )
        return ExtractResult(document=doc, assets=blobs)


# ---------------------------------------------------------------------------
# 1. ExportOptions & Media Asset Loading
# ---------------------------------------------------------------------------


def test_export_options_defaults_and_validation() -> None:
    """ExportOptions defaults to standard 16:9 widescreen (13.333... in x 7.5 in)."""
    assert DEFAULT_EXPORT_SLIDE_WIDTH_EMU == 12_192_000
    assert DEFAULT_EXPORT_SLIDE_HEIGHT_EMU == 6_858_000

    opts = ExportOptions()
    assert opts.slide_width_emu == 12_192_000
    assert opts.slide_height_emu == 6_858_000
    assert opts.embed_media is True
    assert opts.preserve_theme is True
    assert opts.embed_notes is False

    custom = ExportOptions(
        slide_width_emu=9_144_000,
        slide_height_emu=6_858_000,
        embed_media=False,
        preserve_theme=False,
        embed_notes=True,
    )
    assert custom.slide_width_emu == 9_144_000
    assert custom.embed_media is False
    assert custom.embed_notes is True

    with pytest.raises(ValidationError):
        ExportOptions(slide_width_emu=0)
    with pytest.raises(ValidationError):
        ExportOptions(slide_height_emu=-100)


def test_load_media_blobs_from_dir_direct_media_path_and_slide_refs(tmp_path: Path) -> None:
    """load_media_blobs_from_dir resolves document.assets, pictures, backgrounds, and media_path."""
    png_hero = _make_png_bytes(20, 10, (255, 0, 0))
    png_extra = _make_png_bytes(12, 14, (0, 255, 0))
    png_bg = _make_png_bytes(30, 15, (0, 0, 255))
    png_watermark = _make_png_bytes(6, 6, (10, 10, 10))
    png_linked = _make_png_bytes(9, 7, (200, 100, 0))

    assets_dir = tmp_path / "assets"
    (assets_dir / "media").mkdir(parents=True)
    # Put hero at media_path (media/image1.png) instead of root to verify fallback lookup
    (assets_dir / "media" / "image1.png").write_bytes(png_hero)
    # Put extra, bg, watermark, linked directly at root of assets_dir
    (assets_dir / "extra.png").write_bytes(png_extra)
    (assets_dir / "backdrop.png").write_bytes(png_bg)
    (assets_dir / "watermark.png").write_bytes(png_watermark)
    (assets_dir / "drill_pic.png").write_bytes(png_linked)

    doc = _make_export_document(
        include_declared_asset=True,
        extra_picture_name="extra.png",
        background_image="backdrop.png",
        bg_element_image="watermark.png",
        linked_picture_name="drill_pic.png",
    )
    # Add an asset with ppt/media/ prefix, invalid raster bytes, and a traversal path
    doc.assets.extend(
        [
            AssetRef(
                id="prefixed.png",
                filename="prefixed.png",
                media_path="ppt/media/prefixed.png",
                mime_type="image/png",
            ),
            AssetRef(
                id="missing.png",
                filename="missing.png",
                media_path="../../outside.png",
                mime_type="image/png",
            ),
        ]
    )
    (assets_dir / "media" / "prefixed.png").write_bytes(b"not-a-valid-image")
    (tmp_path / "outside.png").write_bytes(b"secret")

    blobs = load_media_blobs_from_dir(doc, assets_dir)
    by_name = {blob.filename: blob for blob in blobs}
    assert set(by_name.keys()) == {
        "image1.png",
        "prefixed.png",
        "backdrop.png",
        "watermark.png",
        "extra.png",
        "drill_pic.png",
    }
    assert (by_name["prefixed.png"].ref.width, by_name["prefixed.png"].ref.height) == (None, None)

    hero_blob = by_name["image1.png"]
    assert hero_blob.data == png_hero
    assert hero_blob.ref.byte_size == len(png_hero)
    assert hero_blob.ref.sha256 == hashlib.sha256(png_hero).hexdigest()
    assert (hero_blob.ref.width, hero_blob.ref.height) == (20, 10)
    assert hero_blob.ref.mime_type == "image/png"

    assert by_name["extra.png"].ref.byte_size == len(png_extra)
    assert by_name["backdrop.png"].ref.sha256 == hashlib.sha256(png_bg).hexdigest()
    assert by_name["watermark.png"].ref.width == 6
    assert by_name["drill_pic.png"].ref.height == 7

    # Nonexistent directory returns empty list cleanly
    assert load_media_blobs_from_dir(doc, tmp_path / "does-not-exist") == []


def test_discover_assets_dir_priority(tmp_path: Path) -> None:
    """discover_assets_dir prefers assets/, then <images_folder>/, then matching parent dir."""
    doc = _make_export_document(images_folder="11-Birthrights")
    ir_file = tmp_path / "11-Birthrights.ir.json"
    ir_file.write_text("{}", encoding="utf-8")

    # None when no folder exists
    assert discover_assets_dir(doc, ir_file) is None

    # Sibling <images_folder>/
    img_dir = tmp_path / "11-Birthrights"
    img_dir.mkdir()
    assert discover_assets_dir(doc, ir_file) == img_dir

    # Sibling assets/ takes priority over <images_folder>/
    assets_dir = tmp_path / "assets"
    assets_dir.mkdir()
    assert discover_assets_dir(doc, ir_file) == assets_dir

    # Extracted directory layout where parent.name == document.images_folder
    extracted_deck = tmp_path / "extracted" / "11-Birthrights"
    extracted_deck.mkdir(parents=True)
    nested_ir = extracted_deck / "11-Birthrights.ir.json"
    nested_ir.write_text("{}", encoding="utf-8")
    assert discover_assets_dir(doc, nested_ir) == extracted_deck


# ---------------------------------------------------------------------------
# 2. DeckService.export_to_file & DeckService.roundtrip
# ---------------------------------------------------------------------------


def test_deck_service_export_to_file_inputs_and_asset_discovery(tmp_path: Path) -> None:
    """export_to_file supports DeckDocument, dict, and Path inputs with auto asset discovery."""
    doc = _make_export_document()
    png = _make_png_bytes(16, 16)

    # 1. Path input with auto-discovered sibling assets/ directory
    bundle_dir = tmp_path / "bundle"
    (bundle_dir / "assets").mkdir(parents=True)
    (bundle_dir / "assets" / "image1.png").write_bytes(png)
    ir_path = bundle_dir / "birthrights.ir.json"
    ir_path.write_text(doc.model_dump_json(indent=2), encoding="utf-8")

    writer = RecordingWriter()
    service = DeckService(writer=writer)
    out_path = tmp_path / "out" / "nested" / "birthrights.pptx"
    result, written_path = service.export_to_file(ir_path, out_path)

    assert written_path == out_path
    assert out_path.read_bytes() == b"PK\x03\x04exported-pptx-payload"
    assert result.file_name == "11-Birthrights.pptx"
    assert len(writer.requests) == 1
    req = writer.requests[0]
    assert len(req.assets) == 1
    assert req.assets[0].filename == "image1.png"
    assert req.assets[0].ref.sha256 == hashlib.sha256(png).hexdigest()
    assert req.options.slide_width_emu == DEFAULT_EXPORT_SLIDE_WIDTH_EMU
    assert req.options.slide_height_emu == DEFAULT_EXPORT_SLIDE_HEIGHT_EMU

    # 2. Path input with sibling <images_folder>/ directory
    sibling_dir = tmp_path / "sibling"
    (sibling_dir / "11-Birthrights").mkdir(parents=True)
    (sibling_dir / "11-Birthrights" / "image1.png").write_bytes(png)
    sibling_ir = sibling_dir / "birthrights.ir.json"
    sibling_ir.write_text(doc.model_dump_json(), encoding="utf-8")

    service.export_to_file(sibling_ir, tmp_path / "sibling.pptx")
    assert len(writer.requests[-1].assets) == 1

    # 3. Dict input with explicit assets_dir and custom ExportOptions
    custom_opts = ExportOptions(slide_width_emu=9_144_000, slide_height_emu=6_858_000)
    service.export_to_file(
        doc.model_dump(mode="json"),
        tmp_path / "from_dict.pptx",
        assets_dir=bundle_dir / "assets",
        options=custom_opts,
    )
    assert writer.requests[-1].options == custom_opts
    assert len(writer.requests[-1].assets) == 1

    # 4. DeckDocument input with embed_media=False skips disk asset loading
    service.export_to_file(
        doc,
        tmp_path / "no_media.pptx",
        assets_dir=bundle_dir / "assets",
        options=ExportOptions(embed_media=False),
    )
    assert writer.requests[-1].assets == []

    # 5. Explicit assets list overrides directory lookup
    explicit_blob = MediaBlob(ref=doc.assets[0], data=b"raw-bytes")
    service.export_to_file(doc, tmp_path / "explicit.pptx", assets=[explicit_blob])
    assert writer.requests[-1].assets == [explicit_blob]

    # 6. Invalid dict raises ValidationError
    with pytest.raises(ValidationError):
        service.export_to_file({"file_name": "incomplete.pptx"}, tmp_path / "bad.pptx")


def test_deck_service_roundtrip(tmp_path: Path) -> None:
    """roundtrip extracts a PPTX source and feeds document + assets into DeckWriter."""
    reader = RecordingReader()
    writer = RecordingWriter()
    service = DeckService(reader=reader, writer=writer)

    pptx_path = tmp_path / "source.pptx"
    pptx_path.write_bytes(b"PK\x03\x04src")
    opts = ExportOptions(embed_notes=True)

    extract_res, export_res = service.roundtrip(pptx_path, export_options=opts)
    assert extract_res.document.file_name == "source.pptx"
    assert export_res.pptx_bytes == b"PK\x03\x04exported-pptx-payload"
    assert len(reader.requests) == 1
    assert len(writer.requests) == 1
    assert writer.requests[0].document == extract_res.document
    assert writer.requests[0].assets == extract_res.assets
    assert writer.requests[0].options == opts


# ---------------------------------------------------------------------------
# 3. FastAPI HTTP Export Endpoints (/v1/export and /v1/export/bundle)
# ---------------------------------------------------------------------------


def test_http_export_json_200_422_and_501() -> None:
    """POST /v1/export returns 200 PPTX with diagnostics header, 422 on bad IR, 501 on stub."""
    diag = Diagnostic(
        code="MISSING_ASSET",
        severity="warning",
        slide_number=1,
        message="image1.png not supplied",
    )
    writer = RecordingWriter(diagnostics=[diag], file_name_override='dir/"clean".pptx')
    client = TestClient(create_app(service=DeckService(writer=writer)))

    doc_json = _make_export_document().model_dump(mode="json")
    resp = client.post(
        "/v1/export?slide_width_emu=9144000&slide_height_emu=6858000",
        json=doc_json,
    )
    assert resp.status_code == 200
    assert resp.headers["content-type"] == PPTX_MEDIA_TYPE
    assert resp.headers["content-disposition"] == 'attachment; filename="clean.pptx"'
    assert resp.headers["x-hsu-diagnostics-count"] == "1"
    assert resp.content == b"PK\x03\x04exported-pptx-payload"
    assert writer.requests[0].options.slide_width_emu == 9_144_000
    assert writer.requests[0].options.slide_height_emu == 6_858_000

    # Invalid JSON payload returns 422
    bad_resp = client.post("/v1/export", json={"file_name": "broken.pptx"})
    assert bad_resp.status_code == 422

    # Stub NotImplementedError writer returns 501
    stub_client = TestClient(create_app(service=DeckService(writer=StubNotImplementedWriter())))
    resp_501 = stub_client.post("/v1/export", json=doc_json)
    assert resp_501.status_code == 501
    assert resp_501.json()["detail"]["code"] == "export_not_implemented"
    assert resp_501.json()["detail"]["schema_version"] == SCHEMA_VERSION

    # Filename sanitizer edge cases
    assert _safe_content_disposition_filename("deck") == "deck.pptx"
    assert _safe_content_disposition_filename("..") == "presentation.pptx"


def test_http_export_bundle_with_assets_empty_422_and_501() -> None:
    """POST /v1/export/bundle accepts multipart document + optional binary assets."""
    doc = _make_export_document(extra_picture_name="extra.png")
    doc_bytes = doc.model_dump_json().encode("utf-8")
    png_hero = _make_png_bytes(24, 16, (255, 0, 0))
    png_extra = _make_png_bytes(10, 10, (0, 255, 0))

    writer = RecordingWriter(
        diagnostics=[
            Diagnostic(code="INFO_1", severity="info", message="a"),
            Diagnostic(code="INFO_2", severity="info", message="b"),
        ]
    )
    client = TestClient(create_app(service=DeckService(writer=writer)))

    # 1. Multipart with document + 2 binary assets
    resp = client.post(
        "/v1/export/bundle",
        files=[
            ("document", ("11-Birthrights.ir.json", doc_bytes, "application/json")),
            ("assets", ("image1.png", png_hero, "image/png")),
            ("assets", ("extra.png", png_extra, "application/octet-stream")),
        ],
    )
    assert resp.status_code == 200
    assert resp.headers["content-type"] == PPTX_MEDIA_TYPE
    assert resp.headers["content-disposition"] == 'attachment; filename="11-Birthrights.pptx"'
    assert resp.headers["x-hsu-diagnostics-count"] == "2"
    assert resp.content == b"PK\x03\x04exported-pptx-payload"

    req = writer.requests[0]
    assert len(req.assets) == 2
    by_name = {blob.filename: blob for blob in req.assets}
    assert by_name["image1.png"].data == png_hero
    assert by_name["image1.png"].ref.sha256 == hashlib.sha256(png_hero).hexdigest()
    assert (by_name["image1.png"].ref.width, by_name["image1.png"].ref.height) == (24, 16)
    assert by_name["extra.png"].ref.mime_type == "image/png"
    assert by_name["extra.png"].ref.byte_size == len(png_extra)

    # 2. Multipart with document only (no assets field)
    resp_no_assets = client.post(
        "/v1/export/bundle",
        files={"document": ("11-Birthrights.ir.json", doc_bytes, "application/json")},
    )
    assert resp_no_assets.status_code == 200
    assert writer.requests[-1].assets == []

    # 3. Invalid DeckDocument JSON -> 422
    resp_invalid = client.post(
        "/v1/export/bundle",
        files={"document": ("bad.ir.json", b'{"file_name": "missing.pptx"}', "application/json")},
    )
    assert resp_invalid.status_code == 422

    # 4. Empty document -> 422
    resp_empty = client.post(
        "/v1/export/bundle",
        files={"document": ("empty.ir.json", b"", "application/json")},
    )
    assert resp_empty.status_code == 422

    # 5. Non-UTF-8 bytes -> 422
    resp_utf8 = client.post(
        "/v1/export/bundle",
        files={"document": ("binary.ir.json", b"\xff\xfe\xfa", "application/json")},
    )
    assert resp_utf8.status_code == 422

    # 6. Invalid asset filename -> 400
    resp_bad_asset = client.post(
        "/v1/export/bundle",
        files=[
            ("document", ("11-Birthrights.ir.json", doc_bytes, "application/json")),
            ("assets", ("..", b"bad", "application/octet-stream")),
        ],
    )
    assert resp_bad_asset.status_code == 400

    # 7. Stub writer -> 501
    stub_client = TestClient(create_app(service=DeckService(writer=StubNotImplementedWriter())))
    resp_501 = stub_client.post(
        "/v1/export/bundle",
        files={"document": ("11-Birthrights.ir.json", doc_bytes, "application/json")},
    )
    assert resp_501.status_code == 501
    assert resp_501.json()["detail"]["code"] == "export_not_implemented"


def test_http_export_bundle_async_client() -> None:
    """POST /v1/export/bundle works over async ASGI transport."""

    async def _run() -> None:
        doc_bytes = _make_export_document().model_dump_json().encode("utf-8")
        png = _make_png_bytes(4, 4)
        writer = RecordingWriter()
        app = create_app(service=DeckService(writer=writer))
        transport = httpx.ASGITransport(app=app)
        async with httpx.AsyncClient(transport=transport, base_url="http://test") as client:
            resp = await client.post(
                "/v1/export/bundle",
                files=[
                    ("document", ("deck.ir.json", doc_bytes, "application/json")),
                    ("assets", ("image1.png", png, "image/png")),
                ],
            )
            assert resp.status_code == 200
            assert resp.headers["x-hsu-diagnostics-count"] == "0"
            assert len(writer.requests[0].assets) == 1

    asyncio.run(_run())


# ---------------------------------------------------------------------------
# 4. CLI Commands: `hsu export` and `hsu roundtrip`
# ---------------------------------------------------------------------------


def test_cli_export_command_success_and_options(tmp_path: Path) -> None:
    """hsu export validates IR JSON, discovers assets, converts inches to EMU, and writes PPTX."""
    assert (
        _default_export_output_path(tmp_path / "birthrights.ir.json")
        == tmp_path / "birthrights.pptx"
    )
    assert _default_export_output_path(tmp_path / "exodus.json") == tmp_path / "exodus.pptx"
    assert _normalize_cli_args(["export", "deck.ir.json"]) == ["export", "deck.ir.json"]
    assert _normalize_cli_args(["roundtrip", "deck.pptx"]) == ["roundtrip", "deck.pptx"]

    doc = _make_export_document()
    png = _make_png_bytes(10, 10)
    bundle = tmp_path / "bundle"
    (bundle / "assets").mkdir(parents=True)
    (bundle / "assets" / "image1.png").write_bytes(png)
    ir_file = bundle / "birthrights.ir.json"
    ir_file.write_text(doc.model_dump_json(indent=2), encoding="utf-8")

    writer = RecordingWriter(
        diagnostics=[Diagnostic(code="WARN_1", severity="warning", message="demo")]
    )
    cli = create_cli_app(service_factory=lambda: DeckService(writer=writer))
    runner = CliRunner()

    # Default output path & auto-discovered assets/
    res = runner.invoke(cli, ["export", str(ir_file)])
    assert res.exit_code == 0, res.output
    default_out = bundle / "birthrights.pptx"
    assert default_out.read_bytes() == b"PK\x03\x04exported-pptx-payload"
    assert "1 slides" in res.output
    assert "1 linked" in res.output
    assert "1 custom shows" in res.output
    assert "1 assets" in res.output
    assert "1 diagnostics" in res.output
    assert writer.requests[0].options.slide_width_emu == 12_192_000
    assert writer.requests[0].options.slide_height_emu == 6_858_000

    # Explicit --output, --assets-dir, --width-in, --height-in
    alt_assets = tmp_path / "alt_assets"
    alt_assets.mkdir()
    (alt_assets / "image1.png").write_bytes(png)
    custom_out = tmp_path / "custom" / "deck-4x3.pptx"
    res_custom = runner.invoke(
        cli,
        [
            "export",
            str(ir_file),
            "--output",
            str(custom_out),
            "--assets-dir",
            str(alt_assets),
            "--width-in",
            "10",
            "--height-in",
            "7.5",
        ],
    )
    assert res_custom.exit_code == 0, res_custom.output
    assert custom_out.is_file()
    assert writer.requests[-1].options.slide_width_emu == 9_144_000
    assert writer.requests[-1].options.slide_height_emu == 6_858_000
    assert len(writer.requests[-1].assets) == 1


def test_cli_export_command_error_paths(tmp_path: Path) -> None:
    """hsu export prints clean Rich errors and exits 1 for invalid inputs or stub writer."""
    cli = create_cli_app(service_factory=lambda: DeckService(writer=RecordingWriter()))
    runner = CliRunner()

    # Missing file
    assert runner.invoke(cli, ["export", str(tmp_path / "missing.ir.json")]).exit_code == 1

    # Invalid JSON / Pydantic ValidationError
    bad_ir = tmp_path / "bad.ir.json"
    bad_ir.write_text(json.dumps({"file_name": "incomplete.pptx"}), encoding="utf-8")
    res_bad = runner.invoke(cli, ["export", str(bad_ir)])
    assert res_bad.exit_code == 1
    assert "Invalid DeckDocument JSON" in res_bad.output

    # Non-UTF-8 file
    bin_ir = tmp_path / "bin.ir.json"
    bin_ir.write_bytes(b"\xff\xfe\xfd")
    res_bin = runner.invoke(cli, ["export", str(bin_ir)])
    assert res_bin.exit_code == 1

    # Valid file with bad options
    valid_ir = tmp_path / "valid.ir.json"
    valid_ir.write_text(_make_export_document().model_dump_json(), encoding="utf-8")
    missing_assets = runner.invoke(
        cli,
        ["export", str(valid_ir), "--assets-dir", str(tmp_path / "nope")],
    )
    assert missing_assets.exit_code == 1
    assert runner.invoke(cli, ["export", str(valid_ir), "--width-in", "0"]).exit_code == 1
    assert runner.invoke(cli, ["export", str(valid_ir), "--height-in", "-2"]).exit_code == 1

    # Stub writer raising NotImplementedError
    stub_cli = create_cli_app(
        service_factory=lambda: DeckService(writer=StubNotImplementedWriter())
    )
    res_stub = runner.invoke(stub_cli, ["export", str(valid_ir)])
    assert res_stub.exit_code == 1
    assert "Writer unavailable" in res_stub.output

    # Validation error truncation helper (>5 errors)
    try:
        DeckDocument.model_validate({})
    except ValidationError as exc:
        formatted = _format_validation_error(exc, max_items=2)
        assert "more error(s)" in formatted


def test_cli_roundtrip_command_success_preview_and_errors(tmp_path: Path) -> None:
    """hsu roundtrip writes a round-tripped PPTX, optional HTML preview, and handles errors."""
    src_pptx = tmp_path / "14-Exodus.pptx"
    src_pptx.write_bytes(b"PK\x03\x04src")

    reader = RecordingReader()
    writer = RecordingWriter()
    cli = create_cli_app(service_factory=lambda: DeckService(reader=reader, writer=writer))
    runner = CliRunner()

    # Default output path (<stem>-roundtrip.pptx) + optional HTML preview
    preview_html = tmp_path / "previews" / "exodus-rt.html"
    res = runner.invoke(
        cli,
        ["roundtrip", str(src_pptx), "--preview-output", str(preview_html)],
    )
    assert res.exit_code == 0, res.output
    default_out = tmp_path / "14-Exodus-roundtrip.pptx"
    assert default_out.read_bytes() == b"PK\x03\x04exported-pptx-payload"
    assert preview_html.is_file()
    assert "<!doctype html>" in preview_html.read_text(encoding="utf-8").lower()
    assert "Round-tripped" in res.output
    assert "Rendered roundtrip preview" in res.output
    # Reader called twice: initial extract + re-extract for preview
    assert len(reader.requests) == 2

    # Explicit --output without preview
    explicit_out = tmp_path / "out" / "custom.pptx"
    res_explicit = runner.invoke(cli, ["roundtrip", str(src_pptx), "--output", str(explicit_out)])
    assert res_explicit.exit_code == 0, res_explicit.output
    assert explicit_out.read_bytes() == b"PK\x03\x04exported-pptx-payload"

    # Error paths: missing file, non-.pptx file
    assert runner.invoke(cli, ["roundtrip", str(tmp_path / "missing.pptx")]).exit_code == 1
    txt = tmp_path / "notes.txt"
    txt.write_text("hi", encoding="utf-8")
    assert runner.invoke(cli, ["roundtrip", str(txt)]).exit_code == 1

    # Writer NotImplementedError
    stub_cli = create_cli_app(
        service_factory=lambda: DeckService(
            reader=RecordingReader(),
            writer=StubNotImplementedWriter(),
        )
    )
    assert runner.invoke(stub_cli, ["roundtrip", str(src_pptx)]).exit_code == 1

    # Corrupt input PPTX
    bad_cli = create_cli_app(
        service_factory=lambda: DeckService(
            reader=RecordingReader(error=zipfile.BadZipFile("corrupt")),
            writer=RecordingWriter(),
        )
    )
    assert runner.invoke(bad_cli, ["roundtrip", str(src_pptx)]).exit_code == 1

    # Preview re-extract error
    preview_fail_cli = create_cli_app(
        service_factory=lambda: DeckService(
            reader=RecordingReader(error=ValueError("preview boom"), fail_on_call=2),
            writer=RecordingWriter(),
        )
    )
    res_preview_fail = runner.invoke(
        preview_fail_cli,
        ["roundtrip", str(src_pptx), "--preview-output", str(tmp_path / "fail.html")],
    )
    assert res_preview_fail.exit_code == 1
    assert "preview boom" in res_preview_fail.output


# ---------------------------------------------------------------------------
# 5. Top-Level SDK: export_pptx() & Lazy Imports
# ---------------------------------------------------------------------------


def test_top_level_export_pptx_and_sdk_exports(tmp_path: Path) -> None:
    """export_pptx exports in memory or to disk and stays free of python-pptx imports."""
    for symbol in (
        "DEFAULT_EXPORT_SLIDE_WIDTH_EMU",
        "DEFAULT_EXPORT_SLIDE_HEIGHT_EMU",
        "ExportOptions",
        "ExportRequest",
        "ExportResult",
        "export_pptx",
        "load_media_blobs_from_dir",
    ):
        assert symbol in hsu_extractor.__all__
        assert hasattr(hsu_extractor, symbol)

    doc = _make_export_document()
    png = _make_png_bytes(8, 8)
    assets_dir = tmp_path / "assets"
    assets_dir.mkdir()
    (assets_dir / "image1.png").write_bytes(png)

    writer = RecordingWriter()
    in_memory = export_pptx(doc, assets_dir=assets_dir, writer=writer)
    assert in_memory.pptx_bytes == b"PK\x03\x04exported-pptx-payload"
    assert len(writer.requests[0].assets) == 1

    out_file = tmp_path / "sdk-out.pptx"
    on_disk = export_pptx(
        doc.model_dump(mode="json"),
        out_file,
        assets_dir=assets_dir,
        options=ExportOptions(embed_notes=True),
        writer=writer,
    )
    assert on_disk.pptx_bytes == b"PK\x03\x04exported-pptx-payload"
    assert out_file.read_bytes() == b"PK\x03\x04exported-pptx-payload"
    assert writer.requests[-1].options.embed_notes is True

    # Ensure importing export symbols never pulls in python-pptx
    code = (
        "import sys; "
        "from hsu_extractor import export_pptx, load_media_blobs_from_dir, ExportOptions; "
        "assert callable(export_pptx); "
        "assert callable(load_media_blobs_from_dir); "
        "assert ExportOptions().slide_width_emu == 12_192_000; "
        "assert 'pptx' not in sys.modules; "
        "assert 'hsu_extractor.pptx.reader' not in sys.modules"
    )
    proc = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, check=False)
    assert proc.returncode == 0, proc.stderr
