"""FastAPI HTTP service factory exposing deck extraction, schema, preview, and PPTX export."""

import hashlib
import json
import mimetypes
import zipfile
from pathlib import Path
from typing import TYPE_CHECKING, Any, Literal

from pydantic import ValidationError

from hsu_extractor.domain.assets import AssetRef, MediaBlob
from hsu_extractor.domain.document import SCHEMA_VERSION, DeckDocument
from hsu_extractor.formats.mbs_json import serialize_mbs_json
from hsu_extractor.formats.schema import validate_deck_document
from hsu_extractor.service.engine import DeckService, _inspect_image_dimensions
from hsu_extractor.service.ports import ExportOptions, ExportRequest

if TYPE_CHECKING:
    from fastapi import FastAPI

PPTX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation"

SERVICE_EXTRA_HINT = (
    "FastAPI service dependencies are not installed. "
    "Install them with: uv sync --extra service (or pip install 'hsu-extractor[service]')."
)


def _safe_content_disposition_filename(file_name: str) -> str:
    """Sanitize a filename for safe use in a Content-Disposition attachment header."""
    cleaned = Path(file_name).name.replace('"', "").replace("\r", "").replace("\n", "").strip()
    if not cleaned or cleaned in (".", ".."):
        return "presentation.pptx"
    if not cleaned.lower().endswith(".pptx"):
        return f"{cleaned}.pptx"
    return cleaned


def create_app(service: DeckService | None = None) -> "FastAPI":
    """Create a FastAPI application backed by ``DeckService``.

    Endpoints:
    - ``GET /healthz``: service liveness and IR schema version.
    - ``GET /v1/schema/deck-document``: standalone Draft 2020-12 ``DeckDocument`` JSON Schema.
    - ``POST /v1/extract``: multipart ``.pptx`` upload returning MBS JSON or IR JSON with
      serializable asset metadata (no binary payloads).
    - ``POST /v1/preview``: multipart ``.pptx`` upload returning a self-contained interactive
      960x540 HTML preview.
    - ``POST /v1/export``: accepts evaluated ``DeckDocument`` JSON validated by Pydantic and
      returns a generated ``.pptx`` binary (or HTTP 501 when the configured writer raises
      ``NotImplementedError``).
    - ``POST /v1/export/bundle``: accepts a multipart ``DeckDocument`` JSON file plus optional
      binary media assets and returns a generated ``.pptx`` binary.
    """
    try:
        from fastapi import FastAPI, File, HTTPException, Query, Response, UploadFile
        from fastapi.responses import HTMLResponse, JSONResponse
    except ImportError as exc:
        raise ImportError(SERVICE_EXTRA_HINT) from exc

    deck_service = service if service is not None else DeckService()
    app = FastAPI(
        title="hsu-extractor",
        version=SCHEMA_VERSION,
        description="Typed PowerPoint and MBS presentation deck extraction and conversion service.",
    )

    def _build_export_options(
        slide_width_emu: int | None,
        slide_height_emu: int | None,
    ) -> ExportOptions:
        kwargs: dict[str, Any] = {}
        if slide_width_emu is not None:
            kwargs["slide_width_emu"] = slide_width_emu
        if slide_height_emu is not None:
            kwargs["slide_height_emu"] = slide_height_emu
        return ExportOptions(**kwargs)

    def _run_export_response(request: ExportRequest) -> Any:
        try:
            export_result = deck_service.export(request)
        except NotImplementedError as exc:
            return JSONResponse(
                status_code=501,
                content={
                    "detail": {
                        "code": "export_not_implemented",
                        "phase": 2,
                        "schema_version": SCHEMA_VERSION,
                        "contract": "Evaluated DeckDocument JSON -> .pptx",
                        "message": str(exc),
                    }
                },
            )

        safe_name = _safe_content_disposition_filename(export_result.file_name)
        return Response(
            content=export_result.pptx_bytes,
            media_type=PPTX_MEDIA_TYPE,
            headers={
                "Content-Disposition": f'attachment; filename="{safe_name}"',
                "X-HSU-Diagnostics-Count": str(len(export_result.diagnostics)),
            },
        )

    @app.get("/healthz")
    def healthz() -> dict[str, str]:
        return {
            "status": "ok",
            "schema_version": SCHEMA_VERSION,
        }

    @app.get("/v1/schema/deck-document")
    def get_deck_document_schema() -> dict[str, Any]:
        return deck_service.get_schema()

    @app.post("/v1/extract")
    async def extract_deck(
        file: UploadFile = File(...),
        format: Literal["mbs_json", "ir"] = Query(default="mbs_json"),
        include_mbs_extensions: bool = Query(default=True),
    ) -> dict[str, Any]:
        filename = file.filename or "presentation.pptx"
        if not filename.lower().endswith(".pptx"):
            raise HTTPException(
                status_code=400,
                detail=f"Uploaded file must have a .pptx extension (got {filename!r}).",
            )

        payload = await file.read()
        if not payload:
            raise HTTPException(status_code=400, detail="Uploaded .pptx file is empty.")

        try:
            result = deck_service.extract(payload, file_name=filename)
        except (ValueError, zipfile.BadZipFile) as exc:
            raise HTTPException(status_code=400, detail=f"Invalid PPTX archive: {exc}") from exc

        if format == "mbs_json":
            doc_payload = serialize_mbs_json(
                result.document,
                include_mbs_extensions=include_mbs_extensions,
            )
        else:
            doc_payload = result.document.model_dump(mode="json")

        asset_refs = (
            [blob.ref.model_dump(mode="json") for blob in result.assets]
            if result.assets
            else [ref.model_dump(mode="json") for ref in result.document.assets]
        )
        diagnostics = [diag.model_dump(mode="json") for diag in result.document.diagnostics]

        return {
            "format": format,
            "schema_version": result.document.schema_version,
            "document": doc_payload,
            "assets": asset_refs,
            "diagnostics": diagnostics,
        }

    @app.post("/v1/preview", response_class=HTMLResponse)
    async def preview_deck(
        file: UploadFile = File(...),
        slide: int | None = Query(default=None, ge=1),
        step: int | None = Query(default=None, ge=0),
        include_linked: bool = Query(default=True),
    ) -> HTMLResponse:
        filename = file.filename or "presentation.pptx"
        if not filename.lower().endswith(".pptx"):
            raise HTTPException(
                status_code=400,
                detail=f"Uploaded file must have a .pptx extension (got {filename!r}).",
            )

        payload = await file.read()
        if not payload:
            raise HTTPException(status_code=400, detail="Uploaded .pptx file is empty.")

        try:
            html_output = deck_service.render_preview_html(
                payload,
                file_name=filename,
                slide_numbers=[slide] if slide is not None else None,
                include_linked=include_linked,
                initial_slide=slide,
                initial_step=step,
            )
        except (ValueError, zipfile.BadZipFile) as exc:
            raise HTTPException(status_code=400, detail=f"Preview failed: {exc}") from exc

        return HTMLResponse(content=html_output, media_type="text/html; charset=utf-8")

    @app.post("/v1/export")
    def export_deck(
        document: DeckDocument,
        slide_width_emu: int | None = Query(default=None, gt=0),
        slide_height_emu: int | None = Query(default=None, gt=0),
    ) -> Any:
        options = _build_export_options(slide_width_emu, slide_height_emu)
        return _run_export_response(ExportRequest(document=document, options=options))

    @app.post("/v1/export/bundle")
    async def export_deck_bundle(
        document: UploadFile = File(...),
        assets: list[UploadFile] = File(default=[]),
        slide_width_emu: int | None = Query(default=None, gt=0),
        slide_height_emu: int | None = Query(default=None, gt=0),
    ) -> Any:
        raw_doc = await document.read()
        if not raw_doc:
            raise HTTPException(
                status_code=422,
                detail="Uploaded DeckDocument JSON file is empty.",
            )
        try:
            decoded_doc = raw_doc.decode("utf-8")
        except UnicodeDecodeError as exc:
            raise HTTPException(
                status_code=422,
                detail=f"Uploaded DeckDocument JSON is not valid UTF-8: {exc}",
            ) from exc
        try:
            validated_doc = validate_deck_document(decoded_doc)
        except ValidationError as exc:
            raise HTTPException(
                status_code=422,
                detail=json.loads(exc.json()),
            ) from exc

        existing_refs: dict[str, AssetRef] = {}
        for ref in validated_doc.assets:
            safe_ref_name = Path(ref.filename).name
            if safe_ref_name and safe_ref_name not in (".", ".."):
                existing_refs[safe_ref_name] = ref

        blobs_by_name: dict[str, MediaBlob] = {}
        for upload in assets:
            raw_name = upload.filename or ""
            safe_name = Path(raw_name).name
            if not safe_name or safe_name in (".", ".."):
                raise HTTPException(
                    status_code=400,
                    detail=f"Invalid media asset filename: {raw_name!r}",
                )
            blob_bytes = await upload.read()
            digest = hashlib.sha256(blob_bytes).hexdigest()
            base_ref = existing_refs.get(safe_name)
            upload_mime = (
                upload.content_type
                if upload.content_type and upload.content_type != "application/octet-stream"
                else None
            )
            mime_type = (
                (base_ref.mime_type if base_ref and base_ref.mime_type else None)
                or upload_mime
                or mimetypes.guess_type(safe_name)[0]
            )
            width = base_ref.width if base_ref else None
            height = base_ref.height if base_ref else None
            if width is None or height is None:
                detected_w, detected_h = _inspect_image_dimensions(blob_bytes)
                width = width if width is not None else detected_w
                height = height if height is not None else detected_h

            asset_ref = (
                base_ref.model_copy(
                    update={
                        "filename": safe_name,
                        "media_path": base_ref.media_path or f"media/{safe_name}",
                        "mime_type": mime_type,
                        "byte_size": len(blob_bytes),
                        "sha256": digest,
                        "width": width,
                        "height": height,
                    }
                )
                if base_ref is not None
                else AssetRef(
                    id=safe_name,
                    filename=safe_name,
                    media_path=f"media/{safe_name}",
                    mime_type=mime_type,
                    byte_size=len(blob_bytes),
                    sha256=digest,
                    width=width,
                    height=height,
                )
            )
            blobs_by_name[safe_name] = MediaBlob(ref=asset_ref, data=blob_bytes)

        options = _build_export_options(slide_width_emu, slide_height_emu)
        return _run_export_response(
            ExportRequest(
                document=validated_doc,
                assets=list(blobs_by_name.values()),
                options=options,
            )
        )

    return app


__all__ = ["PPTX_MEDIA_TYPE", "SERVICE_EXTRA_HINT", "create_app"]
