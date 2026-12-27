"""FastAPI HTTP service factory exposing deck extraction, schema, and export endpoints."""

import zipfile
from typing import TYPE_CHECKING, Any, Literal

from hsu_extractor.domain.document import SCHEMA_VERSION, DeckDocument
from hsu_extractor.formats.mbs_json import serialize_mbs_json
from hsu_extractor.service.engine import DeckService
from hsu_extractor.service.ports import ExportRequest

if TYPE_CHECKING:
    from fastapi import FastAPI

SERVICE_EXTRA_HINT = (
    "FastAPI service dependencies are not installed. "
    "Install them with: uv sync --extra service (or pip install 'hsu-extractor[service]')."
)


def create_app(service: DeckService | None = None) -> "FastAPI":
    """Create a FastAPI application backed by ``DeckService``.

    Endpoints:
    - ``GET /healthz``: service liveness and IR schema version.
    - ``GET /v1/schema/deck-document``: standalone Draft 2020-12 ``DeckDocument`` JSON Schema.
    - ``POST /v1/extract``: multipart ``.pptx`` upload returning MBS JSON or IR JSON with
      serializable asset metadata (no binary payloads).
    - ``POST /v1/preview``: multipart ``.pptx`` upload returning a self-contained interactive
      960x540 HTML preview.
    - ``POST /v1/export``: accepts evaluated ``DeckDocument`` JSON validated by Pydantic,
      returning HTTP 501 for the Phase 2 export boundary or PPTX bytes when a writer is active.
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
    def export_deck(document: DeckDocument) -> Any:
        try:
            export_result = deck_service.export(ExportRequest(document=document))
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

        return Response(
            content=export_result.pptx_bytes,
            media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            headers={
                "Content-Disposition": f'attachment; filename="{export_result.file_name}"',
            },
        )

    return app


__all__ = ["SERVICE_EXTRA_HINT", "create_app"]
