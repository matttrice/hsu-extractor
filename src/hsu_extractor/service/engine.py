"""DeckService orchestrating PPTX extraction, media export, schema lookup, and Phase 2 export."""

from __future__ import annotations

import importlib
from collections.abc import Callable, Sequence
from pathlib import Path
from typing import Any

from hsu_extractor.domain.assets import MediaBlob
from hsu_extractor.domain.document import DeckDocument
from hsu_extractor.formats.mbs_json import serialize_mbs_json, write_mbs_json
from hsu_extractor.formats.preview import render_deck_preview_html, write_deck_preview_html
from hsu_extractor.formats.schema import generate_deck_document_schema, validate_deck_document
from hsu_extractor.pptx.archive import PptxArchive
from hsu_extractor.pptx.writer import PptxDeckWriter
from hsu_extractor.service.ports import (
    DeckReader,
    DeckWriter,
    ExportRequest,
    ExportResult,
    ExtractOptions,
    ExtractRequest,
    ExtractResult,
    PptxSource,
)


def _load_default_reader() -> DeckReader:
    """Lazily import and construct the default ``PptxDeckReader`` on demand."""
    try:
        module = importlib.import_module("hsu_extractor.pptx.reader")
    except ModuleNotFoundError as exc:
        raise RuntimeError(
            "Default PptxDeckReader module ('hsu_extractor.pptx.reader') is not available. "
            "Supply an explicit DeckReader instance to DeckService."
        ) from exc

    reader_cls: Any = getattr(module, "PptxDeckReader", None)
    if reader_cls is None:
        raise RuntimeError("hsu_extractor.pptx.reader does not define PptxDeckReader.")
    return reader_cls()


def _load_default_writer() -> DeckWriter:
    """Construct the default ``PptxDeckWriter`` boundary."""
    return PptxDeckWriter()


def _safe_asset_filename(filename: str) -> str:
    """Return a sanitized base filename free of directory traversal segments."""
    base = Path(filename).name
    if not base or base in (".", ".."):
        raise ValueError(f"Invalid media asset filename: {filename!r}")
    return base


def _normalize_extract_source(
    source: PptxSource,
    file_name: str | None,
) -> tuple[Path | str | bytes, str | None]:
    """Normalize Path, str, bytes, or BinaryIO into an ExtractRequest-compatible source."""
    if isinstance(source, (Path, str, bytes)):
        return source, file_name
    inferred_name = file_name
    if inferred_name is None:
        stream_name = getattr(source, "name", None)
        if isinstance(stream_name, str) and stream_name:
            inferred_name = Path(stream_name).name
    raw = source.read()
    if not isinstance(raw, (bytes, bytearray)):
        raise TypeError("BinaryIO source must yield bytes.")
    return bytes(raw), inferred_name


class DeckService:
    """High-level orchestration service for PPTX extraction, media assets, and IR export."""

    def __init__(
        self,
        reader: DeckReader | None = None,
        writer: DeckWriter | None = None,
        *,
        reader_factory: Callable[[], DeckReader] | None = None,
        writer_factory: Callable[[], DeckWriter] | None = None,
    ) -> None:
        self._reader = reader
        self._writer = writer
        self._reader_factory = reader_factory or _load_default_reader
        self._writer_factory = writer_factory or _load_default_writer

    def _get_reader(self) -> DeckReader:
        if self._reader is None:
            self._reader = self._reader_factory()
        return self._reader

    def _get_writer(self) -> DeckWriter:
        if self._writer is None:
            self._writer = self._writer_factory()
        return self._writer

    def extract(
        self,
        source: PptxSource,
        *,
        file_name: str | None = None,
        options: ExtractOptions | None = None,
    ) -> ExtractResult:
        """Extract a ``DeckDocument`` IR and media blobs from a path, bytes, or binary stream."""
        normalized_source, resolved_name = _normalize_extract_source(source, file_name)
        request = ExtractRequest(
            source=normalized_source,
            file_name=resolved_name,
            options=options if options is not None else ExtractOptions(),
        )
        return self._get_reader().read(request)

    def extract_to_directory(
        self,
        source: PptxSource,
        output_dir: Path | str,
        *,
        file_name: str | None = None,
        options: ExtractOptions | None = None,
        write_mbs: bool = True,
        write_ir: bool = False,
        include_mbs_extensions: bool = True,
    ) -> tuple[ExtractResult, Path]:
        """Extract a deck, write MBS/IR JSON files and media blobs to ``output_dir``.

        Writes extracted media files and ``{stem}.json`` (and optionally ``{stem}.ir.json``)
        directly inside ``output_dir``. Returns ``(ExtractResult, primary_json_path)``.
        """
        if not write_mbs and not write_ir:
            raise ValueError("At least one of write_mbs or write_ir must be True.")

        result = self.extract(source, file_name=file_name, options=options)
        target_dir = Path(output_dir)
        target_dir.mkdir(parents=True, exist_ok=True)

        self._write_media_blobs(result.assets, target_dir)

        stem = result.document.images_folder or Path(result.document.file_name).stem
        primary_path: Path | None = None

        if write_mbs:
            mbs_path = target_dir / f"{stem}.json"
            write_mbs_json(
                result.document,
                mbs_path,
                include_mbs_extensions=include_mbs_extensions,
            )
            primary_path = mbs_path

        if write_ir:
            ir_path = target_dir / f"{stem}.ir.json"
            ir_json = result.document.model_dump_json(indent=2) + "\n"
            ir_path.write_text(ir_json, encoding="utf-8")
            if primary_path is None:
                primary_path = ir_path

        assert primary_path is not None
        return result, primary_path

    def extract_images(
        self,
        source: PptxSource,
        output_dir: Path | str,
        *,
        file_name: str | None = None,
    ) -> list[Path]:
        """Extract all embedded media files from a PPTX source into ``output_dir``.

        Uses pure-archive inspection by default, or delegates to an explicitly injected
        ``DeckReader`` when one is configured.
        """
        blobs: list[MediaBlob]
        if self._reader is not None:
            result = self.extract(
                source,
                file_name=file_name,
                options=ExtractOptions(include_assets=True),
            )
            blobs = result.assets
        else:
            archive = PptxArchive.from_source(
                source,
                file_name=file_name,
                load_media_dimensions=False,
            )
            blobs = archive.list_media_blobs()

        if not blobs:
            return []

        target_dir = Path(output_dir)
        target_dir.mkdir(parents=True, exist_ok=True)
        return self._write_media_blobs(blobs, target_dir)

    def serialize_mbs(
        self,
        document: DeckDocument,
        *,
        include_mbs_extensions: bool = True,
    ) -> dict[str, Any]:
        """Serialize a ``DeckDocument`` into an MBS Extractor JSON dictionary."""
        return serialize_mbs_json(document, include_mbs_extensions=include_mbs_extensions)

    def render_preview_html(
        self,
        source: PptxSource,
        *,
        file_name: str | None = None,
        options: ExtractOptions | None = None,
        slide_numbers: Sequence[int] | None = None,
        include_linked: bool = True,
        initial_slide: int | None = None,
        initial_step: int | None = None,
        title: str | None = None,
    ) -> str:
        """Extract a PPTX source and render a self-contained 960x540 interactive HTML preview."""
        result = self.extract(source, file_name=file_name, options=options)
        return render_deck_preview_html(
            result,
            slide_numbers=slide_numbers,
            include_linked=include_linked,
            initial_slide=initial_slide,
            initial_step=initial_step,
            title=title,
        )

    def preview_to_file(
        self,
        source: PptxSource,
        output_path: Path | str,
        *,
        file_name: str | None = None,
        options: ExtractOptions | None = None,
        slide_numbers: Sequence[int] | None = None,
        include_linked: bool = True,
        initial_slide: int | None = None,
        initial_step: int | None = None,
        title: str | None = None,
    ) -> tuple[ExtractResult, Path]:
        """Extract a PPTX source and write a self-contained HTML preview to ``output_path``."""
        result = self.extract(source, file_name=file_name, options=options)
        written = write_deck_preview_html(
            result,
            Path(output_path),
            slide_numbers=slide_numbers,
            include_linked=include_linked,
            initial_slide=initial_slide,
            initial_step=initial_step,
            title=title,
        )
        return result, written

    def export(self, request: ExportRequest) -> ExportResult:
        """Validate a ``DeckDocument`` IR and delegate PPTX generation to ``DeckWriter``."""
        validated_doc = validate_deck_document(request.document.model_dump(mode="python"))
        validated_request = request.model_copy(update={"document": validated_doc})
        return self._get_writer().write(validated_request)

    def get_schema(self) -> dict[str, Any]:
        """Return the standalone Draft 2020-12 JSON Schema for ``DeckDocument``."""
        return generate_deck_document_schema()

    @staticmethod
    def _write_media_blobs(blobs: list[MediaBlob], target_dir: Path) -> list[Path]:
        written: list[Path] = []
        for blob in blobs:
            safe_name = _safe_asset_filename(blob.filename)
            dest = target_dir / safe_name
            dest.write_bytes(blob.data)
            written.append(dest)
        return sorted(written)


__all__ = ["DeckService"]
