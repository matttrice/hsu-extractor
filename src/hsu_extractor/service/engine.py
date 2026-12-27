"""DeckService orchestrating PPTX extraction, media loading, schema lookup, and PPTX export."""

from __future__ import annotations

import hashlib
import importlib
import io
import mimetypes
import sys
from collections.abc import Callable, Sequence
from pathlib import Path
from typing import Any

from PIL import Image

from hsu_extractor.domain.assets import AssetRef, MediaBlob
from hsu_extractor.domain.document import DeckDocument
from hsu_extractor.domain.elements import PictureElement
from hsu_extractor.formats.mbs_json import serialize_mbs_json, write_mbs_json
from hsu_extractor.formats.preview import render_deck_preview_html, write_deck_preview_html
from hsu_extractor.formats.schema import generate_deck_document_schema, validate_deck_document
from hsu_extractor.pptx.archive import PptxArchive
from hsu_extractor.pptx.writer import PptxDeckWriter
from hsu_extractor.service.ports import (
    DeckReader,
    DeckWriter,
    ExportOptions,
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


def _inspect_image_dimensions(data: bytes) -> tuple[int | None, int | None]:
    """Return raster ``(width, height)`` when readable by Pillow, or ``(None, None)``."""
    try:
        with Image.open(io.BytesIO(data)) as img:
            width, height = img.size
            return int(width), int(height)
    except Exception:
        return None, None


def _safe_relative_candidate(base_dir: Path, rel_path: str) -> Path | None:
    """Resolve ``rel_path`` strictly inside ``base_dir``, rejecting traversal or absolute paths."""
    cleaned = rel_path.strip().replace("\\", "/")
    if not cleaned:
        return None
    rel = Path(cleaned)
    if rel.is_absolute() or ".." in rel.parts:
        return None
    resolved_base = base_dir.resolve()
    candidate = (resolved_base / rel).resolve()
    if not candidate.is_relative_to(resolved_base):
        return None
    return candidate


def _collect_referenced_assets(document: DeckDocument) -> list[tuple[str, AssetRef, list[str]]]:
    """Collect deduplicated ``(safe_filename, AssetRef, extra_rel_paths)`` from ``document``."""
    ordered: dict[str, tuple[AssetRef, list[str]]] = {}

    def _add_ref(ref: AssetRef, raw_hint: str | None = None) -> None:
        safe_name = _safe_asset_filename(ref.filename)
        if safe_name not in ordered:
            extras: list[str] = []
            if ref.media_path:
                extras.append(ref.media_path)
                if ref.media_path.startswith("ppt/"):
                    extras.append(ref.media_path.removeprefix("ppt/"))
            if raw_hint and raw_hint != safe_name and raw_hint not in extras:
                extras.append(raw_hint)
            if ref.filename != safe_name and ref.filename not in extras:
                extras.append(ref.filename)
            ordered[safe_name] = (ref, extras)
        elif raw_hint and raw_hint != safe_name and raw_hint not in ordered[safe_name][1]:
            ordered[safe_name][1].append(raw_hint)

    def _add_filename(raw_name: str | None) -> None:
        if not raw_name or not raw_name.strip():
            return
        safe_name = _safe_asset_filename(raw_name)
        if safe_name not in ordered:
            mime_type, _ = mimetypes.guess_type(safe_name)
            ref = AssetRef(
                id=safe_name,
                filename=safe_name,
                media_path=f"media/{safe_name}",
                mime_type=mime_type,
            )
            extras = [ref.media_path]
            if raw_name != safe_name:
                extras.append(raw_name)
            ordered[safe_name] = (ref, extras)
        elif raw_name != safe_name and raw_name not in ordered[safe_name][1]:
            ordered[safe_name][1].append(raw_name)

    for ref in document.assets:
        _add_ref(ref)

    all_slides = list(document.slides) + [
        document.linked_slides[key]
        for key in sorted(
            document.linked_slides.keys(),
            key=lambda k: (int(k) if k.isdigit() else sys.maxsize, k),
        )
    ]
    for slide in all_slides:
        if slide.background is not None:
            if slide.background.image_ref is not None:
                _add_ref(slide.background.image_ref, raw_hint=slide.background.image)
            elif slide.background.image:
                _add_filename(slide.background.image)
            for bg_el in slide.background.elements:
                if isinstance(bg_el, PictureElement):
                    if bg_el.asset_ref is not None:
                        _add_ref(bg_el.asset_ref, raw_hint=bg_el.image)
                    if bg_el.image:
                        _add_filename(bg_el.image)
        for element in (*slide.animation_sequence, *slide.static_content):
            if isinstance(element, PictureElement):
                if element.asset_ref is not None:
                    _add_ref(element.asset_ref, raw_hint=element.image)
                if element.image:
                    _add_filename(element.image)

    return [(safe_name, ref, extras) for safe_name, (ref, extras) in ordered.items()]


def load_media_blobs_from_dir(
    document: DeckDocument,
    assets_dir: Path | str,
) -> list[MediaBlob]:
    """Load referenced image files for ``document`` from ``assets_dir``.

    Checks ``assets_dir / filename`` and ``assets_dir / media_path`` for every asset declared
    in ``document.assets`` as well as any ``PictureElement.image`` and ``SlideBackground.image``
    filenames across visible and hidden slides, populating ``byte_size`` and ``sha256``.
    """
    base_dir = Path(assets_dir)
    if not base_dir.is_dir():
        return []

    blobs: list[MediaBlob] = []
    for safe_name, ref, extra_rel_paths in _collect_referenced_assets(document):
        found_path: Path | None = None
        for rel in (safe_name, *extra_rel_paths):
            candidate = _safe_relative_candidate(base_dir, rel)
            if candidate is not None and candidate.is_file():
                found_path = candidate
                break
        if found_path is None:
            continue

        data = found_path.read_bytes()
        digest = hashlib.sha256(data).hexdigest()
        mime_type = ref.mime_type or mimetypes.guess_type(safe_name)[0]
        width, height = ref.width, ref.height
        if width is None or height is None:
            detected_w, detected_h = _inspect_image_dimensions(data)
            width = width if width is not None else detected_w
            height = height if height is not None else detected_h

        updated_ref = ref.model_copy(
            update={
                "filename": safe_name,
                "media_path": ref.media_path or f"media/{safe_name}",
                "mime_type": mime_type,
                "byte_size": len(data),
                "sha256": digest,
                "width": width,
                "height": height,
            }
        )
        blobs.append(MediaBlob(ref=updated_ref, data=data))
    return blobs


def discover_assets_dir(document: DeckDocument, input_path: Path) -> Path | None:
    """Locate a sibling media assets directory next to a DeckDocument JSON file."""
    parent = input_path.parent
    candidates: list[Path] = [parent / "assets"]
    if document.images_folder:
        candidates.append(parent / document.images_folder)
    for candidate in candidates:
        if candidate.is_dir():
            return candidate
    if document.images_folder and parent.name == document.images_folder and parent.is_dir():
        return parent
    return None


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

    def _prepare_export_request(
        self,
        document: DeckDocument | dict[str, Any] | Path,
        *,
        assets: list[MediaBlob] | None = None,
        assets_dir: Path | str | None = None,
        options: ExportOptions | None = None,
    ) -> ExportRequest:
        source_path: Path | None = None
        if isinstance(document, Path):
            source_path = document
            doc = validate_deck_document(document.read_text(encoding="utf-8"))
        elif isinstance(document, dict):
            doc = validate_deck_document(document)
        else:
            doc = document

        resolved_options = options if options is not None else ExportOptions()

        if assets is not None:
            blobs = list(assets)
        elif not resolved_options.embed_media:
            blobs = []
        else:
            resolved_dir = Path(assets_dir) if assets_dir is not None else None
            if resolved_dir is None and source_path is not None:
                resolved_dir = discover_assets_dir(doc, source_path)
            blobs = (
                load_media_blobs_from_dir(doc, resolved_dir)
                if resolved_dir is not None
                else []
            )

        return ExportRequest(document=doc, assets=blobs, options=resolved_options)

    def export_document(
        self,
        document: DeckDocument | dict[str, Any] | Path,
        *,
        assets: list[MediaBlob] | None = None,
        assets_dir: Path | str | None = None,
        options: ExportOptions | None = None,
    ) -> ExportResult:
        """Validate a DeckDocument model, dict, or JSON file, load media blobs, and export PPTX."""
        request = self._prepare_export_request(
            document,
            assets=assets,
            assets_dir=assets_dir,
            options=options,
        )
        return self.export(request)

    def export_to_file(
        self,
        document: DeckDocument | dict[str, Any] | Path,
        output_path: Path | str,
        *,
        assets: list[MediaBlob] | None = None,
        assets_dir: Path | str | None = None,
        options: ExportOptions | None = None,
    ) -> tuple[ExportResult, Path]:
        """Validate a DeckDocument, load media blobs, export PPTX bytes, and write to disk."""
        result = self.export_document(
            document,
            assets=assets,
            assets_dir=assets_dir,
            options=options,
        )
        target_path = Path(output_path)
        target_path.parent.mkdir(parents=True, exist_ok=True)
        target_path.write_bytes(result.pptx_bytes)
        return result, target_path

    def roundtrip(
        self,
        source: PptxSource,
        *,
        file_name: str | None = None,
        export_options: ExportOptions | None = None,
    ) -> tuple[ExtractResult, ExportResult]:
        """Extract a PPTX source into a ``DeckDocument`` IR and export it back to PPTX bytes."""
        extract_result = self.extract(source, file_name=file_name)
        export_request = ExportRequest(
            document=extract_result.document,
            assets=extract_result.assets,
            options=export_options if export_options is not None else ExportOptions(),
        )
        export_result = self.export(export_request)
        return extract_result, export_result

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


__all__ = ["DeckService", "discover_assets_dir", "load_media_blobs_from_dir"]
