"""Typed PowerPoint and MBS presentation deck extraction and conversion package."""

from __future__ import annotations

import importlib
from pathlib import Path
from typing import TYPE_CHECKING, Any

from hsu_extractor.domain import (
    AssetRef,
    DeckDocument,
    Diagnostic,
    MediaBlob,
    SlideBackground,
    SlideNode,
)
from hsu_extractor.formats import (
    generate_deck_document_schema,
    serialize_mbs_json,
    validate_deck_document,
    write_deck_document_schema,
    write_mbs_json,
)
from hsu_extractor.pptx.writer import PptxDeckWriter
from hsu_extractor.service.engine import DeckService, load_media_blobs_from_dir
from hsu_extractor.service.ports import (
    DEFAULT_EXPORT_SLIDE_HEIGHT_EMU,
    DEFAULT_EXPORT_SLIDE_WIDTH_EMU,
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

if TYPE_CHECKING:
    from hsu_extractor.pptx.reader import PptxDeckReader, SlideExtractor

__version__ = "0.2.0"

_LAZY_READER_EXPORTS = frozenset({"PptxDeckReader", "SlideExtractor"})


def extract_pptx(
    source: PptxSource,
    *,
    file_name: str | None = None,
    options: ExtractOptions | None = None,
) -> ExtractResult:
    """Extract a PPTX source into a canonical 960x540 ``DeckDocument`` IR and media blobs."""
    return DeckService().extract(source, file_name=file_name, options=options)


def export_pptx(
    document: DeckDocument | dict[str, Any] | Path,
    output_path: Path | str | None = None,
    *,
    assets: list[MediaBlob] | None = None,
    assets_dir: Path | str | None = None,
    options: ExportOptions | None = None,
    writer: DeckWriter | None = None,
) -> ExportResult:
    """Export an evaluated ``DeckDocument`` IR (and optional media assets) to PPTX.

    When ``output_path`` is provided, writes the resulting ``.pptx`` bytes to disk as well.
    """
    service = DeckService(writer=writer)
    if output_path is not None:
        result, _ = service.export_to_file(
            document,
            output_path,
            assets=assets,
            assets_dir=assets_dir,
            options=options,
        )
        return result
    return service.export_document(
        document,
        assets=assets,
        assets_dir=assets_dir,
        options=options,
    )


def __getattr__(name: str) -> Any:
    """Lazily resolve PPTX reader exports so package import stays free of python-pptx."""
    if name in _LAZY_READER_EXPORTS:
        module = importlib.import_module("hsu_extractor.pptx.reader")
        return getattr(module, name)
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")


__all__ = [
    "AssetRef",
    "DEFAULT_EXPORT_SLIDE_HEIGHT_EMU",
    "DEFAULT_EXPORT_SLIDE_WIDTH_EMU",
    "DeckDocument",
    "DeckReader",
    "DeckService",
    "DeckWriter",
    "Diagnostic",
    "ExportOptions",
    "ExportRequest",
    "ExportResult",
    "ExtractOptions",
    "ExtractRequest",
    "ExtractResult",
    "MediaBlob",
    "PptxDeckReader",
    "PptxDeckWriter",
    "PptxSource",
    "SlideBackground",
    "SlideExtractor",
    "SlideNode",
    "__version__",
    "export_pptx",
    "extract_pptx",
    "generate_deck_document_schema",
    "load_media_blobs_from_dir",
    "serialize_mbs_json",
    "validate_deck_document",
    "write_deck_document_schema",
    "write_mbs_json",
]
