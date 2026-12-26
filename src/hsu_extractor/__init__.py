"""Typed PowerPoint and MBS presentation deck extraction and conversion package."""

from __future__ import annotations

import importlib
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
from hsu_extractor.service.engine import DeckService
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


def __getattr__(name: str) -> Any:
    """Lazily resolve PPTX reader exports so package import stays free of python-pptx."""
    if name in _LAZY_READER_EXPORTS:
        module = importlib.import_module("hsu_extractor.pptx.reader")
        return getattr(module, name)
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")


__all__ = [
    "AssetRef",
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
    "extract_pptx",
    "generate_deck_document_schema",
    "serialize_mbs_json",
    "validate_deck_document",
    "write_deck_document_schema",
    "write_mbs_json",
]
