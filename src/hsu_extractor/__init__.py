"""Typed PowerPoint and MBS presentation deck extraction and conversion package."""

from hsu_extractor.domain import (
    AssetRef,
    DeckDocument,
    Diagnostic,
    MediaBlob,
    SlideBackground,
    SlideNode,
)
from hsu_extractor.service.ports import (
    DeckReader,
    DeckWriter,
    ExportRequest,
    ExportResult,
    ExtractRequest,
    ExtractResult,
)

__version__ = "0.2.0"

__all__ = [
    "AssetRef",
    "DeckDocument",
    "DeckReader",
    "DeckWriter",
    "Diagnostic",
    "ExportRequest",
    "ExportResult",
    "ExtractRequest",
    "ExtractResult",
    "MediaBlob",
    "SlideBackground",
    "SlideNode",
    "__version__",
]
