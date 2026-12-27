"""Service-layer protocols and request/result envelopes for deck reading and export."""

from __future__ import annotations

from pathlib import Path
from typing import BinaryIO, Protocol, runtime_checkable

from pydantic import BaseModel, ConfigDict, Field

from hsu_extractor.domain.assets import MediaBlob
from hsu_extractor.domain.diagnostics import Diagnostic
from hsu_extractor.domain.document import DeckDocument

PptxSource = Path | str | bytes | BinaryIO

DEFAULT_EXPORT_SLIDE_WIDTH_EMU = 12_192_000  # 13.333... in (16:9 widescreen)
DEFAULT_EXPORT_SLIDE_HEIGHT_EMU = 6_858_000  # 7.5 in


class ExtractOptions(BaseModel):
    """Configuration flags governing a single PPTX extraction job."""

    include_assets: bool = True
    include_mbs_hints: bool = True
    images_folder: str | None = None


class ExtractRequest(BaseModel):
    """Input envelope for reading a PPTX deck from disk or an in-memory stream."""

    model_config = ConfigDict(arbitrary_types_allowed=True)

    source: PptxSource
    file_name: str | None = None
    options: ExtractOptions = Field(default_factory=ExtractOptions)


class ExtractResult(BaseModel):
    """Output envelope pairing the serializable DeckDocument IR with binary MediaBlob payloads."""

    document: DeckDocument
    assets: list[MediaBlob] = Field(default_factory=list)


class ExportOptions(BaseModel):
    """Configuration flags governing PPTX generation from an evaluated DeckDocument."""

    slide_width_emu: int = Field(default=DEFAULT_EXPORT_SLIDE_WIDTH_EMU, gt=0)
    slide_height_emu: int = Field(default=DEFAULT_EXPORT_SLIDE_HEIGHT_EMU, gt=0)
    embed_media: bool = True
    preserve_theme: bool = True
    embed_notes: bool = False


class ExportRequest(BaseModel):
    """Input envelope for generating a PPTX deck from an evaluated DeckDocument JSON payload."""

    document: DeckDocument
    assets: list[MediaBlob] = Field(default_factory=list)
    options: ExportOptions = Field(default_factory=ExportOptions)


class ExportResult(BaseModel):
    """Output envelope containing generated PPTX bytes and export diagnostics."""

    pptx_bytes: bytes
    file_name: str
    diagnostics: list[Diagnostic] = Field(default_factory=list)


@runtime_checkable
class DeckReader(Protocol):
    """Port interface for converting an input deck archive into a DeckDocument IR."""

    def read(self, request: ExtractRequest) -> ExtractResult:
        """Read a presentation source and return a DeckDocument IR with extracted media."""
        ...


@runtime_checkable
class DeckWriter(Protocol):
    """Port interface for generating a PPTX binary from a validated DeckDocument IR."""

    def write(self, request: ExportRequest) -> ExportResult:
        """Serialize a validated DeckDocument IR and media assets into a PPTX package."""
        ...
