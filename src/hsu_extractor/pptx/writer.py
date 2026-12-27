"""Pure lxml OOXML PPTX export writer consuming validated DeckDocument IR JSON."""

from __future__ import annotations

from pathlib import Path

from hsu_extractor.pptx.ooxml_write.package import build_pptx_package
from hsu_extractor.pptx.ooxml_write.text import (
    DEFAULT_SLIDE_HEIGHT_EMU,
    DEFAULT_SLIDE_WIDTH_EMU,
)
from hsu_extractor.service.ports import DeckWriter, ExportRequest, ExportResult


def _resolve_output_file_name(request: ExportRequest) -> str:
    """Derive a canonical ``.pptx`` filename from the DeckDocument metadata."""
    raw = (request.document.file_name or "").strip()
    if raw:
        lower = raw.lower()
        if lower.endswith(".pptx"):
            return Path(raw).name
        if lower.endswith(".ir.json"):
            stem = Path(raw).name[: -len(".ir.json")]
            if stem:
                return f"{stem}.pptx"
        stem = Path(raw).stem
        if stem:
            return f"{stem}.pptx"
    if request.document.deck_id:
        return f"{request.document.deck_id}.pptx"
    return "presentation.pptx"


class PptxDeckWriter:
    """Pure lxml DeckWriter generating 16:9 widescreen PPTX archives from DeckDocument IR."""

    def write(self, request: ExportRequest) -> ExportResult:
        """Serialize a validated DeckDocument IR and media assets into a PPTX package."""
        options = request.options
        slide_width_emu = int(
            getattr(options, "slide_width_emu", DEFAULT_SLIDE_WIDTH_EMU)
            or DEFAULT_SLIDE_WIDTH_EMU
        )
        slide_height_emu = int(
            getattr(options, "slide_height_emu", DEFAULT_SLIDE_HEIGHT_EMU)
            or DEFAULT_SLIDE_HEIGHT_EMU
        )
        preserve_theme = bool(getattr(options, "preserve_theme", True))
        embed_media = bool(getattr(options, "embed_media", True))

        pptx_bytes, diagnostics = build_pptx_package(
            request.document,
            request.assets if embed_media else (),
            slide_width_emu=slide_width_emu,
            slide_height_emu=slide_height_emu,
            preserve_theme=preserve_theme,
        )
        return ExportResult(
            pptx_bytes=pptx_bytes,
            file_name=_resolve_output_file_name(request),
            diagnostics=diagnostics,
        )


__all__ = ["DeckWriter", "PptxDeckWriter"]
