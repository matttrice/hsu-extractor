"""Phase 2 PPTX export writer contract consuming evaluated DeckDocument IR JSON."""

from __future__ import annotations

from hsu_extractor.service.ports import DeckWriter, ExportRequest, ExportResult


class PptxDeckWriter:
    """DeckWriter boundary for emitting PPTX archives from validated DeckDocument IR payloads.

    Consumes evaluated DeckDocument JSON produced by MBS (conforming to the standalone
    DeckDocument JSON Schema) together with binary MediaBlob assets. PPTX generation is
    scheduled for Phase 2; calling ``write()`` raises ``NotImplementedError``.
    """

    def write(self, request: ExportRequest) -> ExportResult:
        """Emit a PPTX package from a validated DeckDocument IR (Phase 2 stub)."""
        raise NotImplementedError(
            "PptxDeckWriter.write() is scheduled for Phase 2 and consumes evaluated "
            "DeckDocument JSON payloads."
        )


__all__ = ["DeckWriter", "PptxDeckWriter"]
