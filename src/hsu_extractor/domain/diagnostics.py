"""Structured diagnostic events emitted during deck extraction and export."""

from __future__ import annotations

from typing import Literal

from pydantic import BaseModel

DiagnosticSeverity = Literal["info", "warning", "error"]


class Diagnostic(BaseModel):
    """Structured diagnostic message attached to a deck extraction or export result."""

    code: str
    severity: DiagnosticSeverity = "warning"
    slide_number: int | None = None
    shape_name: str | None = None
    shape_id: str | None = None
    message: str
