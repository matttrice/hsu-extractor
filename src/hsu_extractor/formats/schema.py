"""Standalone Draft 2020-12 JSON Schema generation and DeckDocument IR validation."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from hsu_extractor.domain.document import SCHEMA_VERSION, DeckDocument

JSON_SCHEMA_DRAFT_2020_12 = "https://json-schema.org/draft/2020-12/schema"
DECK_DOCUMENT_SCHEMA_ID = (
    f"https://github.com/matttrice/hsu-extractor/schemas/deck-document-v{SCHEMA_VERSION}.schema.json"
)


def _assert_no_binary_schema_nodes(node: Any, path: str = "$") -> None:
    """Ensure the generated JSON Schema contains no raw binary or MediaBlob definitions."""
    if isinstance(node, dict):
        if node.get("format") == "binary" or node.get("contentEncoding") == "base64":
            raise ValueError(f"Binary encoding leaked into DeckDocument JSON Schema at {path}")
        for key, value in node.items():
            if key == "MediaBlob":
                raise ValueError(f"MediaBlob model leaked into DeckDocument JSON Schema at {path}")
            _assert_no_binary_schema_nodes(value, f"{path}.{key}")
    elif isinstance(node, list):
        for idx, item in enumerate(node):
            _assert_no_binary_schema_nodes(item, f"{path}[{idx}]")


def generate_deck_document_schema() -> dict[str, Any]:
    """Generate a standalone Draft 2020-12 JSON Schema for ``DeckDocument``."""
    raw_schema = DeckDocument.model_json_schema()
    schema: dict[str, Any] = {
        "$schema": JSON_SCHEMA_DRAFT_2020_12,
        "$id": DECK_DOCUMENT_SCHEMA_ID,
        **raw_schema,
    }
    _assert_no_binary_schema_nodes(schema)
    return schema


def write_deck_document_schema(path: Path, *, indent: int = 2) -> Path:
    """Write the standalone Draft 2020-12 ``DeckDocument`` JSON Schema to disk."""
    schema = generate_deck_document_schema()
    path.parent.mkdir(parents=True, exist_ok=True)
    serialized = json.dumps(schema, indent=indent, ensure_ascii=False) + "\n"
    path.write_text(serialized, encoding="utf-8")
    return path


def validate_deck_document(payload: dict[str, Any] | str | bytes) -> DeckDocument:
    """Validate an evaluated ``DeckDocument`` JSON payload into a typed model."""
    if isinstance(payload, (str, bytes)):
        return DeckDocument.model_validate_json(payload)
    return DeckDocument.model_validate(payload)


__all__ = [
    "DECK_DOCUMENT_SCHEMA_ID",
    "JSON_SCHEMA_DRAFT_2020_12",
    "generate_deck_document_schema",
    "validate_deck_document",
    "write_deck_document_schema",
]
