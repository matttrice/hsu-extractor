"""Architecture boundary tests: python-pptx isolation, JSON Schema integrity, and SDK exports."""

from __future__ import annotations

import ast
import json
import subprocess
import sys
from pathlib import Path

import pytest

from hsu_extractor.formats.schema import (
    DECK_DOCUMENT_SCHEMA_ID,
    JSON_SCHEMA_DRAFT_2020_12,
    generate_deck_document_schema,
)

REPO_ROOT = Path(__file__).resolve().parents[2]
SRC_ROOT = REPO_ROOT / "src" / "hsu_extractor"
SCHEMA_FILE = REPO_ROOT / "schemas" / "deck-document.schema.json"

# Only these two modules in the entire package may import or interact with python-pptx.
ALLOWED_PPTX_IMPORTERS = frozenset(
    {
        "pptx/adapter.py",
        "pptx/reader.py",
    }
)

PURE_OOXML_MODULES = (
    "pptx/namespaces.py",
    "pptx/archive.py",
    "pptx/theme.py",
    "pptx/geometry.py",
    "pptx/paths.py",
    "pptx/text.py",
    "pptx/scripture.py",
    "pptx/tables.py",
    "pptx/pictures.py",
    "pptx/links.py",
    "pptx/animations.py",
    "pptx/writer.py",
)


def _find_pptx_imports(py_file: Path) -> list[str]:
    """Return any `import pptx` or `from pptx...` statements found in a Python source file."""
    tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
    found: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                if alias.name == "pptx" or alias.name.startswith("pptx."):
                    found.append(f"import {alias.name} (line {node.lineno})")
        elif (
            isinstance(node, ast.ImportFrom)
            and node.module
            and (node.module == "pptx" or node.module.startswith("pptx."))
        ):
            found.append(f"from {node.module} import ... (line {node.lineno})")
    return found


def test_pure_ooxml_modules_exist_and_have_zero_pptx_imports() -> None:
    """Every pure OOXML parser module must exist and contain zero `import pptx` statements."""
    for rel_path in PURE_OOXML_MODULES:
        full_path = SRC_ROOT / rel_path
        assert full_path.is_file(), f"Expected pure OOXML module missing: {full_path}"
        violations = _find_pptx_imports(full_path)
        assert not violations, f"Forbidden python-pptx import in {rel_path}: {violations}"


def test_only_quarantined_adapter_and_reader_may_import_pptx() -> None:
    """Only pptx/adapter.py and pptx/reader.py in src/hsu_extractor may import python-pptx."""
    checked = 0
    for py_file in sorted(SRC_ROOT.rglob("*.py")):
        rel = py_file.relative_to(SRC_ROOT).as_posix()
        checked += 1
        if rel in ALLOWED_PPTX_IMPORTERS:
            continue
        violations = _find_pptx_imports(py_file)
        assert not violations, (
            f"Architecture boundary violation: {rel} imports python-pptx ({violations}). "
            f"Only {sorted(ALLOWED_PPTX_IMPORTERS)} may touch python-pptx."
        )
    assert checked >= 25


def test_standalone_deck_document_schema_is_current_and_binary_free() -> None:
    """Committed schemas/deck-document.schema.json matches generator, Draft 2020-12, zero binary."""
    assert SCHEMA_FILE.is_file(), f"Committed JSON Schema missing: {SCHEMA_FILE}"
    on_disk = json.loads(SCHEMA_FILE.read_text(encoding="utf-8"))
    generated = generate_deck_document_schema()

    assert on_disk == generated, (
        "schemas/deck-document.schema.json is out of sync with generate_deck_document_schema(). "
        "Regenerate with `uv run hsu schema --output schemas/deck-document.schema.json`."
    )
    assert on_disk["$schema"] == JSON_SCHEMA_DRAFT_2020_12
    assert on_disk["$id"] == DECK_DOCUMENT_SCHEMA_ID

    serialized = json.dumps(on_disk)
    assert '"format": "binary"' not in serialized
    assert '"contentEncoding": "base64"' not in serialized
    assert "MediaBlob" not in serialized


def test_public_sdk_exports_and_lazy_reader_resolution() -> None:
    """Top-level hsu_extractor exports all SDK symbols without eagerly importing python-pptx."""
    import hsu_extractor

    expected_exports = {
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
        "SlideBackground",
        "SlideExtractor",
        "SlideNode",
        "extract_pptx",
        "generate_deck_document_schema",
        "serialize_mbs_json",
        "validate_deck_document",
        "write_deck_document_schema",
        "write_mbs_json",
    }
    assert expected_exports.issubset(set(hsu_extractor.__all__))

    # Importing the top-level package must stay completely free of python-pptx.
    code = (
        "import sys, hsu_extractor; "
        "assert 'pptx' not in sys.modules; "
        "assert 'hsu_extractor.pptx.reader' not in sys.modules; "
        "assert callable(hsu_extractor.extract_pptx)"
    )
    proc = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, check=False)
    assert proc.returncode == 0, proc.stderr

    # Lazy attributes resolve cleanly on demand, and unknown names raise AttributeError.
    assert hsu_extractor.PptxDeckReader.__name__ == "PptxDeckReader"
    assert hsu_extractor.SlideExtractor.__name__ == "SlideExtractor"
    with pytest.raises(AttributeError):
        _ = hsu_extractor.nonexistent_symbol_xyz  # type: ignore[attr-defined]
