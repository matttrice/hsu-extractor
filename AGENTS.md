# hsu-extractor (PowerPoint → MBS Deck Extraction & Conversion Engine)

Typed, `uv`-managed Python 3.12+ package (`src/hsu_extractor/`) that parses PowerPoint (`.pptx`) presentations into a language-agnostic `DeckDocument` IR, MBS Extractor JSON, and extracted media assets for the sibling [MBS](../mbs/) SvelteKit presentation system, alongside an optional FastAPI HTTP service.

## Architecture & Module Map

```text
PPTX (Path | bytes | BinaryIO)
  → PptxArchive (pure lxml) + PptxPresentationAdapter (quarantined python-pptx)
  → SlideExtractor / PptxDeckReader (unified visible + hidden slide pipeline)
  → DeckDocument IR (schemas/deck-document.schema.json)
  → formats/mbs_json.py → MBS JSON + MediaBlob assets
```

| Module / Path | Purpose |
| --- | --- |
| `src/hsu_extractor/domain/` | JSON-serializable Pydantic v2 IR (`DeckDocument`, `SlideNode`, `SlideBackground`, `ShapeElement`, `PictureElement`, `TableElement`, `ExitEvent`, `ScriptureMeta`, `PenSpan`, `AssetRef`, `MediaBlob`, `Diagnostic`) |
| `src/hsu_extractor/pptx/` | Pure `lxml` OOXML parsers (`namespaces.py`, `archive.py`, `theme.py`, `geometry.py`, `paths.py`, `text.py`, `scripture.py`, `tables.py`, `pictures.py`, `links.py`, `animations.py`), quarantined `python-pptx` `adapter.py`, unified `reader.py`, and `writer.py` protocol |
| `src/hsu_extractor/formats/` | `mbs_json.py` serializer, `mbs_theme.py` bidirectional MBS `theme.css` token registry, `preview.py` self-contained 960×540 HTML/SVG preview renderer, and `schema.py` Draft 2020-12 JSON Schema generator/validator |
| `src/hsu_extractor/service/` | `ports.py` (`DeckReader`/`DeckWriter` protocols), `engine.py` (`DeckService`), and optional FastAPI `http.py` (`/healthz`, `/v1/schema/deck-document`, `/v1/extract`, `/v1/preview`, `/v1/export`) |
| `src/hsu_extractor/cli/app.py` | Typer/Rich CLI (`hsu`, `hsu-extractor`, and root `extractor.py` shim) |
| `schemas/deck-document.schema.json` | Committed standalone Draft 2020-12 JSON Schema for `DeckDocument` |
| `tests/fixtures/golden/` | Portable synthetic `.pptx` + `.mbs.json` + `.ir.json` golden conformance pairs |

## Core Project Invariants

1. **960×540 Pre-Scaled Coordinates**: All emitted `layout` (`x`, `y`, `width`, `height`), `line_endpoints`, `arc_path`, `motion_path`, and `table` column/row dimensions are pre-scaled from source slide dimensions (`source_dimensions` × `scale_factor`) to MBS's fixed 960×540 canvas (16:9). Font sizes use unified `pt × (96 / 72) × scale_factor` scaling across shapes, XML fallbacks, and table cells.
2. **Authoritative Hidden-Slide Partition**:
   - Hidden PowerPoint slides (`show="0"`) → `linked_slides{}` (drill / custom-show content).
   - Non-hidden slides → `slides[]` (top-level main presentation).
   - Both visible and hidden slides run through the unified `SlideExtractor` pipeline. Downstream conversion preserves this partition verbatim without reclassifying slides via hyperlink inference.
3. **Strict `python-pptx` Isolation**: Only `src/hsu_extractor/pptx/adapter.py` and `src/hsu_extractor/pptx/reader.py` may touch `python-pptx`. Every pure OOXML module (`namespaces.py`, `archive.py`, `theme.py`, `geometry.py`, `paths.py`, `text.py`, `scripture.py`, `tables.py`, `pictures.py`, `links.py`, `animations.py`, `writer.py`) plus `domain/`, `formats/`, `service/`, and `cli/` remain 100% free of `import pptx` (enforced by `tests/unit/test_architecture_boundaries.py`).
4. **Language-Agnostic JSON IR**: `DeckDocument` contains strictly JSON-serializable metadata (zero raw `bytes` or `MediaBlob` fields; binary payloads travel separately in `ExtractResult.assets`). Keep `schemas/deck-document.schema.json` synchronized with `generate_deck_document_schema()`.
5. **MBS Is Authoritative for Svelte Output**: Whenever Svelte component usage, styling, arrow selection, or animation conventions are specified in the sibling `mbs` repo, `mbs` rules are the semantic source of truth (`Arc` with `arrow` as default arrow, semantic CSS variables from `theme.css`, `animate="draw"` on arrows/arcs, `<Pen>` for highlight overlays, bundled Arimo font).
6. **Output Layout**: Each extracted deck writes its JSON and extracted media to `extracted/{deck_name}/` (with `images_folder` recording the subfolder name).

## Essential Commands

```bash
# Sync dependencies (core + optional service extra + dev tools)
uv sync --all-extras --dev

# Extract decks via CLI or root shim
uv run hsu extract                         # Interactive picker (../hsu-pptx or ../pptx)
uv run hsu extract ../hsu-pptx/14-Exodus.pptx
uv run hsu extract-images ../hsu-pptx/14-Exodus.pptx
uv run hsu preview ../hsu-pptx/14-Exodus.pptx --open
uv run hsu schema --output schemas/deck-document.schema.json
uv run hsu verify-parity --corpus-dir ../hsu-pptx
uv run hsu serve --host 127.0.0.1 --port 8000
uv run python extractor.py ../hsu-pptx/14-Exodus.pptx

# Quality gates
uv run ruff check
uv run pyright
uv run pytest --cov=hsu_extractor --cov-report=term-missing
```

## Detailed Rules & Procedures

- Python package architecture & extraction invariants: `.agents/rules/extractor-python.md`
- Extracted JSON & IR schema reference: `.agents/rules/json-schema.md`
- MBS-aligned conversion semantics: `.agents/rules/mbs-conversion-alignment.md`
- End-to-end PPTX extraction & MBS handoff workflow: `.agents/skills/extract-pptx-for-mbs/SKILL.md`
