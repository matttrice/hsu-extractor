# hsu-extractor

Typed Python 3.12+ PowerPoint (`.pptx`) extraction engine, JSON Schema contract, CLI, and optional FastAPI service for [Master Bible Study (MBS)](https://github.com/matttrice/mbs).

## Capabilities

- **Canonical 960×540 Coordinates**: Scales all layout boxes, connector endpoints, cubic-bezier and preset arc paths, preset block arrow geometry, motion path deltas, and table grids uniformly onto MBS's fixed 960×540 canvas.
- **Unified Typography**: Converts PowerPoint font sizes from points to canvas-scaled CSS pixels (`pt × (96 / 72) × scale_factor`), emits explicit display font names such as `Arial Black`, preserves mixed-style per-paragraph and per-run formatting via `paragraphs`, deduplicates whole-block bold markup, and sets `font.wrap: true` whenever inline HTML flow markup is present.
- **Animation & Timing Fidelity**: Preserves click/with/after sequencing, `afterGroup` delay accumulation, entrance presets and durations, inline `kind: "exit"` events referencing targets by `shape_id` and `shape_name`, `p:animMotion` deltas, and animated group child expansion sharing a sequence slot.
- **Scripture & Overlay Hints**: Flags scripture blocks (`is_scripture: true`), strips block-level `font_size`/`bold`, extracts titles and translation versions, and derives stacked highlight-overlay `PenSpan` hints.
- **Authoritative Hidden-Slide Partition**: Routes visible slides (`show != "0"`) to `slides[]`, hidden slides (`show="0"`) to `linked_slides{}`, and `p:custShow` definitions to `custom_shows{}`.
- **Interactive 960×540 HTML Preview**: Generates self-contained, offline HTML5/SVG previews (`hsu preview` and `POST /v1/preview`) with embedded base64 media, visible and linked slide navigation, clickable custom-show/slide links with history back-navigation, click-step scrubbing, `motion_path` transitions, `ExitEvent.shape_id` hiding, and bounding-box/link/scripture inspection toggles.
- **Pure-OOXML PPTX Export & Roundtrip**: Generates standard 16:9 widescreen (`13.333″ × 7.5″`, `12_192_000 × 6_858_000` EMU) `.pptx` archives from any schema-valid `DeckDocument` IR JSON and media assets via `PptxDeckWriter`, `DeckService`, `hsu export`, `hsu roundtrip`, `POST /v1/export`, and `POST /v1/export/bundle`.
- **Language-Agnostic IR & JSON Schema**: Produces a Pydantic v2 `DeckDocument` IR validated against the standalone Draft 2020-12 JSON Schema at [`schemas/deck-document.schema.json`](schemas/deck-document.schema.json), with binary media blobs separated from JSON metadata.
- **Optional HTTP Service**: Provides `/healthz`, `/v1/schema/deck-document`, `/v1/extract`, `/v1/preview`, `/v1/export`, and `/v1/export/bundle` endpoints via FastAPI and Uvicorn.

## Installation

`hsu-extractor` is managed with [`uv`](https://docs.astral.sh/uv/) and requires Python 3.12+.

```bash
# Core package and CLI
uv sync

# Include optional FastAPI/Uvicorn HTTP service dependencies
uv sync --extra service

# Full development environment (tests, coverage, ruff, pyright, service extra)
uv sync --all-extras --dev
```

## CLI Usage

The package installs the `hsu` and `hsu-extractor` commands, and the root `extractor.py` entry point delegates to the same CLI.

```bash
# Interactive deck picker (discovers ../hsu-pptx or ../pptx, or HSU_PPTX_DIR)
uv run hsu extract

# Extract a single deck to extracted/{deck_name}/
uv run hsu extract ../hsu-pptx/14-Exodus.pptx

# Extract both MBS JSON (.json) and DeckDocument IR (.ir.json)
uv run hsu extract ../hsu-pptx/14-Exodus.pptx --format both --output-dir extracted

# Extract every non-lock .pptx deck in the default corpus directory
uv run hsu extract --all

# Extract embedded media files only
uv run hsu extract-images ../hsu-pptx/14-Exodus.pptx --output-dir ./images

# Export a validated DeckDocument IR JSON file (and auto-discovered media assets) to .pptx
uv run hsu export extracted/14-Exodus/14-Exodus.ir.json
uv run hsu export birthrights.ir.json --assets-dir ./assets --output birthrights.pptx
uv run hsu export birthrights.ir.json --width-in 13.333333 --height-in 7.5

# Extract a .pptx deck to DeckDocument IR and export it back to .pptx (with optional preview)
uv run hsu roundtrip ../hsu-pptx/14-Exodus.pptx --output 14-Exodus-roundtrip.pptx
uv run hsu roundtrip ../hsu-pptx/14-Exodus.pptx --preview-output .tmp/previews/14-Exodus-rt.html

# Render a self-contained 960x540 interactive HTML preview
uv run hsu preview ../hsu-pptx/14-Exodus.pptx --open
uv run hsu preview ../hsu-pptx/14-Exodus.pptx --slide 1 --step 5 --output preview.html
uv run hsu preview ../hsu-pptx/14-Exodus.pptx --no-linked

# Print or export the standalone Draft 2020-12 DeckDocument JSON Schema
uv run hsu schema
uv run hsu schema --output schemas/deck-document.schema.json

# Verify extraction and IR schema compliance across a PPTX corpus directory
uv run hsu verify-parity --corpus-dir ../hsu-pptx

# Start the optional FastAPI HTTP service
uv run hsu serve --host 127.0.0.1 --port 8000

# Root script compatibility entry point
uv run python extractor.py ../hsu-pptx/14-Exodus.pptx
```

## Output Layout

Each extracted deck writes its JSON payload and media assets under `extracted/{deck_name}/`:

```text
hsu-extractor/
├── extractor.py
├── schemas/
│   └── deck-document.schema.json
├── src/hsu_extractor/
├── extracted/
│   ├── 09-The_Promises/
│   │   ├── 09-The_Promises.json
│   │   ├── image1.jpg
│   │   └── ...
│   └── ...
└── tests/
```

## Python SDK

```python
from pathlib import Path
from hsu_extractor import (
    DeckService,
    ExportOptions,
    export_pptx,
    extract_pptx,
    load_media_blobs_from_dir,
    serialize_mbs_json,
)

# Direct extraction from a path, bytes, or BinaryIO stream
result = extract_pptx(Path("../hsu-pptx/14-Exodus.pptx"))
mbs_payload = serialize_mbs_json(result.document)

# Direct export from a DeckDocument IR JSON file or model to 16:9 widescreen .pptx
export_result = export_pptx(
    Path("birthrights.ir.json"),
    Path("birthrights.pptx"),
    assets_dir=Path("assets"),
    options=ExportOptions(),
)

# Service orchestration
service = DeckService()
result, json_path = service.extract_to_directory(
    Path("../hsu-pptx/14-Exodus.pptx"),
    Path("extracted/14-Exodus"),
    write_mbs=True,
    write_ir=True,
)
_, preview_path = service.preview_to_file(
    Path("../hsu-pptx/14-Exodus.pptx"),
    Path(".tmp/previews/14-Exodus-preview.html"),
)
_, roundtrip_export = service.roundtrip(Path("../hsu-pptx/14-Exodus.pptx"))
```

## HTTP Service Endpoints

Start the server with `uv run hsu serve --host 127.0.0.1 --port 8000`:

| Method & Path | Input | Output |
| --- | --- | --- |
| `GET /healthz` | — | JSON liveness status and `schema_version` |
| `GET /v1/schema/deck-document` | — | Standalone Draft 2020-12 `DeckDocument` JSON Schema |
| `POST /v1/extract` | Multipart `file` (`.pptx`), query `format=mbs_json\|ir` | JSON payload with `document`, `assets` metadata, and `diagnostics` |
| `POST /v1/preview` | Multipart `file` (`.pptx`), optional `slide`, `step`, `include_linked` | Self-contained 960×540 interactive HTML preview |
| `POST /v1/export` | JSON `DeckDocument` body | `.pptx` binary with `Content-Disposition` and `X-HSU-Diagnostics-Count` headers |
| `POST /v1/export/bundle` | Multipart `document` (`.ir.json`) + optional `assets` image uploads | `.pptx` binary with embedded uploaded assets and `X-HSU-Diagnostics-Count` header |

## MBS Conversion & Export Workflows

### PowerPoint → MBS

1. Set the PowerPoint slide size to 16:9 Widescreen (`Design -> Slide Size -> Widescreen`).
2. Mark every non-top-level drill/linked slide as **Hidden** in PowerPoint (`slides[]` holds visible slides; `linked_slides{}` holds hidden slides).
3. Run `uv run hsu extract <deck.pptx>` to emit `extracted/{deck_name}/{deck_name}.json` and embedded media assets.
4. Run `uv run hsu preview <deck.pptx> --open` to visually inspect the 960×540 canvas layout, animation steps, and drill links.
5. Copy any extracted images from `extracted/{deck_name}/` into `../mbs/static/images/{lesson}/` and convert the deck using the `mbs` `create-lesson` skill.

### MBS → PowerPoint

1. Export an evaluated `DeckDocument` IR JSON bundle and `assets/` directory from MBS (`npm run deck:export -- <lesson-id>`).
2. Convert the IR bundle to a 16:9 widescreen `.pptx` archive with `uv run hsu export <lesson-id>.ir.json --assets-dir <dir>/assets --output <lesson-id>.pptx`, or submit it to `POST /v1/export/bundle`.

## Development & Verification

```bash
uv run ruff check
uv run pyright
uv run pytest --cov=hsu_extractor --cov-report=term-missing
```

## License

This project is licensed under the Creative Commons Attribution 4.0 International License (CC-BY 4.0). See the [LICENSE](LICENSE) file for complete details.
