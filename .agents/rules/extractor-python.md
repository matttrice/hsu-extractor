---
trigger: glob
globs: "**/src/hsu_extractor/**/*.py, **/extractor.py, **/tests/**/*.py"
description: Architecture boundaries, extraction contracts, and JSON/IR invariants when editing the hsu_extractor package or tests.
---

# Extractor Python Invariants

When modifying `src/hsu_extractor/` or `extractor.py`, uphold the package architecture boundaries and the JSON/IR contract expected by MBS:

## Module & Portability Boundaries

- **Quarantined `python-pptx`**: Only `src/hsu_extractor/pptx/adapter.py` and `src/hsu_extractor/pptx/reader.py` may import or touch `python-pptx`. All pure OOXML modules (`namespaces.py`, `archive.py`, `theme.py`, `geometry.py`, `paths.py`, `text.py`, `scripture.py`, `tables.py`, `pictures.py`, `links.py`, `animations.py`, `writer.py`, `ooxml_write/`), plus `domain/`, `formats/`, `service/`, and `cli/`, must stay 100% free of `import pptx`.
- **Lazy Reader Loading**: Importing `hsu_extractor`, `formats`, `service`, or `cli` must not eagerly import `hsu_extractor.pptx.reader` or `python-pptx`.
- **Binary-Free JSON IR & Self-Contained Previews**: `DeckDocument` and all nested `domain/` models serialize cleanly to JSON without raw `bytes` or `MediaBlob` fields. Keep `schemas/deck-document.schema.json` synchronized with `generate_deck_document_schema()` (Draft 2020-12). `formats/preview.py` is pure Python (zero `import pptx`) and embeds extracted media as base64 `data:` URIs strictly inside the generated HTML preview without mutating `DeckDocument`.
- **PPTX Export & Roundtrip Surface**: `PptxDeckWriter` consumes a validated `ExportRequest` (`DeckDocument`, `list[MediaBlob]`, and `ExportOptions` defaulting to standard 16:9 widescreen `12_192_000 × 6_858_000` EMU) and emits standards-compliant `.pptx` archives via pure `lxml`. `DeckService` exposes `export()`, `export_document()`, `export_to_file()`, `roundtrip()`, and `load_media_blobs_from_dir()`; the CLI exposes `hsu export` and `hsu roundtrip`; the FastAPI service exposes `POST /v1/export` (JSON body) and `POST /v1/export/bundle` (multipart `document` + optional `assets`), returning `.pptx` bytes with `Content-Disposition` and `X-HSU-Diagnostics-Count` headers.
- **Compatibility Shim**: Root `extractor.py` remains a minimal shim delegating to `hsu_extractor.cli.app:main`.

## Top-Level Metadata & Slide Partition

- Emit: `file_path` (home-relative `~/...` for file-backed decks, omitted for byte streams), `file_name`, `images_folder`, `total_slides`, `total_custom_shows`, `total_linked_slides`, `source_dimensions` (`width`, `height`), `target_canvas` (`960 × 540`), `scale_factor`, `theme_colors`, `custom_shows`, `linked_slides`, and `slides`.
- Classify slides strictly by PowerPoint hidden status (`p:sld@show="0"`): hidden → `linked_slides{}` (keyed by string slide number), non-hidden → `slides[]`.
- Extract both visible and hidden slides through the unified `SlideExtractor` pipeline (`src/hsu_extractor/pptx/reader.py`).
- `custom_shows` stores metadata only (`name`, `id`, `slide_numbers` referencing `linked_slides`).
- Resolve slide hyperlinks (`type: "customshow"` with `id`/`name`/`return_here`, `type: "slide"` with `slide_number`, `type: "action"`, and optional external `type: "url"`), including links on pictures and chained links inside `linked_slides`.

## Geometry, Typography, Animations & Domain Elements

- **Coordinates & Group Affine Transforms**: Scale all geometry (`layout`, `line_endpoints`, `arc_path`, `motion_path`, `table.col_widths`, `table.row_heights`) to 960×540 canvas pixels via `pptx/geometry.py`, applying composed `p:grpSp` affine transforms consistently across shapes, connectors, pictures, and tables.
- **Line Endpoints, Arcs & Block Arrows**:
  - Compute `line_endpoints` (`from`, `to`) from OOXML `(0,0) → (w,h)` respecting `flipH`, `flipV`, and `rotation` on `line`/`straightConnector1` shapes.
  - Compute cubic-bezier `arc_path` (`from`, `to`, `curve`, optional `shift`) from exact sampled sagitta (`2 × sagitta`), and extract geometry for preset `prst="arc"` shapes (`large_arc`, `rx`, `ry`), `curvedConnector3`, and preset straight/curved block arrows.
  - Omit `arc_path` on closed filled freeform silhouettes (expose `svg_path` instead), and never emit an unscaled `path: {start, end}` key.
- **Typography & Wrap**:
  - Scale all font sizes consistently via `pt × (96 / 72) × scale_factor` across adapted shapes, XML fallback shapes, and table cells.
  - Emit `font_name` for explicit non-default display fonts (e.g. `Arial Black`) while omitting default slide/theme fonts (`Arial`, `Helvetica`, `+mj-*`, `+mn-*`).
  - Omit `font` completely on shapes and table cells without text.
  - Deduplicate redundant whole-block `<strong>...</strong>` when block-level `font.bold` is `true` on non-scripture elements, preserving partial `<strong>` runs.
  - Emit structured `paragraphs` (`[{ align?, runs: [{ text, font_size?, font_name?, bold?, italic?, underline?, superscript?, subscript?, color? }] }]`) on shapes with mixed run or paragraph formatting so downstream renderers and `formats/preview.py` preserve exact per-run styles.
  - Set `font.wrap: true` whenever extracted `text` contains inline HTML flow markup (`<br>`, `<em>`, `<strong>`, `<u>`, `<sup>`, `<sub>`).
- **Timing, Entrances, Exits & Motion Paths**:
  - Emit 1-indexed `sequence` (shared across children of an animated group), `timing` (`"click"`, `"with"`, `"after"`), `delay` (accumulating `afterGroup` delays in ms), and additive entrance metadata (`entrance_effect`, `entrance_preset_id`, `entrance_preset_subtype`, `entrance_duration`, `entrance_easing`).
  - Emit exit animations inline in `animation_sequence` as `kind: "exit"` referencing the target by `shape_id` and `shape_name`, with `exit_effect` mapped to MBS vocabulary (`fade`, `fly-*`, `wipe-*`, `scale`; unknown presets fall back to `fade` with a `Diagnostic`). Preview playback matches exits by `shape_id` first and falls back to `shape_name` when `shape_id` is absent.
  - Keep `layout` as the start position for `p:animMotion` and emit `motion_path: { dx, dy, duration, easing?, path_edit_mode? }` in 960×540 canvas pixels, recording `Diagnostic` warnings for non-relative edit modes or approximated curved/multi-segment paths.
- **Slide Metadata & Semantic Tokens**: Extract slide `title`, `background` (`p:bg`), and `transition` (`p:transition`), and attach optional MBS semantic color tokens (`fill_token`, `color_token`) via `formats/mbs_theme.py`.
- **Scripture & Overlays**: Set `is_scripture: true` on non-title, non-drill-link scripture blocks (external footnote URLs do not suppress scripture classification), strip block-level `font_size`/`bold`, and attach `scripture` metadata (`title`, `version`, `scale`, `overlay_hint`, `pens`).
- **Pictures & Tables**: Emit `shape_type: "picture"` with `image`, `asset_ref` (in IR), optional `description`, `line` (scheme colors resolved to hex), `group_id`, and `hyperlink`; emit `shape_type: "table"` with `table: { rows, cols, col_widths, row_heights, cells }`, full group transform scaling, resolved cell fills/borders, and merge flags (`col_span`, `row_span`, `h_merge`, `v_merge`).
- **Text Normalization**: Normalize Unicode quotes, dashes, ellipses, non-breaking spaces, and ASCII arrow sequences while preserving inline HTML tags (`<br>`, `<strong>`, `<em>`, `<u>`, `<sup>`, `<sub>`).
