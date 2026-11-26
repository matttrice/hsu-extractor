---
trigger: glob
globs: "**/extractor.py, **/extract_pptx_images.sh, **/*.py"
description: Extraction contract and JSON output invariants when editing extractor.py or related Python scripts.
---

# Extractor Python Invariants

When modifying `extractor.py` or helper scripts, preserve the JSON contract expected by MBS:

## Top-Level Metadata

Emit: `file_path`, `file_name`, `total_slides`, `total_custom_shows`, `total_linked_slides`, `source_dimensions` (`width`, `height`), `target_canvas` (`960 × 540`), `scale_factor`, `images_folder`, `custom_shows`, `linked_slides`, and `slides`.

## Slide Classification & Links

- Classify slides strictly by PowerPoint hidden status: hidden → `linked_slides` (keyed by string slide number), non-hidden → `slides[]`.
- `custom_shows` stores metadata only (`name`, `id`, `slide_numbers` referencing `linked_slides`).
- Resolve slide hyperlinks (`type: "customshow"` with `id`, or `type: "slide"` with `slide_number`) including chained hyperlinks inside `linked_slides`.

## Element & Animation Fields

- **Coordinates**: Scale all geometry (`layout`, `line_endpoints`, `arc_path`, `motion_path`, `table.col_widths`, `table.row_heights`) to 960×540 canvas pixels.
- **Line endpoints**: Pre-calculate `line_endpoints` (`from`, `to`) accounting for PowerPoint shape rotation so downstream consumers never recompute endpoints from `layout` + `rotation`.
- **Timing**: Emit `sequence` (1-indexed), `timing` (`"click"`, `"with"`, `"after"`), and `delay` (ms, for `"after"`). Non-animated shapes go in `static_content` with `"static": true`.
- **Exit effects**: Emit PowerPoint exit animations inline in `animation_sequence` as `kind: "exit"` referencing the existing shape by `shape_name`, with `timing`, optional `delay`, `exit_effect` mapped to MBS `exitAnimate` vocabulary (`fade`, `fly-*`, `wipe-*`, `scale`; unknown presets fall back to `fade` with a warning), plus raw `exit_preset_id` / `exit_preset_subtype`. Trailing exit-only clicks must occupy sequence slots so downstream `maxStep` includes them.
- **Motion paths (`p:animMotion`)**: Keep `layout` as the **start** position and emit `motion_path: { dx, dy, duration }` as forward deltas in 960×540 px (`duration` in ms, default `500`). Log a warning when normalizing `pathEditMode="fixed"` or reducing curved/multi-segment paths to endpoints.
- **Scripture detection (`is_scripture`)**: Set `"is_scripture": true` on scripture content and strip block-level `font_size` and `bold` so MBS `ScriptureBlock` controls typography while preserving inline run markup.
- **Pictures (`shape_type: "picture"`)**: Extract images into `extracted/{images_folder}/` and emit `image` (filename) and optional `description` (from PowerPoint `descr`).
- **Tables (`shape_type: "table"`)**: Emit `table: { rows, cols, col_widths, row_heights, cells }` where each cell carries optional `text`, `font`, `fill`, `borders` (`left`/`right`/`top`/`bottom`, scheme colors resolved to hex), `col_span`/`row_span`, and `h_merge`/`v_merge`.
- **Text normalization**: Normalize Unicode quotes, dashes, ellipses, non-breaking spaces, and ASCII arrow sequences while preserving inline HTML tags (`<br>`, `<strong>`, `<em>`, `<u>`, `<sup>`, `<sub>`).
