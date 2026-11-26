---
trigger: glob
globs: "**/extracted/**/*.json"
description: Structure reference for hsu-extractor JSON files (slides, linked_slides, custom_shows, animation_sequence, exit effects, motion paths, pictures, and tables).
---

# Extracted JSON Schema Reference

## Top-Level Object

```jsonc
{
  "file_path": "/path/to/presentation.pptx",
  "file_name": "presentation.pptx",
  "total_slides": 6,
  "total_custom_shows": 15,
  "total_linked_slides": 15,
  "source_dimensions": { "width": 1536, "height": 864 },
  "target_canvas": { "width": 960, "height": 540 },
  "scale_factor": 0.625,
  "images_folder": "08-The_Ark",
  "custom_shows": {
    "0": { "name": "romans6.3", "id": 0, "slide_numbers": [8, 9] }
  },
  "linked_slides": {
    "8": { "slide_number": 8, "animation_sequence": [], "static_content": [] }
  },
  "slides": [
    { "slide_number": 1, "animation_sequence": [], "static_content": [] }
  ]
}
```

- `slides[]`: Non-hidden top-level slides.
- `linked_slides{}`: Hidden slides (drill/custom-show targets), keyed by string slide number. May link to other `linked_slides` for chained drills.
- `custom_shows{}`: Named drill metadata whose `slide_numbers` index into `linked_slides{}`.

## Entry Fields (`animation_sequence` & `static_content`)

- `sequence`: 1-indexed order in `animation_sequence` (omitted in `static_content`, which sets `"static": true`).
- `shape_name`: Original PowerPoint shape name.
- `timing`: `"click"` (new click step), `"with"` (same step as previous), `"after"` (same click step + `delay` ms, e.g. `500` → `.1`, `1000` → `.2`).
- `layout`: `{ x, y, width, height, rotation? }` — pre-scaled to 960×540 canvas.
- `text`: Present only when shape has text; may contain `<br>`, `<strong>`, `<em>`, `<u>`, `<sup>`, `<sub>`.
- `font`: `{ font_size?, font_name?, bold?, italic?, color?, align?, v_align?, wrap? }`. `font_size` is already CSS px (`pt × 1.333`).
- `fill`: Hex background color.
- `line`: `{ width?, color?, theme_color?, dash? }` (`"dash"`, `"sysDash"`, `"dot"`, `"lgDash"`, etc.).
- `arrow_ends`: `{ headEnd?, tailEnd? }` (`"triangle"`, `"stealth"`, `"diamond"`, `"oval"`, `"arrow"`).
- `line_endpoints`: `{ from: { x, y }, to: { x, y } }` — pre-calculated endpoints accounting for rotation (`0°` vertical, `90°` left→right, `270°` right→left). Always use these instead of computing from `layout` + `rotation`.
- `arc_path`: `{ from: { x, y }, to: { x, y }, curve }` — `curve` is perpendicular midpoint offset (negative = left/up, positive = right/down).
- `motion_path`: `{ dx, dy, duration }` — forward delta in 960×540 px from `layout` (start position) over `duration` ms.
- `hyperlink`: `{ type: "customshow", id }` or `{ type: "slide", slide_number }`.
- `is_scripture`: `true` on scripture entries (block-level `font_size` and `bold` stripped).

## Exit Entries (`kind: "exit"`)

Inline entries in `animation_sequence` referencing an existing shape by `shape_name`:

```jsonc
{
  "sequence": 18,
  "kind": "exit",
  "shape_name": "Rectangle 26",
  "timing": "click",
  "exit_effect": "fade",
  "exit_preset_id": "10",
  "exit_preset_subtype": "0"
}
```

`exit_effect` maps to MBS `exitAnimate` (`"fade"`, `"fly-*"`, `"wipe-*"`, `"scale"`). Trailing exit-only clicks advance the click counter and extend `maxStep`.

## Picture Entries (`shape_type: "picture"`)

Include `image` (filename in `extracted/{images_folder}/`), optional `description` (alt text), `layout`, optional `line`, and `timing` or `static: true`.

## Table Entries (`shape_type: "table"`)

Include `layout` and `table: { rows, cols, col_widths, row_heights, cells }`. Each `cells[r][c]` may contain `text`, `font`, `fill`, `borders` (`{ left?, right?, top?, bottom? }`), `col_span`/`row_span`, and `h_merge`/`v_merge`.
