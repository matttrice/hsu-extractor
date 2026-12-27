---
trigger: glob
globs: "**/extracted/**/*.json, **/schemas/*.json, **/tests/fixtures/golden/*.json"
description: Structure reference for hsu-extractor MBS JSON and DeckDocument IR JSON payloads (slides, linked_slides, custom_shows, animation_sequence, entrances, exits, motion paths, scripture metadata, pictures, and tables).
---

# Extracted JSON & IR Schema Reference

`hsu-extractor` emits two structured JSON representations:

1. **MBS Extractor JSON (`{deck}.json`)**: Compact presentation payload serialized by `formats/mbs_json.py` for direct consumption when authoring MBS Svelte lessons.
2. **DeckDocument IR JSON (`{deck}.ir.json`)**: Strongly typed, language-agnostic intermediate representation validated against the standalone Draft 2020-12 JSON Schema at `schemas/deck-document.schema.json`. It serves as both the extraction output (`hsu extract --format ir|both`) and the authoritative input contract for PPTX export (`hsu export`, `export_pptx()`, `PptxDeckWriter`, `POST /v1/export`, and `POST /v1/export/bundle`).

## Top-Level MBS JSON Object

```jsonc
{
  "file_path": "~/repos/hsu-pptx/14-Exodus.pptx",
  "file_name": "14-Exodus.pptx",
  "images_folder": "14-Exodus",
  "total_slides": 6,
  "total_custom_shows": 15,
  "total_linked_slides": 15,
  "source_dimensions": { "width": 1536, "height": 864 },
  "target_canvas": { "width": 960, "height": 540 },
  "scale_factor": 0.625,
  "theme_colors": { "TEXT_1 (13)": "#000000", "BACKGROUND_1 (14)": "#FFFFFF" },
  "custom_shows": {
    "0": { "name": "romans6.3", "id": 0, "slide_numbers": [8, 9] }
  },
  "linked_slides": {
    "8": {
      "slide_number": 8,
      "title": "Romans 6:3-5",
      "background": { "fill": "#E8E8E8", "fill_token": "--bg-light" },
      "transition": { "effect": "fade", "raw_type": "fade", "duration_ms": 500 },
      "animation_sequence": [],
      "static_content": []
    }
  },
  "slides": [
    { "slide_number": 1, "animation_sequence": [], "static_content": [] }
  ]
}
```

- `file_path`: Home-relative `~/...` path for file-backed runs; omitted for byte-stream extractions.
- `slides[]`: Visible (non-hidden) top-level slides.
- `linked_slides{}`: Hidden slides (`show="0"`, drill/custom-show targets), keyed by string slide number. May link to other `linked_slides` for chained drills.
- `custom_shows{}`: Named drill metadata whose `slide_numbers` index into `linked_slides{}`.
- `static_content`: Included only when non-empty.

## Entry Fields (`animation_sequence` & `static_content`)

- `sequence`: 1-indexed order in `animation_sequence` (shared across children of an animated group; omitted in `static_content`, which sets `"static": true`).
- `shape_name`: Original PowerPoint shape name.
- `shape_type` / `preset_geometry`: Normalized shape type (`text_box`, `rectangle (1)`, `oval (9)`, `connector`, `arrow`, `freeform`, `picture`, `table`, etc.) and OOXML `a:prstGeom@prst` name when present.
- `timing` / `delay`: `"click"` (new click step), `"with"` (same step as previous), `"after"` (same click step + `delay` ms, e.g. `500` → `.1`, `1000` → `.2`).
- `entrance_effect` / `entrance_duration` / `entrance_easing`: Mapped MBS entrance preset (`fade`, `fly-*`, `wipe-*`, `scale`, `none`), visual duration in ms, and CSS easing (`ease-in`, `ease-out`, `ease-in-out`), plus raw `entrance_preset_id` / `entrance_preset_subtype`.
- `layout`: `{ x, y, width, height, rotation? }` — pre-scaled to 960×540 canvas with enclosing `p:grpSp` affine transforms applied.
- `text`: Present only when the shape has text; may contain inline `<br>`, `<strong>`, `<em>`, `<u>`, `<sup>`, `<sub>`. Whole-block `<strong>` is omitted when `font.bold` is `true` on non-scripture shapes.
- `paragraphs`: Optional array emitted on shapes containing mixed run or paragraph styling (`font_size`, `font_name`, `bold`, `italic`, `underline`, `superscript`, `subscript`, `color`, or `align`). Each item has `{ align?, runs: [{ text, font_size?, font_name?, bold?, italic?, underline?, superscript?, subscript?, color? }] }`, omitting `null` fields and inheriting unspecified properties from block-level `font`.
- `font`: Present only when `text` is non-empty: `{ font_size?, font_name?, bold?, italic?, underline?, color?, color_token?, theme_color?, align?, v_align?, wrap?, word_wrap? }`. `font_size` is canvas-scaled CSS px (`pt × (96 / 72) × scale_factor`). `font_name` appears only for explicit non-default fonts (e.g. `Arial Black`). `wrap` is `true` whenever `text` contains inline flow markup or overflows; optional `word_wrap: false` preserves OOXML `<a:bodyPr wrap="none"/>` intent for HTML previews and PPTX export.
- `fill` / `fill_token`: Hex fill color and optional matching MBS `theme.css` background token.
- `line`: `{ width?, color?, color_token?, theme_color?, dash?, linecap?, linejoin? }`. `theme_color` appears only when hex resolution is unavailable.
- `arrow_ends`: `{ headEnd?, tailEnd?, head_size? }` (`"triangle"`, `"stealth"`, `"diamond"`, `"oval"`, `"arrow"`).
- `line_endpoints`: `{ from: { x, y }, to: { x, y } }` — exact endpoints accounting for `flipH`, `flipV`, and `rotation` for lines, diagonal connectors, and straight block arrows.
- `arc_path`: `{ from: { x, y }, to: { x, y }, curve, shift?, large_arc?, rx?, ry? }` — cubic-bezier sagitta (`2 × sagitta`), preset `prst="arc"`, `curvedConnector3`, or curved block arrow geometry.
- `start_marker` / `end_marker`: Optional `{ radius, fill? }` for `oval` line ends.
- `svg_path`: Local SVG `d` string for `a:custGeom` freeform shapes.
- `motion_path`: `{ dx, dy, duration, easing?, path_edit_mode? }` — forward delta in 960×540 px from `layout` (start position) over `duration` ms.
- `hyperlink`: `{ type: "customshow", id, name?, return_here? }`, `{ type: "slide", slide_number }`, `{ type: "action", action, url? }`, or `{ type: "url", url, r_id? }`.
- `is_scripture` / `scripture`: `is_scripture: true` flags scripture blocks (block-level `font_size` and `bold` stripped); optional `scripture` object provides `{ title?, version?, scale?, inline?, overlay_hint?, pens? }`.

## Exit Entries (`kind: "exit"`)

Inline entries in `animation_sequence` referencing an existing shape or picture by `shape_id` and `shape_name`:

```jsonc
{
  "sequence": 18,
  "kind": "exit",
  "shape_id": "42",
  "shape_name": "Rectangle 26",
  "timing": "click",
  "exit_effect": "fade",
  "exit_preset_id": "10",
  "exit_preset_subtype": "0"
}
```

`shape_id` uniquely identifies the target shape when multiple shapes share a `shape_name` (`shape_name` serves as display label and fallback when `shape_id` is omitted). `exit_effect` maps to MBS `exitAnimate` (`"fade"`, `"fly-*"`, `"wipe-*"`, `"scale"`). Trailing exit-only clicks advance the click counter and extend `maxStep`.

## Picture Entries (`shape_type: "picture"`)

Include `image` (filename in `extracted/{images_folder}/`), optional `description` (alt text), `layout`, optional `group_id`, optional `line` (scheme colors resolved to hex), optional `hyperlink`, and `timing` or `static: true`.

## Table Entries (`shape_type: "table"`)

Include `layout`, optional `group_id`, and `table: { rows, cols, col_widths, row_heights, cells }`. Each `cells[r][c]` may contain `text`, `font`, `fill`, `fill_token`, `borders` (`{ left?, right?, top?, bottom? }`), `col_span`/`row_span`, and `h_merge`/`v_merge`.

## DeckDocument IR Export Contract (`DeckDocument` JSON → `.pptx`)

`PptxDeckWriter`, `DeckService.export_to_file()`, `hsu export`, `POST /v1/export`, and `POST /v1/export/bundle` accept any `DeckDocument` IR JSON conforming to `schemas/deck-document.schema.json`:

- **Canvas & Slide Dimensions**: Elements live in 960×540 canvas coordinates and export by default to standard 16:9 widescreen slides (`12_192_000 × 6_858_000` EMU, `13.333...″ × 7.5″`, configurable via `ExportOptions` or `--width-in` / `--height-in`).
- **Slide Partition & Custom Shows**: Visible `slides[]` emit as normal slides; hidden `linked_slides{}` emit with `show="0"` and are referenced by `custom_shows{}` (`p:custShowLst`).
- **Separate Binary Media**: `DeckDocument` stores only serializable `AssetRef` metadata (`assets[]`) and filename references (`PictureElement.image`, `SlideBackground.image`). Binary image payloads travel separately as `MediaBlob` items loaded from `--assets-dir` (or auto-discovered sibling `assets/` / `<images_folder>/`) or uploaded as multipart `assets` files to `POST /v1/export/bundle`.
