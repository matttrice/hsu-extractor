---
trigger: model_decision
description: MBS-aligned rules for converting hsu-extractor PowerPoint JSON into MBS Svelte components (resolving conflicts in favor of the latest mbs project conventions). Use when discussing or implementing JSON-to-MBS conversion from this workspace.
---

# MBS-Aligned Conversion Semantics

When converting `hsu-extractor` JSON into the sibling `mbs` SvelteKit repo, follow the latest `mbs` conventions (these override older examples in `hsu-extractor/.github/copilot-instructions.md`):

## Slide & Drill Mapping

- **Preserve partition**: `slides[]` → `mbs/src/routes/{lesson}/slides/Slide{N}.svelte`; `linked_slides{}` → flat drill routes at `mbs/src/routes/{lesson}/{route}/`.
- **Single-slide custom shows (`slide_numbers.length === 1`)**: Standalone `+page.svelte` with `<Slide>` (no `Content.svelte`).
- **Multi-slide custom shows (`slide_numbers.length > 1`)**: `CustomShowProvider` with full route `name="{lesson}/{route}"`, co-located `Content1.svelte`/`Content2.svelte` (or `Content.svelte` when only 1 local file), and `returnHere` on any nested `drillTo`.
- **Legacy hyperlink chains** (when `custom_shows` is empty): Reconstruct chains from `hyperlink.type = "slide"` (including final return-to-main links) without reclassifying `slides[]` vs `linked_slides{}`.

## Steps, Exits, Motion & Scripture

- **Timing → 1-indexed steps**: `"click"` increments integer step (`1, 2, 3...`); `"with"` reuses current integer; `"after"` adds decimal delay (`500ms → .1`, `1000ms → .2`). `static_content` omits `step`.
- **Exit entries (`kind: "exit"`)**: Resolve step with the same algorithm and apply `exitStep` + `exitAnimate` to the existing Fragment matching `shape_name`.
- **Motion paths (`motion_path`)**: Use `Fragment` `keyframes={[{ step: revealStep, x: dx, y: dy }]}` + `transition={{ duration }}` with verbatim `dx`/`dy`/`duration` and `layout` as the start position (see `mbs` `path-animation` skill).
- **Scripture (`is_scripture: true`)**: Wrap in `ScriptureBlock` (consolidate title + body, extract `version`, omit `font_size`, use `scale` heuristic). Convert duplicate highlight-overlay boxes into inline `<Pen>` tags — **never** emit a second overlay Fragment (see `mbs` `scripture-references` skill).

## Colors, Fonts & Wrap

- **Semantic CSS variables only**: Map JSON hex colors to MBS variables (`--bg-level-*`, `--text-level-*`, `--stroke-level-*`, `--text-cmd-law`, `--bg-ghost`, etc.) — **never** emit hardcoded hex like `#0000FF` or `#FFD700`. Readability takes precedence over strict unification.
- **Bundled Arimo font**: Omit `font_name` for `Arial`, `Helvetica`, `+mj-lt`, `+mn-lt`. Map `Arial Black` → `font_name: 'Archivo Black'` (without `bold`).
- **Inline markup wrap guardrail**: Whenever `text` contains `<br>`, `<em>`, `<strong>`, `<u>`, `<sup>`, or `<sub>`, set `font.wrap: true` even if JSON omits `font.wrap`. Do not alter `text` or coordinates.

## Shapes, Arrows & Images

- **Arrows**: Default to **`Arc` with `arrow` prop** and `animate="draw"`. Reserve **`Arrow`** strictly for heavy, bold straight main diagram features (also `animate="draw"`, NOT `"wipe"` or `"fade"`). Do **not** use `fromBox`/`toBox`/`bow`/`flip` on `Arrow` (use `Arc` for curves). Convert PowerPoint preset block arrows (`Down Arrow`, `Curved Up Arrow`, etc.) to `Arrow`/`Arc` — never `Polygon`.
- **Lines**: Use `line_endpoints.from` and `line_endpoints.to` directly with `<Line>` and `animate="draw"`. Map dash patterns: `sysDash` → `"10,5"`, `dash` → `"8,4"`, `dot` → `"2,2"`, `lgDash` → `"16,6"`.
- **Empty shapes**: Render `Rect`, `Ellipse` (`cx = x+w/2`, `cy = y+h/2`, `rx = w/2`, `ry = h/2`), `Circle`, `Line`, `Arc`, `Arrow` directly inside `<Fragment>` (no `layout` or `zIndex` on the wrapping Fragment; put `zIndex` on the SVG component). Never emit an empty `<Fragment>` without children.
- **Tables (`shape_type: "table"`)**: Recreate with `Rect` cells/borders or an HTML `<table>` inside `<Fragment layout={...}>` using `col_widths`/`row_heights` and semantic CSS colors.
- **Pictures (`shape_type: "picture"`)**: Copy extracted images to `mbs/static/images/{presentation}/` and render `<img src="/images/{presentation}/{image}" alt={description} class="slide-image" />` inside `<Fragment layout={...} line={...}>`. Omit default `animate="fade"`.
