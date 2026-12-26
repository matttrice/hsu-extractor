---
trigger: model_decision
description: MBS-aligned rules for converting hsu-extractor PowerPoint JSON into MBS Svelte components. Use when discussing or implementing JSON-to-MBS conversion from this workspace.
---

# MBS-Aligned Conversion Semantics

When converting `hsu-extractor` JSON into the sibling `mbs` SvelteKit repo, follow the authoritative `mbs` conventions:

## Slide & Drill Mapping

- **Preserve partition**: `slides[]` → `mbs/src/lessons/{lesson}/slides/Slide{N}.svelte`; `linked_slides{}` → bare Stage `.svelte` components under `mbs/src/lessons/{lesson}/drills/` registered in `deck.ts` (`defineLesson`).
- **Single-slide custom shows (`slide_numbers.length === 1`)**: Register a single stage entry in `deck.ts` (`PresentationView` / `[...deck]` supplies `<Slide>`).
- **Multi-slide custom shows (`slide_numbers.length > 1`)**: Register a multi-stage custom show in `deck.ts` (`[...deck]` supplies `<CustomShowProvider name="{lesson}/{route}">`), setting `returnHere` on any nested `drillTo`.
- **Slide hyperlink chains** (when `custom_shows` is empty): Reconstruct chains from `hyperlink.type = "slide"` (including final return-to-main links) without reclassifying `slides[]` vs `linked_slides{}`.

## Backgrounds, Steps, Entrances, Exits, Motion & Scripture

- **Slide background & transition**: Map `slide.background` (`fill`, `fill_token`, `image`, `fit`) and `slide.transition` to `<SlideBg>` props.
- **Timing → 1-indexed steps**: `"click"` increments integer step (`1, 2, 3...`); `"with"` reuses current integer; `"after"` adds decimal delay (`500ms → .1`, `1000ms → .2`). `static_content` omits `step`.
- **Entrance effects**: Map `entrance_effect` (`fade`, `fly-*`, `wipe-*`, `scale`, `none`) and `entrance_duration` / `entrance_easing` onto `Fragment` `animate` and `transition` props (omitting default `animate="fade"`).
- **Exit entries (`kind: "exit"`)**: Resolve step with the same algorithm and apply `exitStep` + `exitAnimate` to the existing Fragment matching `shape_name`.
- **Motion paths (`motion_path`)**: Use `Fragment` `keyframes={[{ step: revealStep, x: dx, y: dy }]}` + `transition={{ duration }}` with verbatim `dx`/`dy`/`duration` and `layout` as the start position (see `mbs` `path-animation` skill).
- **Scripture (`is_scripture: true`)**: Wrap in `ScriptureBlock` using `scripture.title`, `scripture.version`, and `scripture.scale` (omitting `font_size`). Convert stacked highlight overlays indicated by `scripture.overlay_hint` and `scripture.pens` into inline `<Pen>` tags on the base block without emitting a duplicate overlay Fragment (see `mbs` `scripture-references` skill).

## Colors, Fonts & Wrap

- **Semantic CSS variables only**: Prefer `fill_token` / `color_token` and map all JSON hex colors to MBS variables from `theme.css` (`--bg-level-*`, `--text-level-*`, `--stroke-level-*`, `--text-cmd-law`, `--bg-ghost`, etc.) — never emit hardcoded hex like `#0000FF` or `#FFD700`. Readability takes precedence over strict unification.
- **Bundled Arimo font**: Omit `font_name` for `Arial`, `Helvetica`, `+mj-lt`, `+mn-lt`. Map `Arial Black` → `font_name: 'Archivo Black'` (without `bold`).
- **Inline markup wrap guardrail**: Whenever `text` contains `<br>`, `<em>`, `<strong>`, `<u>`, `<sup>`, or `<sub>`, keep `font.wrap: true` (emitted directly by the extractor). Preserve `text` and coordinates verbatim.

## Shapes, Arrows & Images

- **Arrows**: Default to **`Arc` with `arrow` prop** and `animate="draw"`. Reserve **`Arrow`** strictly for heavy, bold straight main diagram features (also `animate="draw"`). Use `arc_path` (`from`, `to`, `curve`, `shift`, `largeArc`, `rx`, `ry`) for curves and `line_endpoints` for straight arrows and preset block arrows (`Down Arrow`, `Up Arrow`, `Curved Up Arrow`, etc.) — never `Polygon`.
- **Lines**: Use `line_endpoints.from` and `line_endpoints.to` directly with `<Line>` and `animate="draw"`. Map dash patterns: `sysDash` → `"10,5"`, `dash` → `"8,4"`, `dot` → `"2,2"`, `lgDash` → `"16,6"`. Apply `startMarker`/`endMarker` when `start_marker`/`end_marker` are present.
- **Empty shapes**: Render `Rect`, `Ellipse` (`cx = x+w/2`, `cy = y+h/2`, `rx = w/2`, `ry = h/2`), `Circle`, `Line`, `Arc`, `Arrow` directly inside `<Fragment>` (no `layout` or `zIndex` on the wrapping Fragment; put `zIndex` on the SVG component). Never emit an empty `<Fragment>` without children.
- **Tables (`shape_type: "table"`)**: Recreate with `Rect` cells/borders or an HTML `<table>` inside `<Fragment layout={...}>` using `col_widths`/`row_heights` and semantic CSS colors.
- **Pictures (`shape_type: "picture"`)**: Copy extracted images to `mbs/static/images/{presentation}/` and render `<img src="/images/{presentation}/{image}" alt={description} class="slide-image" />` inside `<Fragment layout={...} line={...}>`.
