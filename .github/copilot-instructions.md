## JSON Structure Reference

The JSON output captures the presentation's animation sequence and hyperlink relationships for reconstructing the PowerPoint functionality in a web-based format.

### Top-Level Structure

```json
{
  "file_path": "/path/to/presentation.pptx",
  "file_name": "presentation.pptx",
  "total_slides": 6,
  "total_custom_shows": 15,
  "total_linked_slides": 15,
  "source_dimensions": {
    "width": 1536,
    "height": 864
  },
  "target_canvas": {
    "width": 960,
    "height": 540
  },
  "scale_factor": 0.625,
  "images_folder": "08-The_Ark",
  "custom_shows": { ... },
  "linked_slides": { ... },
  "slides": [ ... ]
}
```

**Coordinate Scaling**: All layout coordinates (x, y, width, height) are automatically scaled from the source PowerPoint dimensions to a 960×540 pixel canvas. The `scale_factor` shows the conversion ratio applied.

**Images**: Images are extracted to the same subfolder as the JSON file (e.g., `extracted/08-The_Ark/`). The `images_folder` field indicates the folder name.

### Custom Shows

Custom shows are named collections of slides that can be linked from the main presentation. When a user clicks a hyperlinked element, the custom show slides are displayed in order, then the user returns to the main slide.

**Structure**: Custom shows contain only metadata - the actual slide content is in `linked_slides`.

```json
"custom_shows": {
  "0": {
    "name": "romans6.3",
    "id": 0,
    "slide_numbers": [8, 9]
  },
  "2": {
    "name": "Gen12.1",
    "id": 2,
    "slide_numbers": [7]
  }
}
```

- **Key**: The custom show ID (referenced by hyperlinks)
- **name**: Display name of the custom show
- **id**: Numeric ID matching the key
- **slide_numbers**: Array of slide numbers in this custom show (content is in `linked_slides`)

### Linked Slides

Slides marked **Hidden** in PowerPoint are stored in `linked_slides`. This is the authoritative classification rule for extractor output.

- Hidden slides → `linked_slides`
- Non-hidden slides → `slides[]` (top-level main presentation)

**Extraction guidance (important):**
- Use `custom_shows` and slide hyperlinks to determine drill relationships.
- Classification of main vs linked slides comes from hidden status, not hyperlink inference.
- Downstream conversion should preserve this partition exactly (`slides[]` vs `linked_slides`) and must not reclassify slides from hyperlink graph analysis.

```json
"linked_slides": {
  "7": {
    "slide_number": 7,
    "animation_sequence": [
      {
        "sequence": 1,
        "text": "Genesis 12:1-3",
        "shape_name": "Text Box 3",
        "timing": "click",
        "layout": { "x": 50, "y": 80, "width": 860, "height": 400 },
        "font": { "font_size": 20, "wrap": true }
      }
    ],
    "static_content": [
      {
        "text": "Title Text",
        "shape_name": "Title 1",
        "static": true,
        "layout": { "x": 50, "y": 20, "width": 860, "height": 40 },
        "font": { "font_size": 28, "bold": true }
      }
    ]
  },
  "10": {
    "slide_number": 10,
    "animation_sequence": [ ... ],
    "static_content": [ ... ]
  }
}
```

- **Key**: The slide number (string)
- **slide_number**: Slide number (integer)
- **animation_sequence**: Ordered list of animated elements (same structure as main slides)
- **static_content**: Non-animated elements that appear immediately

**Note**: Linked slides can contain hyperlinks to other linked slides (e.g., chained drills). These hyperlinks are fully resolved with `slide_number` values.

### Slides (Main Presentation)

Each slide in the main presentation contains an ordered animation sequence. Non-hidden slides appear here.

```json
"slides": [
  {
    "slide_number": 1,
    "animation_sequence": [ ... ],
    "static_content": [ ... ]
  }
]
```

### Animation Sequence

The `animation_sequence` array lists text elements in the order they appear during the presentation (via click/animation).

```json
"animation_sequence": [
  {
    "sequence": 1,
    "text": "Genesis 12:1-3",
    "shape_name": "Text Box 5",
    "timing": "click",
    "layout": { "x": 60, "y": 9, "width": 259, "height": 36 },
    "font": { "font_size": 25, "bold": true, "color": "#0000CC" },
    "hyperlink": {
      "type": "customshow",
      "id": 2
    }
  },
  {
    "sequence": 2,
    "text": "Great Nation",
    "shape_name": "Text Box 12",
    "timing": "with",
    "layout": { "x": 113, "y": 116, "width": 180, "height": 29 },
    "font": { "font_size": 22, "bold": true }
  },
  {
    "sequence": 3,
    "text": "Land of Canaan",
    "shape_name": "Text Box 13",
    "timing": "after",
    "delay": 500,
    "layout": { "x": 113, "y": 146, "width": 180, "height": 29 },
    "font": { "font_size": 22, "bold": true }
  }
]
```

- **sequence**: The order number (1, 2, 3...) for when this element appears
- **text**: The text content of the element (only present if shape has text content)
- **shape_name**: Original PowerPoint shape name (for reference)
- **timing**: Animation timing type:
  - `"click"`: On Click - requires a new click to appear (new step)
  - `"with"`: With Previous - appears simultaneously with the previous element (same step)
  - `"after"`: After Previous - appears after the previous element's animation finishes (same step but delayed)
- **delay**: Delay in milliseconds (only present for `"after"` timing, e.g., `500` = 500ms delay)
- **layout**: Position and dimensions in pixels (960×540 canvas):
  - **x**, **y**: Top-left position
  - **width**, **height**: Dimensions
  - **rotation**: Optional rotation in degrees
- **font**: Typography settings (only present if shape has text content):
  - **font_size**: Size in CSS pixels (PowerPoint points × 1.333). May be omitted if the text uses PowerPoint theme defaults.
  - **font_name**: Font family name (raw PowerPoint typeface, including theme refs like `+mj-lt`). MBS renders slides in bundled Arial-metric Arimo, so conversion omits this except for `Arial Black` (→ `'Archivo Black'`).
  - **bold**, **italic**: Boolean flags
  - **color**: Hex color (e.g., `"#0000CC"`)
  - **align**: `"left"`, `"center"`, or `"right"` (horizontal alignment)
  - **v_align**: `"top"`, `"middle"`, or `"bottom"` (vertical alignment, from PowerPoint's anchor property)
  - **wrap**: Boolean flag indicating if text wraps within the shape bounds (defaults to false if omitted)

**Conversion guardrail for inline markup:**
- If extracted `text` contains inline flow markup (`<br>`, `<em>`, `<strong>`, `<u>`, `<sup>`, `<sub>`) and `font.wrap` is omitted/false, downstream Svelte conversion should set Fragment `font.wrap: true`.
- This preserves intended text flow and does not override JSON fidelity for `text` content or coordinates.
- **fill**: Background color (hex)
- **line**: Border/stroke styling:
  - **width**: Stroke width in pixels
  - **color**: Hex color (e.g., `"#0000FF"`)
  - **theme_color**: Theme color reference (e.g., `"TEXT_1 (13)"`)
  - **dash**: Dash pattern type (`"dash"`, `"sysDash"`, `"dot"`, `"lgDash"`, etc.)
- **arrow_ends** (optional): For lines with arrowheads:
  - **headEnd**: Arrow type at start (`"triangle"`, `"stealth"`, `"diamond"`, `"oval"`, `"arrow"`)
  - **tailEnd**: Arrow type at end (same values)
- **line_endpoints** (optional): For line/connector shapes, pre-calculated endpoints accounting for rotation:
  - **from**: Start point `{ x, y }` in slide coordinates  
  - **to**: End point `{ x, y }` in slide coordinates
  - Use these values directly instead of calculating from layout + rotation
- **arc_path** (optional): For freeform arc shapes (e.g., "Arc 192"), contains path data:
  - **from**: Start point `{ x, y }` in slide coordinates
  - **to**: End point `{ x, y }` in slide coordinates
  - **curve**: Perpendicular offset from midpoint (negative = curve left/up, positive = curve right/down)
- **motion_path** (optional): For shapes animated along a PowerPoint Motion Path (`p:animMotion`). Presence of this field is the trigger to use the MBS `path-animation` skill during conversion.
  - **dx**: Forward x-offset (in 960×540 px) — where the shape MOVES TO relative to `layout`
  - **dy**: Forward y-offset (in 960×540 px) — negative = moves up, positive = moves down
  - **duration**: Animation duration in ms (from the effect's `cTn @dur`; defaults to 500 if absent)
  - **Convention**: `layout` is the shape's START position. The shape animates from `layout` to `(layout.x + dx, layout.y + dy)` over `duration` ms. The shape still carries normal `timing` (`click`/`with`/`after`) — that controls *when* the motion begins; `motion_path` controls *what* the motion does.
  - Single-segment straight-line paths only in v1. Curved or multi-segment paths are reduced to their endpoints (a warning is logged during extraction). `pathEditMode="fixed"` paths are normalized into the same `dx`/`dy` form (also logged).
- **hyperlink** (optional): If the element is clickable:
  - **type**: `"customshow"` for links to custom shows, `"slide"` for direct slide jumps
  - **id**: The custom show ID to display (for `"customshow"` type)
  - **slide_number**: Target slide number (for `"slide"` type, references `linked_slides`)
- **is_scripture** (optional): `true` when the shape contains scripture reference content (detected via leading reference pattern or superscript verse numbers). When present, block-level `font_size` and `bold` are stripped from the entry since scripture blocks contain mixed run formatting. Downstream MBS conversion should wrap these entries in `ScriptureBlock`.

### Exit Effects

PowerPoint **exit animations** (effects in the red "Exit" category) appear inline within `animation_sequence` as lightweight entries tagged with `kind: "exit"`. They reference an already-extracted shape by `shape_name` rather than introducing a new shape.

```json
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

- **kind**: Always `"exit"` for exit entries (entrance entries omit this field or use `"entry"`).
- **shape_name**: Identifies the existing Fragment to apply the exit to. Conversion sets that Fragment's `exitStep` to this entry's resolved step and `exitAnimate` to `exit_effect`.
- **timing** / **delay**: Same semantics as entrance entries (`click` / `with` / `after`, plus optional `delay` ms).
- **exit_effect**: Best-effort mapping to MBS `exitAnimate` vocabulary — one of `"fade"`, `"fly-up"`, `"fly-down"`, `"fly-left"`, `"fly-right"`, `"wipe-up"`, `"wipe-down"`, `"wipe-left"`, `"wipe-right"`, `"scale"`. Unknown PowerPoint presets fall back to `"fade"` (with an extraction warning logged).
- **exit_preset_id** / **exit_preset_subtype**: Raw PowerPoint preset values, kept for downstream refinement.

**Trailing exit-only clicks extend the slide.** An exit entry occupies its own `sequence` slot and (when `timing: "click"`) advances the click counter, so a slide that ends with exit-only clicks correctly accounts for them in the converted Svelte slide's `maxStep`.

### Static Content

Elements that appear immediately (not animated) are listed in `static_content`:

```json
"static_content": [
  {
    "text": "The Promises",
    "shape_name": "Rectangle 63",
    "layout": { "x": 0, "y": 0, "width": 960, "height": 50 },
    "font": { "font_size": 36, "bold": true, "alignment": "center" },
    "static": true
  }
]
```

### Picture Elements

Pictures (images) have `shape_type: "picture"` and include an `image` field referencing the extracted file:

```json
{
  "sequence": 1,
  "shape_name": "Picture 1",
  "shape_type": "picture",
  "image": "image1.jpg",
  "timing": "with",
  "description": "ark2.jpg",
  "layout": {
    "x": 60,
    "y": 133,
    "width": 840,
    "height": 273,
    "rotation": 0.0
  }
}
```

- **shape_type**: Always `"picture"` for images
- **image**: Filename in the `images_folder` (e.g., `"image1.jpg"`)
- **description**: Original filename if available (from PowerPoint's "descr" attribute)
- **layout**: Position and dimensions scaled to 960×540 canvas
- **line** (optional): Border styling if the image has a border
- **timing** or **static**: Same as other elements - can be animated or static

**Static picture example:**
```json
{
  "shape_name": "Picture 28",
  "shape_type": "picture",
  "image": "image5.jpeg",
  "static": true,
  "description": "Underwater",
  "layout": { "x": 0, "y": 318, "width": 960, "height": 222, "rotation": 0.0 },
  "line": { "width": 1 }
}
```

### Table Elements

Tables (PowerPoint `graphicFrame` > `a:tbl`) have `shape_type: "table"` and a `table` object describing the grid. In these presentations tables are used primarily for their uniform cell borders to render grids (e.g. a weekly calendar), so the extractor captures grid geometry plus per-cell text, font, fill, borders, and merge spans.

```json
{
  "sequence": 15,
  "shape_name": "Table 3",
  "shape_type": "table",
  "timing": "with",
  "layout": { "x": 236, "y": 80, "width": 633, "height": 420, "rotation": 0 },
  "table": {
    "rows": 2,
    "cols": 7,
    "col_widths": [75, 78, 100, 100, 100, 97, 83],
    "row_heights": [54, 367],
    "cells": [
      [
        {
          "text": "<strong>Mon</strong>",
          "font": { "v_align": "middle", "align": "center", "font_size": 25.0, "bold": true, "font_name": "Arial", "color": "#000000" },
          "borders": {
            "left": { "width": 1, "color": "#000000" },
            "right": { "width": 1, "color": "#000000" },
            "top": { "width": 1, "color": "#000000" },
            "bottom": { "width": 1, "color": "#000000" }
          }
        }
      ],
      [
        { "borders": { "left": { "width": 1, "color": "#000000" }, "right": { "width": 1, "color": "#000000" }, "top": { "width": 1, "color": "#000000" }, "bottom": { "width": 1, "color": "#000000" } } }
      ]
    ]
  }
}
```

- **shape_type**: Always `"table"` for tables.
- **layout**: Overall table position/size scaled to the 960×540 canvas.
- **timing** or **static**: Same as other elements — a table can be animated (part of `animation_sequence`) or static.
- **table.rows** / **table.cols**: Grid dimensions.
- **table.col_widths** / **table.row_heights**: Per-column widths and per-row heights in canvas pixels (scaled with the same factor as `layout`). `null` entries indicate an unspecified size.
- **table.cells**: A 2D array `cells[row][col]`. Each cell is an object with any of:
  - **text** (optional): Cell text with the same inline markup rules as other text (`<br>`, `<strong>`, etc.). Empty cells omit `text`.
  - **font** (optional, only when the cell has text): `{ font_size, bold, italic, underline, font_name, color, align, v_align }`.
  - **fill** (optional): Cell background color (hex).
  - **borders** (optional): Per-side border styling `{ left?, right?, top?, bottom? }`, each `{ width, color, dash? }`. Sides explicitly set to no border are omitted. Scheme colors (e.g. `tx1`) are resolved to hex via the presentation theme.
  - **col_span** / **row_span** (optional): Merge spans (>1) for the anchor cell of a merged region.
  - **h_merge** / **v_merge** (optional): `true` for cells absorbed into a horizontal/vertical merge (they carry no text).

**MBS conversion guidance:** Recreate the grid with `Rect` components (one per cell, or one per visible border) using the cell/table `borders`, or an HTML `<table>` inside a Fragment. Position the grid using `layout` and lay out columns/rows using `col_widths`/`row_heights`. Map border/fill/font colors to the semantic CSS variables per the MBS color rules (e.g. black borders → `var(--stroke-level-0)`).

---


## Reconstructing Presentation Behavior

To recreate the PowerPoint experience in a web format:

1. **Initial State**: Display `static_content` elements immediately
2. **Animation with Timing**:
   - `timing: "click"` - Wait for user click, then show element (new step number)
   - `timing: "with"` - Show simultaneously with the previous click element (same step number)
   - `timing: "after"` - Show after `delay` milliseconds following the previous element (decimal step, e.g., step 1.1 for 500ms delay)
3. **Hyperlinks (Drills)**: When an element has a `hyperlink`:
   - For `type: "customshow"`: Look up `custom_shows[id].slide_numbers` to get the sequence of slides, then display content from `linked_slides[slide_number]` for each
   - For `type: "slide"`: Display content from `linked_slides[slide_number]` directly
   - After viewing all content, return to the **origin slide** (not intermediate drills)
   - Multi-level drill chains (e.g., hebrews-3-14 → hebrews-4-1) all return directly to origin like a custom_show   

**Note on slide-jump chains:** A final link that returns to a main slide is valid and expected in MBS.
5. **Navigation**: After all animation_sequence items are revealed, advance to the next slide

### Converting Timing to MBS Step Values

For MBS (SvelteKit presentation system), convert timing to step values:

| JSON timing | JSON delay | MBS step |
|-------------|-----------|----------|
| `"click"` | - | New integer (`step={1}`, `step={2}`, etc.) |
| `"with"` | - | Same integer as previous click (`step={2}` if previous was `step={2}`) |
| `"after"` | 500 | Previous step + 0.1 (`step={2.1}`) |
| `"after"` | 1000 | Previous step + 0.2 (`step={2.2}`) |

**Example conversion:**
```json
// JSON output:
{ "sequence": 1, "timing": "click", ... }   // → step={1}
{ "sequence": 2, "timing": "with", ... }    // → step={1}
{ "sequence": 3, "timing": "after", "delay": 500 }  // → step={1.1}
{ "sequence": 4, "timing": "click", ... }   // → step={2}
```

### Coordinate Scaling (PowerPoint → MBS)

The extractor automatically scales all coordinates from PowerPoint's slide dimensions to MBS's **960×540 canvas**. Coordinates in the JSON are already pre-calculated to final pixel values rounded to whole numbers.

**No manual scaling needed** - use JSON coordinates directly in Svelte components:

```svelte
<!-- JSON: "x": 81, "y": 12, "width": 229, "height": 56 -->
<Fragment layout={{ x: 81, y: 12, width: 229, height: 56 }}>
```

The JSON includes metadata showing the conversion applied:
- `source_dimensions`: Original PowerPoint slide size (e.g., 1536×864)
- `target_canvas`: MBS canvas size (always 960×540)
- `scale_factor`: Conversion ratio (e.g., 0.625 for 1536→960)

### Converting Arc Shapes to MBS

Freeform arc shapes (like "Arc 192") have an `arc_path` field with `from`, `to`, and `curve` values. These map directly to the MBS `Arc` component.

The `curve` value is the perpendicular offset from the midpoint of the line between `from` and `to`:
- **Negative curve** = arc curves "left" relative to the from→to direction (typically upward for left-to-right arcs)
- **Positive curve** = arc curves "right" relative to the from→to direction (typically downward for left-to-right arcs)

**JSON arc_path example:**
```json
{
  "shape_name": "Arc 192",
  "shape_type": "freeform",
  "arc_path": {
    "from": { "x": 364, "y": 382 },
    "to": { "x": 242, "y": 382 },
    "curve": -34
  },
  "line": { "width": 5, "color": "#0000FF" }
}
```

**MBS Svelte conversion:**
```svelte
<Fragment step={48} animate="draw">
  <Arc from={{ x: 364, y: 382 }} to={{ x: 242, y: 382 }} curve={-34} stroke={{ width: 5, color: '#0000FF' }} arrow />
</Fragment>
```

### Converting Lines with Arrows

When the JSON has an `arrow_ends` property with `headEnd` or `tailEnd`, use the MBS `Arrow` component instead of `Line`:

**JSON with arrow_ends:**
```json
{
  "shape_name": "Line 74",
  "layout": { "x": 192, "y": 285, "width": 1, "height": 559, "rotation": 90 },
  "line": { "width": 9 },
  "arrow_ends": { "tailEnd": "triangle" },
  "line_endpoints": { "from": { "x": 0, "y": 285 }, "to": { "x": 750, "y": 285 } }
}
```

**MBS conversion:**
```svelte
<Fragment step={6} animate="wipe">
  <Arrow from={{ x: 0, y: 285 }} to={{ x: 750, y: 285 }} stroke={{ width: 9 }} zIndex={30} />
</Fragment>
```

**Arrow component props:**
- `from`, `to`: Point-to-point mode with `{ x, y }` coordinates
- `fromBox`, `toBox`: Box-to-box mode with `{ x, y, width, height }` for curved arrows between rectangles
- `bow`: Curvature amount (0 = straight, 0.1-0.5 = curved)
- `flip`: Reverse curve direction
- `headSize`: Arrow head size multiplier (default: 3, use 0 for no head)
- `startMarker`, `endMarker`: Optional circle markers `{ radius, fill? }`

### Converting Lines (No Arrowhead)

Use `Line` for connectors without arrowheads:

**JSON line:**
```json
{
  "shape_name": "Line 72",
  "layout": { "x": 585, "y": 39, "width": 1, "height": 253, "rotation": 270 },
  "line": { "width": 4, "dash": "sysDash" },
  "line_endpoints": { "from": { "x": 459, "y": 165 }, "to": { "x": 712, "y": 165 } }
}
```

**MBS conversion:**
```svelte
<Fragment step={16.1} animate="draw">
  <Line from={{ x: 459, y: 165 }} to={{ x: 712, y: 165 }} stroke={{ width: 4, dash: '10,5' }} />
</Fragment>
```

**Line component props:**
- `from`, `to`: Start and end points with `{ x, y }` coordinates
- `stroke`: Stroke styling `{ width?, color?, dash? }`
- `startMarker`, `endMarker`: Optional circle markers `{ radius, fill? }`
- `zIndex`: Stacking order

### Understanding Line Rotation

PowerPoint stores lines as rotated rectangles. The `line_endpoints` field provides pre-calculated `from` and `to` coordinates that account for rotation:

- **rotation: 0°** → Vertical line (top to bottom)
- **rotation: 90°** → Horizontal line (left to right)  
- **rotation: 270°** → Horizontal line (right to left)
- **Other angles** → Diagonal line

**Always use `line_endpoints.from` and `line_endpoints.to`** instead of trying to interpret `layout.x/y` directly. The layout values represent the bounding box before rotation, not the actual line position.

### Dash Pattern Mapping

| JSON dash | MBS stroke.dash |
|-----------|-----------------|
| `"sysDash"` | `"10,5"` |
| `"dash"` | `"8,4"` |
| `"dot"` | `"2,2"` |
| `"lgDash"` | `"16,6"` |

### Converting Rectangles to MBS

Rectangle shapes (background columns, boxes) use the `Rect` component:

**JSON rectangle:**
```json
{
  "shape_name": "Rectangle 68",
  "layout": { "x": 75, "y": 48, "width": 275, "height": 464 },
  "fill": "#B3B3B3"
}
```

**MBS conversion:**
```svelte
<Fragment step={5} animate="wipe-down">
  <Rect x={75} y={48} width={275} height={464} fill="var(--bg-level-1)" zIndex={5} />
</Fragment>
```

**Rect component props:**
- `x`, `y`: Position on canvas (960×540)
- `width`, `height`: Dimensions
- `fill`: Background color
- `stroke`: Border styling `{ width?, color?, dash? }`
- `radius`: Corner radius for rounded rectangles
- `zIndex`: Stacking order

### Converting Ellipses to MBS

Ellipse shapes use the `Ellipse` component (self-positioning like Arrow/Arc/Rect):

**JSON ellipse:**
```json
{
  "shape_name": "Oval 12",
  "layout": { "x": 100, "y": 150, "width": 200, "height": 100 },
  "fill": "#FFD700"
}
```

**MBS conversion:**
```svelte
<Fragment step={3} animate="fade">
  <Ellipse cx={200} cy={200} rx={100} ry={50} fill="#FFD700" zIndex={5} />
</Fragment>
```

Note: Convert layout bounds to center coordinates:
- `cx` = x + width/2
- `cy` = y + height/2
- `rx` = width/2
- `ry` = height/2

**Ellipse component props:**
- `cx`, `cy`: Center position on canvas (960×540)
- `rx`, `ry`: Horizontal and vertical radii
- `fill`: Fill color
- `stroke`: Border styling `{ width?, color?, dash? }`
- `zIndex`: Stacking order

### Converting Images to MBS

Pictures (images) use Fragment's `layout` prop for positioning with a simple `<img>` tag inside:

**JSON picture:**
```json
{
  "shape_name": "Picture 1",
  "shape_type": "picture",
  "image": "image1.jpg",
  "timing": "with",
  "description": "ark2.jpg",
  "layout": { "x": 60, "y": 133, "width": 840, "height": 273, "rotation": 0.0 },
  "line": { "width": 1 }
}
```

**MBS conversion:**
```svelte
<Fragment
  step={1}
  layout={{ x: 60, y: 133, width: 840, height: 273 }}
  line={{ width: 1 }}
  animate="fade"
>
  <img src="/images/ark/image1.jpg" alt="ark2.jpg" class="slide-image" />
</Fragment>
```

**Static picture (no step):**
```svelte
<Fragment
  layout={{ x: 0, y: 318, width: 960, height: 222 }}
  line={{ width: 1 }}
>
  <img src="/images/ark/image5.jpeg" alt="Underwater" class="slide-image" />
</Fragment>
```

**Image conversion steps:**
1. Find image in `mbs/static/images/{presentation}/`
2. Use Fragment's `layout` prop with the JSON coordinates
3. Use `description` field for the `alt` attribute (falls back to image filename)
4. Add `class="slide-image"` for proper sizing within Fragment
5. For borders, use Fragment's `line` prop

**CSS classes available:**
- `slide-image`: Fills container, crops overflow (`object-fit: cover`)
- `slide-image-contain`: Fits within container, preserves aspect ratio (`object-fit: contain`)

### Example Flow (Slide 1 of "The Promises")

1. Show static: "The Promises" (title)
2. Click → Show "Genesis 12:1-3" (clickable link to custom show, displays scripture, returns to previous position at end of sub-show)
3. Click → Show "Great Nation"
4. Click → Show "Land of Canaan"
5. ... continue through sequence
6. After all 35 Fragments revealed, next click advances to slide 2