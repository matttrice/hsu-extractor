---
name: extract-pptx-for-mbs
description: End-to-end procedure for preparing a PowerPoint deck, running `uv run hsu extract` to produce 960×540 MBS JSON, optional IR JSON, and images, verifying extracted output, copying images to MBS, and handing off to the MBS create-lesson workflow. Use when extracting a new or updated .pptx deck for MBS.
---

# Extract PowerPoint Deck for MBS

Follow these steps to extract a `.pptx` deck and prepare its artifacts for conversion into the sibling `mbs` SvelteKit project.

## Step 1: Pre-Extraction PowerPoint Preparation (Manual Prerequisites)

Confirm with the user (or verify on the source deck) that:
1. The presentation is scaled to **16:9 Widescreen** (`Design → Slide Size → Widescreen`).
2. Every non-top-level drill/linked slide is marked **Hidden** in PowerPoint (applies to both `custom_shows` decks and slide-hyperlink chain decks). Hidden status (`p:sld@show="0"`) is the sole determinant of `linked_slides{}` vs `slides[]`.
3. The `.pptx` file is placed in the sibling `../hsu-pptx/` or `../pptx/` directory next to `hsu-extractor` (or pass its path directly).

## Step 2: Run the Extractor

Sync dependencies once with `uv sync`, then run the `hsu` CLI (or `python extractor.py`):

```bash
# Interactive deck picker (reads from ../hsu-pptx, ../pptx, or HSU_PPTX_DIR)
uv run hsu extract

# Direct single-deck extraction to extracted/{deck_name}/
uv run hsu extract ../hsu-pptx/<deck>.pptx

# Emit both MBS JSON and DeckDocument IR JSON
uv run hsu extract ../hsu-pptx/<deck>.pptx --format both

# Extract embedded images only (when refreshing media assets without JSON)
uv run hsu extract-images ../hsu-pptx/<deck>.pptx --output-dir extracted/<deck>
```

Output is written to `extracted/{deck_name}/{deck_name}.json` along with all embedded media files (`image1.jpg`, `image2.png`, etc.).

## Step 3: Verify the Extracted Output

Inspect the generated JSON (and any IR `diagnostics` via `--format both` or `uv run hsu verify-parity`) and visually verify the 960×540 render with `hsu preview` before handing off to MBS:

```bash
# Render an interactive self-contained HTML preview and open in the browser
uv run hsu preview ../hsu-pptx/<deck>.pptx --open

# Focus on a single slide or initial click step, or exclude hidden linked slides
uv run hsu preview ../hsu-pptx/<deck>.pptx --slide 1 --step 5
uv run hsu preview ../hsu-pptx/<deck>.pptx --no-linked --output .tmp/previews/<deck>.html
```

In the browser preview, scrub click steps (`ArrowLeft`/`ArrowRight`), jump across custom-show/slide links (`Back` returns to the exact origin slide and step), and use the `Boxes` (`B`), `Links` (`L`), and `Scripture` (`S`) inspection toggles (or open `?capture=1&slide=N&step=K` for chromeless 960×540 captures).

1. **Top-level counts**: Confirm `total_slides` (visible top-level slides), `total_linked_slides` (hidden drill slides), and `total_custom_shows` match expectations.
2. **Scaling metadata**: Confirm `target_canvas` is `960 × 540` and `scale_factor` matches the deck dimensions.
3. **Diagnostics**: Check any `diagnostics` warnings for curved/multi-segment `motion_path` approximations (`MOTION_PATH_APPROXIMATED`), fixed edit modes (`MOTION_PATH_EDIT_MODE`), or unknown `kind: "exit"` preset fallbacks (`UNKNOWN_EXIT_PRESET`).
4. **Special features**: Note presence of `background`/`transition`, mixed-style `paragraphs`, `is_scripture`/`scripture` (`overlay_hint` + `pens`), `motion_path`, `kind: "exit"` (`shape_id`), `arc_path`, `shape_type: "table"`, and `shape_type: "picture"` entries.

## Step 4: Stage Images for MBS

If the JSON contains `"shape_type": "picture"` or `background.image` entries:
1. Copy the extracted image files from `extracted/{images_folder}/` into `../mbs/static/images/{presentation-route}/`.
2. Keep reference slide PNG exports (if any) separate in `../mbs/static/export/{deck_name}/` — export PNGs do not determine top-level slide classification.

## Step 5: Hand Off to MBS Conversion

Proceed to the `mbs` workspace and invoke its `create-lesson` skill (or `refactor-scripture-routes` for scripture drill updates) with:
- The path to `extracted/{deck_name}/{deck_name}.json`
- The target MBS route name (e.g. `promises`, `tabernacle`)

## Reverse Pipeline: Export MBS `DeckDocument` IR JSON to `.pptx`

When exporting an evaluated MBS lesson back to PowerPoint:

```bash
# Convert a validated DeckDocument .ir.json and sibling assets/ folder to 16:9 widescreen .pptx
uv run hsu export <lesson-id>.ir.json --assets-dir ./assets --output <lesson-id>.pptx

# Round-trip a .pptx deck through DeckDocument IR and render an HTML verification preview
uv run hsu roundtrip ../hsu-pptx/<deck>.pptx --output <deck>-roundtrip.pptx --preview-output .tmp/previews/<deck>-rt.html
```

For service-based workflows, submit the `DeckDocument` JSON directly to `POST /v1/export` (text/vector decks) or upload multipart `document` + `assets` files to `POST /v1/export/bundle` to receive a `.pptx` binary with `X-HSU-Diagnostics-Count` response metadata.
