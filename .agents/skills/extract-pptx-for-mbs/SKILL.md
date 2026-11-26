---
name: extract-pptx-for-mbs
description: End-to-end procedure for preparing a PowerPoint deck, running extractor.py to produce 960×540 JSON and images, verifying extracted output, copying images to MBS, and handing off to the MBS create-lesson workflow. Use when extracting a new or updated .pptx deck for MBS.
---

# Extract PowerPoint Deck for MBS

Follow these steps to extract a `.pptx` deck and prepare its artifacts for conversion into the sibling `mbs` SvelteKit project.

## Step 1: Pre-Extraction PowerPoint Preparation (Manual Prerequisites)

Confirm with the user (or verify on the source deck) that:
1. The presentation is scaled to **16:9 Widescreen** (`Design → Slide Size → Widescreen`).
2. Every non-top-level drill/linked slide is marked **Hidden** in PowerPoint (applies to both `custom_shows` decks and legacy hyperlink-chain decks). Hidden status is the sole determinant of `linked_slides{}` vs `slides[]`.
3. The `.pptx` file is placed in the sibling `../pptx/` or `../hsu-pptx/` directory next to `hsu-extractor`.

## Step 2: Run the Extractor

Activate the virtual environment and run `extractor.py`:

```bash
source .venv/bin/activate
python extractor.py
```

Select the target `.pptx` file. Output is written to `extracted/{deck_name}/{deck_name}.json` along with any extracted image files (`image1.jpg`, `image2.png`, etc.).

## Step 3: Verify the Extracted JSON

Inspect the generated JSON (and console warnings from `extractor.py`) before handing off to MBS:
1. **Top-level counts**: Confirm `total_slides` (non-hidden top-level slides), `total_linked_slides` (hidden drill slides), and `total_custom_shows` match expectations.
2. **Scaling metadata**: Confirm `target_canvas` is `960 × 540` and `scale_factor` is reasonable.
3. **Warnings**: Check any extractor warnings for curved/multi-segment `motion_path` reductions, `pathEditMode="fixed"` normalizations, or unknown `kind: "exit"` preset fallbacks (`exit_effect: "fade"`).
4. **Special features**: Note presence of `is_scripture` entries, `motion_path` entries, `kind: "exit"` entries, `shape_type: "table"`, and `shape_type: "picture"` entries.

## Step 4: Stage Images for MBS

If the JSON contains `"shape_type": "picture"` entries:
1. Copy the extracted image files from `extracted/{images_folder}/` into `../mbs/static/images/{presentation-route}/`.
2. Leave reference slide PNG exports (if any) in `../mbs/static/export/{deck_name}/` — do not confuse export PNGs with top-level slide classification.

## Step 5: Hand Off to MBS Conversion

Proceed to the `mbs` workspace and invoke its `create-lesson` skill (or `refactor-scripture-routes` if re-extracting an existing lesson) with:
- The path to `extracted/{deck_name}/{deck_name}.json`
- The target MBS route name (e.g. `promises`, `tabernacle`)
