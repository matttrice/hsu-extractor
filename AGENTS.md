# hsu-extractor (PowerPoint → MBS JSON Extractor)

Python utility (`extractor.py`) that parses PowerPoint (`.pptx`) presentations into structured JSON and extracted image assets for the sibling [MBS](../mbs/) SvelteKit presentation system.

## Core Project Invariants

1. **960×540 Pre-Scaled Coordinates**: All emitted `layout` (`x`, `y`, `width`, `height`), `line_endpoints`, `arc_path`, `motion_path`, and `table` column/row dimensions are pre-scaled from source slide dimensions (`source_dimensions` × `scale_factor`) to MBS's fixed 960×540 canvas (16:9). Font sizes are pre-converted from points to CSS pixels (`pt × 1.333`).
2. **Authoritative Hidden-Slide Partition**:
   - Hidden PowerPoint slides → `linked_slides{}` (drill / custom-show content).
   - Non-hidden slides → `slides[]` (top-level main presentation).
   - Downstream conversion must preserve this partition verbatim and must never reclassify slides via hyperlink inference.
3. **MBS Is Authoritative for Svelte Output**: This repo focuses on faithful PPTX extraction. Whenever Svelte component usage, styling, arrow selection, or animation conventions conflict with legacy conversion notes in this repo, the sibling `mbs` repo's rules take precedence (e.g., `Arc` with `arrow` as default arrow, semantic CSS variables instead of hardcoded hex, `animate="draw"` on arrows/arcs, `<Pen>` for highlight overlays, bundled Arimo font).
4. **Output Layout**: Each extracted deck writes its JSON and extracted media to `extracted/{deck_name}/` (with `images_folder` recording the subfolder name).

## Essential Commands

```bash
# Setup (one-time)
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt

# Run interactive extractor (reads from sibling ../pptx or ../hsu-pptx)
python extractor.py
```

## Detailed Rules & Procedures

- Python extractor schema invariants: `.agents/rules/extractor-python.md`
- Extracted JSON schema reference: `.agents/rules/json-schema.md`
- MBS-aligned conversion semantics: `.agents/rules/mbs-conversion-alignment.md`
- End-to-end PPTX extraction & MBS handoff workflow: `.agents/skills/extract-pptx-for-mbs/SKILL.md`
