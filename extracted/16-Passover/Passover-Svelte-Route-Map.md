# Passover - Route-to-Slide Mapping

Source JSON: `extracted/16-Passover/16-Passover.json` → mbs `src/routes/passover/`

## Route → JSON Linked Slide
- 1-corinthians-5/ → Slide 7 (custom show "1Corinthians5", id 3)
- exodus-12/ → Slide 6 (custom show "Exodus12", id 4)
- ezekiel-8/ → Slide 16 (custom show "Ezekiel8", id 5)
- false-passover-doctrine/ → CustomShowProvider (Slides 18, 19; custom show "FalsePassoverDoctrine", id 7)
  - Content1.svelte → Slide 18 ("Tradition:")
  - Content2.svelte → Slide 19 ("Church:")
- high-sabbath/ → CustomShowProvider (Slides 13, 14, 15; custom show "HighSabbath", id 8)
  - Content1.svelte → Slide 13 (Leviticus 25:8-12)
  - Content2.svelte → Slide 14 (Deuteronomy 15:1-3)
  - Content3.svelte → Slide 15 (Isaiah 61 / Luke 4 / Ephesians 4)
- jeremiah-7/ → Slide 17 (custom show "Jeremiah7", id 6)
- john-19/ → Slide 11 (custom show "John19", id 2)
- matthew-12/ → Slide 8 (custom show "Matthew12", id 9)
- matthew-26-our-passover-lamb/ → Slide 12 (custom show "Matthew26OurPassoverLamb", id 10)
- matthew-27/ → Slide 9 (custom show "Matthew27", id 1)
- matthew-28/ → Slide 10 (custom show "Matthew28", id 0)

## Main Slides
- Slide1.svelte → JSON slides[0] (slide_number 1) — Passover facts + weekly calendar + counting days/nights
- Slide2.svelte → JSON slides[1] (slide_number 2) — Noah/Ham/Cush/Nimrod/Semiramis genealogy
- Slide3.svelte → JSON slides[2] (slide_number 3) — Semiramis / Ishtar / egg from the moon
- Slide4.svelte → JSON slides[3] (slide_number 4) — Tammuz (drills to ezekiel-8, jeremiah-7)
- Slide5.svelte → JSON slides[4] (slide_number 5) — End of Lesson

## Shared components
- calendar.ts — `CalendarGrid` geometry (x/y/colWidths/rowHeights) plus `BANDS` fractions of the body row
  (dawn 0–⅛, day ⅛–0.57, dusk label slot, night 0.57–1, half-night 0.75–1) measured from the original overlays.
- CalendarTable.svelte — weekly calendar grid shared by false-passover-doctrine Content1 (JSON "Table 29"),
  Content2 (JSON "Table 2", identical geometry) and Slide1 (JSON "Table 3", 7-column Mon–Sun variant). Takes a `grid`.
- CalendarBlock.svelte — fills a column band of the same `grid` with a Rect and/or centered text, so the
  6am / day / 6pm / night overlays are flush with the cell borders. `step` / `textStep` keep the JSON sub-step order.

## Notes
- Slide 17 (jeremiah-7) static corner box hyperlink → slide 13 converted to `clickTo="passover/high-sabbath"` + `returnHere`.
- Slide 19 "Tradition" link (hyperlink → slide 18) converted to `clickTo="passover/false-passover-doctrine"` + `returnHere`.
- Scripture link sidebars on slides 18/19 converted to `clickTo` + `returnHere` (optional links, excluded from auto-drill).
- Slide 1 countdown (seq 21–39, entrance/exit "after" chains): numbers 1–9 at steps 17–17.8 with
  `exitStep={18}` + `exitAnimate="fade"`; "10th" + "Lamb Taken" drill at step 17.9.
- Motion paths converted per path-animation skill: Slide 1 seq 20 (dy −39, 250ms) and seq 45 (dx −240, 1000ms);
  false-passover-doctrine Content2 seq 1 (dx −149, 1000ms).
- Exit effects seq 46/47 (slide 1): TextBox 70 (step 18) and TextBox 68 (step 19) exit at step 22.
