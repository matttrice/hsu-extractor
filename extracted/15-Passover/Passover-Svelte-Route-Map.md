# Passover — Svelte Route Map

Source JSON: `extracted/15-Passover/15-Passover.json`

## Main Presentation Slides

| Slide | JSON Source | Route File |
|-------|-------------|------------|
| 1 | `slides[0]` (slide_number 1) — Passover overview/diagram | `mbs/src/routes/passover/slides/Slide1.svelte` |
| 2 | `slides[1]` (slide_number 2) — NOAH/HAM/CUSH/SEMIRAMIS family tree | `mbs/src/routes/passover/slides/Slide2.svelte` |
| 3 | `slides[2]` (slide_number 3) — Semiramis/Easter/Ishtar | `mbs/src/routes/passover/slides/Slide3.svelte` |
| 4 | `slides[3]` (slide_number 4) — TAMMUZ pagan worship | `mbs/src/routes/passover/slides/Slide4.svelte` |
| 5 | `slides[4]` (slide_number 5) — End of Lesson | `mbs/src/routes/passover/slides/Slide5.svelte` |

Top-level entry: `mbs/src/routes/passover/+page.svelte` (PresentationProvider, name="passover", slideCount=5)

## Drill Routes (from `custom_shows` and `linked_slides`)

| custom_show | name | linked_slides | Route | Type |
|-------------|------|---------------|-------|------|
| 0 | Matthew28 | [8] | `passover/matthew-28` | single-slide |
| 1 | Matthew27 | [11] | `passover/matthew-27` | single-slide |
| 2 | John19 | [10] | `passover/john-19-31` | single-slide |
| 3 | 1Corinthians5 | [9] | `passover/1-corinthians-5` | single-slide |
| 4 | Exodus12 | [6] | `passover/exodus-12` | single-slide |
| 5 | Ezekiel8 | [16] | `passover/ezekiel-8` | single-slide |
| 6 | Jeremiah7 | [17] | `passover/jeremiah-7` | single-slide |
| 7 | DayOfWeekDoctrines | [18, 19] | `passover/day-of-week-doctrines` | CustomShowProvider (Content1, Content2) |
| 8 | HighSabbath | [13, 14, 15] | `passover/high-sabbath` | CustomShowProvider (Content1, Content2, Content3) |
| 9 | Matthew12 | [7] | `passover/matthew-12` | single-slide |
| 10 | Matthew26OurPassoverLamb | [12] | `passover/matthew-26` | single-slide |

## Notes

- Slide 1 contains all hyperlink anchors that drill into the routes above.
- Slide 1 has two motion-path animations: seq 19 (Lamb Taken text rises 39px) and seq 36 (Line 33 arrow slides 240px left).
- Slide 4 contains drill anchors to `ezekiel-8` (Rounded Rectangle 15) and `jeremiah-7` (Rounded Rectangle 14, and ISHTAR sacred cakes box).
- Slide 17 (`linked_slides[17]`, jeremiah-7) contains a small clickable rectangle that drills to `passover/high-sabbath`.
- The Day-of-Week-Doctrines CustomShowProvider sidebar hyperlinks (Exodus 12, 1Cor 5:6-7, Matthew 12/27/28, John 19:31) use `clickTo` + `returnHere` so they stay clickable across both slides without disturbing the main click sequence.
- Slide 19 of Day-of-Week-Doctrines had an internal "Tradition" hyperlink back to slide 18; rendered as plain static title to avoid drill re-entry loop.

## Images

Copied to `mbs/static/images/passover/`:
- image1.png (Baal_2)
- image2.jpeg (Semiramis Queen of Heaven)
- image2.png (additional)
- image3.jpeg (Egg from Moon)
- image4.jpeg (Ishtar Queen of Heaven)
- image5.jpeg (Tammuz)
- image6.jpeg (Angel of Death Passover)
