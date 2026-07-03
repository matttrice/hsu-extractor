# Tabernacle - Route-to-Slide Mapping

## Route → JSON Linked Slide
- altar-of-burnt-offerings/ → Linked Slide 26 (custom show 7: AltarofBurntOfferings) — contains drillTo → cain-abel-offerings (returnHere)
- altar-of-incense/ → CustomShowProvider (Linked Slides 15, 16, 17) — custom show 3
- cain-abel-offerings/ → Linked Slide 27 (custom show 0: Cain_Abel_Offerings)
- exodus-25-8/ → Linked Slide 13 (Exodus 25:8-9 scripture)
- galatians-3-26/ → Linked Slide 28 (custom show 5: Galatians3.26-29)
- hebrews-8-1/ → Linked Slide 14 (Hebrews 8:1-6, 10:1, 9:24 scripture)
- hebrews-9-11/ → Linked Slide 29 (custom show 4: Hebrews9.11-12)
- hebrews-10-19/ → Main Slide 30 via Content.svelte (custom show 10: Hebrews10.19-22) — cross-route shared with Slide13
- hebrews-9-1/ → Main Slide 31 via Content.svelte (custom show 11: Hebrews9.1-10) — cross-route shared with Slide14
- holy-garments/ → Linked Slide 24 (custom show 9: HolyGarments)
- lampstand/ → CustomShowProvider (Linked Slides 18, 19) — custom show 2
- laver-bowl/ → Linked Slide 25 (custom show 8: LaverBowl)
- sanctuary-utensils/ → Linked Slide 23 (custom show 6: SanctuaryUtensils)
- table-of-shewbread/ → CustomShowProvider (Linked Slides 20, 21, 22) — custom show 1; Linked 22 contains nested drillTo → sanctuary-utensils (returnHere)

## Main Slides
- Slide1.svelte → JSON slides[0] (slide_number 1) — Intro: scripture refs to Exodus 25 and Hebrews
- Slide2.svelte → JSON slides[1] (slide_number 2) — Why physical Tabernacle? Hebrews 9 quotes
- Slide3.svelte → JSON slides[2] (slide_number 3) — Tabernacle diagram with all furniture drillTos
- Slide4.svelte → JSON slides[3] (slide_number 4) — "Examples of re-arranging God's furniture" intro (links to Slide6)
- Slide5.svelte → JSON slides[4] (slide_number 5) — Baptism / Holy Spirit / Faith order (motion paths + exits)
- Slide6.svelte → JSON slides[5] (slide_number 6) — Continuation of order example (motion paths + exits)
- Slide7.svelte → JSON slides[6] (slide_number 7) — Tabernacle furniture rearrangement (exits)
- Slide8.svelte → JSON slides[7] (slide_number 8) — Furniture cleared examples (exits)
- Slide9.svelte → JSON slides[8] (slide_number 9) — Money/giving with Holy Place (motion paths)
- Slide10.svelte → JSON slides[9] (slide_number 10) — 2 Corinthians 9:4-7 application
- Slide11.svelte → JSON slides[10] (slide_number 11) — Strange fire / Leviticus 10 application
- Slide12.svelte → JSON slides[11] (slide_number 12) — End of Lesson
- Slide13.svelte → JSON slides[12] (slide_number 30) — Hebrews 10:19-22 (uses hebrews-10-19/Content.svelte)
- Slide14.svelte → JSON slides[13] (slide_number 31) — Hebrews 9:1-10 (uses hebrews-9-1/Content.svelte)
