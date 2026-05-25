# Joseph's Dream — Svelte Route Map

Source JSON: `extracted/13-Josephs_Dream/13-Josephs_Dream.json`
Target presentation: `mbs/src/routes/josephs-dream/`

## Top-level presentation

| Route | Source | Notes |
|---|---|---|
| `josephs-dream/` | `slides[0]` (`slide_number` 1) | `+page.svelte` + `slides/Slide1.svelte`, 22 click steps |

## Drill routes (custom shows)

| Custom show id | Name | Linked slide(s) | Route | Drill source step |
|---|---|---|---|---|
| 3 | Genesis37.5-11 | 4 | `josephs-dream/genesis-37-5/` | Slide1 step 1 |
| 4 | Revelation12.1-6 | 15 | `josephs-dream/revelation-12-1/` | Slide1 step 5 |
| 0 | Micah5.2-5 | 7 | `josephs-dream/micah-5-2/` | Slide1 step 9 |
| 2 | Psalm2.7-9 | 6 | `josephs-dream/psalm-2-7/` | Slide1 step 12 |
| 1 | Matthew2.13-17 | 8 | `josephs-dream/matthew-2-13/` | Slide1 step 16 |
| 11 | Revelation12.6+13+17 | 14 | `josephs-dream/revelation-12-6/` | Slide1 step 17 |
| 10 | TestOfTheWilderness | 3 | `josephs-dream/test-of-the-wilderness/` | Slide1 step 21 |

## Nested drills from `test-of-the-wilderness`

| Custom show id | Name | Linked slide | Route |
|---|---|---|---|
| 7 | Hebrews3.7-10+15-17 | 13 | `josephs-dream/hebrews-3-8/` |
| 5 | 1Thes2.3-6 | 11 | `josephs-dream/1-thessalonians-2-3/` |
| 6 | 2Tim2.14-17 | 12 | `josephs-dream/2-timothy-2-14/` |
| 8 | 1Cor10.1-12 | 9 | `josephs-dream/1-corinthians-10-1/` |
| 9 | Deuteronomy8.1-2 | 5 | `josephs-dream/deuteronomy-8-1/` |

## Skipped / orphaned linked slides

| Slide | Reason |
|---|---|
| `linked_slides[2]` ("End of Lesson") | No incoming hyperlink; lesson terminus |
| `linked_slides[10]` (Ephesians 5:22-23) | Not referenced by any custom_show or slide hyperlink in JSON |

## Assets

- `mbs/static/export/13-Josephs_Dream/image1.png` — BirthWaterLine (static on main slide right-side birth diagram)
