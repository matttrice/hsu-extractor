# Exodus — Svelte Route Map

Source: `14-Exodus.json` (32 slides, 28 custom shows).

## Main Presentation (3 top-level slides)

| Slide | Title | Route |
|-------|-------|-------|
| 1 | Israeli Bondage Foretold | `/exodus` (Slide1) |
| 2 | The Exodus | `/exodus` (Slide2) |
| 3 | Compare Salvation: Noah / Moses / Christ | `/exodus` (Slide3) |

## Custom Show → Linked Slide → Route

| custom_show.id | name | linked slides | Route |
|---:|---|---|---|
| 0 | Mark10 | 20 | `/exodus/mark-10-38` |
| 1 | Acts22.16-Baptisim | 25, 26 | `/exodus/acts-22-16` |
| 2 | manna-water | 24, 29 | `/exodus/manna-water` |
| 3 | Genesis15.4 | 8 | `/exodus/genesis-15-4` |
| 4 | Exodus14.29-30 | 17 | `/exodus/exodus-14-29` |
| 5 | Exodus4.22 | 9 | `/exodus/exodus-4-22` |
| 6 | GodsWrath-DeathAngel | 14 | `/exodus/exodus-11-4` |
| 7 | Exodus-Summary | 10, 11, 12 | `/exodus/exodus-summary` |
| 8 | 1Corinthians10.1-4 | 24, 29 | `/exodus/manna-water` (alias) |
| 9 | Ephesians2.8-9 | (empty) | `/exodus/ephesians-2-8` |
| 10 | Judgement-DeathSentence (alias) | 13 | `/exodus/exodus-12-12` |
| 11 | Blood-Atonement (alias) | 15 | `/exodus/exodus-12-13` |
| 12 | Judgement-DeathSentence | 13 | `/exodus/exodus-12-12` |
| 13 | GodsWrath-DeathAngel (alias) | 14 | `/exodus/exodus-11-4` |
| 14 | Blood-Atonement | 15 | `/exodus/exodus-12-13` |
| 15 | SalvationPlan | 16 | `/exodus/exodus-12-23` |
| 16 | 1Peter3.18-21 | 33 | `/exodus/1-peter-3-18` |
| 17 | Hebrews2.14-15-SinSlaves | 30 | `/exodus/hebrews-2-14` |
| 18 | Matthew4.8-9-RulerSatan | 19 | `/exodus/matthew-4-8` |
| 19 | Romans2.5-WrathofGod | 27 | `/exodus/romans-2-5` |
| 20 | Acts22.16-Baptisim (alias) | 25, 26 | `/exodus/acts-22-16` |
| 21 | 1Peter1.18-19 | 31 | `/exodus/1-peter-1-18` |
| 22 | 1Peter2.9-10 | 32 | `/exodus/1-peter-2-9` |
| 23 | Genesis15.4 (alias) | 8 | `/exodus/genesis-15-4` |
| 24 | BaptisimVsFaith | 22, 23 | `/exodus/baptism-vs-faith` |
| 25 | BaptismPhillipEunuch | (orphan) | `/exodus/acts-22-16` (mapped) |
| 26 | Wilderness-Summary | 4, 5, 6, 7 | `/exodus/wilderness-summary` |
| 27 | Mark10 (alias) | 20 | `/exodus/mark-10-38` |

## Notes & Duplicates
- IDs 10/12 → slide 13 (`exodus-12-12`)
- IDs 6/13 → slide 14 (`exodus-11-4`)
- IDs 11/14 → slide 15 (`exodus-12-13`)
- IDs 0/27 → slide 20 (`mark-10-38`)
- IDs 1/20 → slides 25, 26 (`acts-22-16`)
- IDs 3/23 → slide 8 (`genesis-15-4`)
- IDs 8/2 both contain slides 24 & 29 (manna-water)
- ID 9 (Ephesians2.8-9) is empty in the JSON; mapped to a standalone `/exodus/ephesians-2-8` Svelte route that renders the static Ephesians 2:8-9 scripture only (used as drill target from `baptism-vs-faith`).
- ID 25 (BaptismPhillipEunuch) has no linked_slides entries; routed to `/exodus/acts-22-16` since it is referenced from the same baptism-debate cluster.
- Linked slide 28 is not referenced by any custom show — no route created.

## Linked Slides → Standalone Routes (single-slide drills)
| linked_slide | Route |
|---:|---|
| 8 | `/exodus/genesis-15-4` |
| 9 | `/exodus/exodus-4-22` |
| 13 | `/exodus/exodus-12-12` |
| 14 | `/exodus/exodus-11-4` |
| 15 | `/exodus/exodus-12-13` |
| 16 | `/exodus/exodus-12-23` |
| 17 | `/exodus/exodus-14-29` |
| 18 | `/exodus/leviticus-1-3` |
| 19 | `/exodus/matthew-4-8` |
| 20 | `/exodus/mark-10-38` |
| 21 | `/exodus/acts-8-35` |
| 27 | `/exodus/romans-2-5` |
| 30 | `/exodus/hebrews-2-14` |
| 31 | `/exodus/1-peter-1-18` |
| 32 | `/exodus/1-peter-2-9` |
| 33 | `/exodus/1-peter-3-18` |

## CustomShowProviders (multi-slide drills)
| Route | Slides (linked) | Provider name |
|---|---|---|
| `/exodus/exodus-summary` | 10, 11, 12 | `exodus/exodus-summary` |
| `/exodus/wilderness-summary` | 4, 5, 6, 7 | `exodus/wilderness-summary` |
| `/exodus/manna-water` | 24, 29 | `exodus/manna-water` |
| `/exodus/acts-22-16` | 25, 26 | `exodus/acts-22-16` |
| `/exodus/baptism-vs-faith` | 22, 23 | `exodus/baptism-vs-faith` |
