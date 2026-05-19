# Jacob's Name - Route-to-Slide Mapping

## Route → JSON Linked Slide
- `jacobs-name/2-kings-2-11-12/` → Slide 5 (linked_slides["5"]) — cross-route Content.svelte (also imported by translation/ CustomShowProvider)
- `jacobs-name/exodus-3-13/` → Slide 3 (linked_slides["3"]) — single-slide custom show `Exodus3.13` (id=3)
- `jacobs-name/genesis-32-24-30/` → Slide 2 (linked_slides["2"]) — direct slide drill from Slide1 static link
- `jacobs-name/names/` → Slide 8 (linked_slides["8"]) — single-slide custom show `Names` (id=1)
- `jacobs-name/sonship/` → CustomShowProvider (Slides 7, 6) — custom show `Sonship` (id=0)
  - Content1.svelte → Slide 7 (Galatians 4, Romans 8, Philippians 4, John 1)
  - Content2.svelte → Slide 6 (Acts 4:10-12 with reveal sequence)
- `jacobs-name/translation/` → CustomShowProvider (Slides 4, 5) — custom show `Translation` (id=2)
  - Content1.svelte → Slide 4 (Genesis 3, 5, 6, 18)
  - Content2 → imported from `../2-kings-2-11-12/Content.svelte` (Slide 5: 2 Kings, Matthew, Luke, Acts)

## Main Slides
- `slides/Slide1.svelte` → JSON `slides[0]` (slide_number 1) — "Jacob's Name Change"
