# Tom & Pam's Iceland Adventure — Presentation Builder

A Python toolchain that generates a polished, personalized PowerPoint travel
guide for a September 8–18, 2026 Iceland road trip: **Reykjavík → the South
Coast (Vík) → the glacier region (Jökulsárlón) → back to Keflavík**.

The output is a 38-slide, 16:9 "Anchor Experience" deck — one defining hike
or place per day rather than a checklist of attractions — that works both as
a planning document (itinerary, hotel plan, practical notes) and a printable
roadbook (per-stop maps, GPS coordinates, visit times, safety notes) — plus a
matching PDF, an image/map credit list, and a validation report.

## Anchor Experience itinerary redesign

**[`ANCHOR_EXPERIENCE_ITINERARY.md`](./ANCHOR_EXPERIENCE_ITINERARY.md)**
contains a from-scratch research pass and itinerary redesign for hikers who
want one memorable "Anchor Experience" per day instead of a checklist of
attractions — researched hikes near Vík, between Vík and Skaftafell, and
near Skaftafell/Jökulsárlón, each with distance, elevation, difficulty,
crowd level, and a note on whether it fits a moderate, non-technical hiking
style (3–6 miles, no scrambling, no ropes, no river fords). It ends with a
sorted comparison table and a revised day-by-day itinerary.

This redesign is now the deck's default content. `data/itinerary.json`,
`data/locations.json`, `data/sources.json`, and `data/image_credits.json`
were all updated to match, five new researched anchor hikes got their own
photos and maps (Reynisfjall Ridge Walk, Þakgil, Systrafoss & Systravatn,
Múlagljúfur, Vestrahorn & Stokksnes), the Golden Circle was demoted to a
clearly optional alternative, and Kvernufoss / a dedicated Skógafoss stop
were dropped in favor of the "one waterfall pairing" (Seljalandsfoss &
Gljúfrabúi). `scripts/build_presentation.py` builds this Anchor Experience
edition end to end; there is no separate "old" deck to choose between.

## What gets produced

Running the full pipeline produces, in `output/`:

| File | Description |
|---|---|
| `Tom_and_Pam_Iceland_Adventure_2026.pptx` | The final PowerPoint, 16:9, 38 slides |
| `Tom_and_Pam_Iceland_Adventure_2026.pdf` | PDF export of the same deck |
| `image_credits.txt` | Every photo & map source, photographer, license, URL, access date |
| `validation_report.txt` | Automated QA report (slide count, missing assets, placeholder scan, etc.) |

## Project structure

```
project/
    assets/
        reddit/              # (intentionally empty — no Reddit images are used)
        sourced_photos/      # Downloaded Wikimedia Commons photos (+ cropped/ cache)
        maps/                # Generated OpenStreetMap-based map PNGs
        icons/               # (reserved; the deck deliberately avoids icon clutter)
    data/
        itinerary.json       # Authoritative day-by-day trip structure
        locations.json       # Per-location facts: description, safety, GPS, etc.
        image_credits.json   # Machine-readable photo credit records
        sources.json         # Research sources grouped by topic
    output/
        Tom_and_Pam_Iceland_Adventure_2026.pptx
        Tom_and_Pam_Iceland_Adventure_2026.pdf
        image_credits.txt
        validation_report.txt
    scripts/
        wikimedia_utils.py       # Wikimedia Commons API + licensed download helpers
        image_utils.py           # WebP→JPEG conversion, aspect-safe cropping
        map_utils.py             # OpenStreetMap static maps + OSRM route rendering
        extract_images.py        # Downloads/curates all source photos + credits
        generate_maps.py         # Renders every map used in the deck
        deck_theme.py            # Colors, fonts, geometry, low-level draw helpers
        deck_helpers.py          # Slide-type builders (cover, location, route map, ...)
        build_presentation.py    # Assembles the full deck from the JSON data
        write_credits_txt.py     # Renders output/image_credits.txt from the JSON data
        validate_presentation.py # QA checks + output/validation_report.txt
    README.md
```

The code is intentionally modular: `build_presentation.py` is a short,
readable script that just calls slide-builder functions in `deck_helpers.py`
in itinerary order; all styling lives in `deck_theme.py`; all image/map
generation is separate from slide assembly so any piece can be re-run on its
own.

## Setup

Requires Python 3.10+ and, for PDF export, LibreOffice.

```bash
python3 -m venv venv
source venv/bin/activate
pip install python-pptx Pillow requests staticmap
```

(If you already have a `venv/` in this repo, just `source venv/bin/activate`.)

For PDF export you also need LibreOffice on the system (`libreoffice` or
`soffice` on the PATH). On Debian/Ubuntu:

```bash
sudo apt-get install -y libreoffice
```

## How to rebuild the presentation

The full pipeline, in order (each step can be skipped if its output already
exists and hasn't changed):

```bash
source venv/bin/activate

# 1. Download/curate all source photographs from Wikimedia Commons
python3 scripts/extract_images.py

# 2. Render every map (location pins, area clusters, driving routes)
python3 scripts/generate_maps.py

# 3. Build the PowerPoint from data/*.json + assets/
python3 scripts/build_presentation.py

# 4. Export to PDF
libreoffice --headless --convert-to pdf --outdir output \
    output/Tom_and_Pam_Iceland_Adventure_2026.pptx

# 5. Regenerate the human-readable credit list
python3 scripts/write_credits_txt.py

# 6. Run the QA checks and write the validation report
python3 scripts/validate_presentation.py
```

If you only changed slide content/layout (not photos or maps), you can skip
straight to step 3.

### Notes on speed/reliability

- `extract_images.py` talks to the live Wikimedia Commons API and CDN. It
  retries on `429`/network errors with exponential backoff and uses a
  browser-like `User-Agent` (Wikimedia's CDN blocks generic ones). Already
  downloaded files are skipped unless you pass `--force`.
- `generate_maps.py` calls the public OSRM demo routing server to get
  real road-following route geometry for driving-day maps. If that service
  is unreachable, `map_utils.py` falls back to a straight line between
  stops rather than failing — check `validation_report.txt` (section 3) to
  see whether the fallback was used on your most recent build.

## How to replace a photo

1. Drop the new source image (JPEG/PNG/WebP all work) somewhere handy.
2. If it needs the same credit-tracking treatment as the rest of the deck,
   add an entry to the `IMAGE_MANIFEST` list in `scripts/extract_images.py`
   (Commons file title + destination slug), then run:
   ```bash
   python3 scripts/extract_images.py --force
   ```
   This downloads the file, verifies its license, and updates
   `data/image_credits.json` automatically.
3. If you're supplying your own already-licensed file directly (skipping
   Wikimedia), just save it as `assets/sourced_photos/<slug>.jpg` and add a
   matching entry to `data/image_credits.json` by hand.
4. Delete any stale cached crops for that slug in
   `assets/sourced_photos/cropped/` (or just delete the whole folder — it
   regenerates automatically), then rebuild:
   ```bash
   rm -rf assets/sourced_photos/cropped
   python3 scripts/build_presentation.py
   ```

Cropping is aspect-ratio-safe and never stretches an image — see
`image_utils.compute_crop_box()` / `crop_to_ratio()`. Pass a `focus=(x, y)`
fraction (0–1) into `location_slide(...)` / `add_photo(...)` calls in
`build_presentation.py` if the default center-crop cuts off the main subject.

## How to update itinerary information

- **Day-by-day plan, hotel plan:** edit `data/itinerary.json`. Each day has
  `day_number`, `date`, `title`, `summary`, `items`, `overnight`, and
  `region`. The trip-at-a-glance table and section-divider "overnight" notes
  are generated directly from this file.
- **Per-location facts** (description, why-visit, visit time, difficulty,
  parking, restrooms, safety, photography tip, GPS, planned/optional status):
  edit the matching object in `data/locations.json`. Keep text compact — the
  location-slide layout sizes itself to the text, but very long safety/why-go
  paragraphs will still push a slide past a comfortable one-page layout.
- After editing either file, just re-run:
  ```bash
  python3 scripts/build_presentation.py
  ```
  No other regeneration is needed unless you also changed a location's
  coordinates (see below) or added a brand-new location/photo.

## How to regenerate maps

Map coordinates and zoom levels live in `scripts/generate_maps.py`
(`PIN_MAPS` list) and in the `Stop(...)` calls inside
`build_cluster_maps()` / `build_route_maps()`. To change a marker's
position, zoom level, or a route's stops:

1. Edit the relevant list/`Stop(...)` call in `scripts/generate_maps.py`.
2. Re-run:
   ```bash
   python3 scripts/generate_maps.py
   ```
   This overwrites the PNGs in `assets/maps/`.
3. Rebuild the deck so it picks up the new map images:
   ```bash
   python3 scripts/build_presentation.py
   ```

All maps are built from live OpenStreetMap tile data (via the `staticmap`
library) with "© OpenStreetMap contributors" burned into the image, and
driving-route lines are computed with OSRM over the real OpenStreetMap road
network — not straight lines across mountains or water.

## How to export to PDF

```bash
libreoffice --headless --convert-to pdf --outdir output \
    output/Tom_and_Pam_Iceland_Adventure_2026.pptx
```

If `libreoffice` isn't on your PATH, try `soffice` instead — it's the same
binary on most Linux distributions.

## Validation

`scripts/validate_presentation.py` re-opens the built `.pptx` and checks:

- The file opens successfully and the slide count is in the 25–40 target range
  (raised from 25–35 for the Anchor Experience edition, which deliberately
  adds five extra researched-hike slides plus a philosophy slide).
- Every credited photo file exists on disk; no Reddit-sourced images are used.
- No literal "map placeholder" or other filler text remains anywhere.
- Every itinerary day (Sep 8–18) is referenced somewhere in the deck.
- The Golden Circle is explicitly labeled optional.
- No shape's bounding box falls outside the slide canvas (a mechanical proxy
  for gross layout errors — true text-overflow was additionally confirmed by
  rendering the deck to PNG and reviewing every slide by eye during
  development).
- A single consistent font family is used throughout.

It writes a full report to `output/validation_report.txt`. Re-run it any
time after `build_presentation.py`:

```bash
python3 scripts/validate_presentation.py
```

## Design notes

- **Palette:** deep charcoal, slate blue, glacier blue, soft gray, off-white,
  with small moss-green and volcanic-rock accents — see the constants at the
  top of `scripts/deck_theme.py`.
- **Font:** Aptos throughout (falls back gracefully to a standard Windows
  sans-serif if Aptos isn't installed — no decorative or script fonts).
- **Photos:** large, aspect-ratio-preserving crops with a subtle credit line;
  never stretched. Preferred source order was Wikimedia Commons (used
  exclusively here, all under verifiable CC/public-domain licenses) — no
  images were scraped from Reddit or general Google Images results.
- **Maps:** every major location slide has a real, generated OpenStreetMap
  locator map inset directly in the photo frame; every route day has a full
  numbered driving-route map with optional stops visually distinguished.
- **Optional vs. planned:** every location slide carries a small "Planned" or
  "Optional" pill; the Golden Circle and the two flexible days are called out
  explicitly as non-fixed choices, consistent with the actual itinerary.
- **Pacing:** the deck reflects the itinerary as given — two optional days
  (Golden Circle, Blue Lagoon) and two flexible days (Sep 13, Sep 16) are
  presented as legitimate "choose what fits the weather" days, not filled
  with extra sightseeing to pad the slide count.

## Known limitations / things to recheck before the trip

See `output/validation_report.txt` and `data/sources.json` for the full
list, but in short: hotel names are *known lodging possibilities*, not
confirmed bookings; Sky Lagoon hours, Jökulsárlón boat-tour availability,
Blue Lagoon booking, and all road/weather conditions are seasonal/dynamic
and are flagged in the deck for a recheck close to the September 2026 travel
date (safetravel.is, road.is, en.vedur.is).
