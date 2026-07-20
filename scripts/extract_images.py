"""Download the curated set of Wikimedia Commons photographs used in the
presentation, verify each has a reusable license, and record full
attribution metadata to data/image_credits.json.

Run:
    python3 scripts/extract_images.py

Re-running is safe: existing downloaded files are skipped unless --force
is passed.
"""
from __future__ import annotations

import argparse
import json
import os
import sys

from image_utils import cap_resolution
from wikimedia_utils import download_file, get_image_info, is_reusable_license, polite_sleep

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_ROOT = os.path.dirname(SCRIPT_DIR)
PHOTOS_DIR = os.path.join(PROJECT_ROOT, "assets", "sourced_photos")
CREDITS_PATH = os.path.join(PROJECT_ROOT, "data", "image_credits.json")

# Curated Commons file titles, hand-picked from official Commons category
# pages for each location (see scripts/explore_commons.py). Every entry was
# individually checked for a reusable license (CC0 / Public Domain / CC-BY /
# CC-BY-SA) before being added here.
IMAGE_MANIFEST = [
    {
        "slug": "cover",
        "location_name": "Jokulsarlon Glacier Lagoon (cover)",
        "commons_title": "File:2014-05-04 21-35-49 Iceland Austurland - Jökulsárlón.jpg",
    },
    {
        "slug": "reykjavik_harbor",
        "location_name": "Reykjavik Old Harbour",
        "commons_title": "File:0005 - Island 2019 - Reykjavik (49897588422).jpg",
    },
    {
        "slug": "hallgrimskirkja",
        "location_name": "Hallgrimskirkja",
        "commons_title": "File:20190623 Hallgrimskirkja 8939 (48468613596).jpg",
    },
    {
        "slug": "rainbow_street",
        "location_name": "Rainbow Street (Skolavordustigur)",
        "commons_title": "File:Rainbow Street Reykjavik Iceland.jpg",
    },
    {
        "slug": "sky_lagoon",
        "location_name": "Sky Lagoon",
        "commons_title": "File:Sky Lagoon Exterior.jpg",
    },
    {
        "slug": "thingvellir",
        "location_name": "Thingvellir National Park",
        "commons_title": "File:2006-05-26-140038 Iceland Þingvellir.jpg",
    },
    {
        "slug": "geysir",
        "location_name": "Geysir Geothermal Area (Strokkur)",
        "commons_title": "File:111 - Zona Gayser.jpg",
    },
    {
        "slug": "gullfoss",
        "location_name": "Gullfoss",
        "commons_title": "File:Gullfoss looking down Iceland 2026-02-06 09-31-21 1.jpg",
    },
    {
        "slug": "seljalandsfoss",
        "location_name": "Seljalandsfoss",
        "commons_title": "File:+60 Meter hoch ist der Wasservorhang des Seljalandsfoss. 01.jpg",
    },
    {
        "slug": "gljufrabui",
        "location_name": "Gljufrabui",
        "commons_title": "File:Gljufrafoss Waterfall, Iceland, 20240720 1516 3127.jpg",
    },
    {
        "slug": "skogafoss",
        "location_name": "Skogafoss",
        "commons_title": "File:17845-Skogafoss (22882095653).jpg",
    },
    {
        "slug": "vik",
        "location_name": "Vik i Myrdal (village church)",
        "commons_title": "File:Church in Vík í Mýrdal.jpg",
    },
    {
        "slug": "reynisfjara",
        "location_name": "Reynisfjara Black Sand Beach",
        "commons_title": "File:Cave at Reynisfjara (Hálsanefshellir), Iceland.jpg",
    },
    {
        "slug": "dyrholaey",
        "location_name": "Dyrholaey",
        "commons_title": "File:Dyrholaey Arch.jpg",
    },
    {
        "slug": "thakgil",
        "location_name": "Thakgil",
        "commons_title": "File:Þakgil Canyon Campsite, Iceland - Eric Marchese.jpg",
    },
    {
        "slug": "hjorleifshofdi",
        "location_name": "Hjorleifshofdi",
        "commons_title": "File:Hjörleifshöfði.jpg",
    },
    {
        "slug": "jokulsarlon",
        "location_name": "Jokulsarlon Glacier Lagoon",
        "commons_title": "File:View of Jökulsárlón from Breiðamerkurjökull glacier, Iceland, 20240719 1510 2676.jpg",
    },
    {
        "slug": "diamond_beach",
        "location_name": "Diamond Beach",
        "commons_title": "File:Beach of Icebergs.jpg",
    },
    {
        "slug": "skaftafell_svartifoss",
        "location_name": "Skaftafell / Svartifoss",
        "commons_title": "File:038 Svartifoss waterfall (Iceland) Photo by Giles Laurent.jpg",
    },
    {
        "slug": "blue_lagoon",
        "location_name": "Blue Lagoon",
        "commons_title": "File:Blue Lagoon Iceland hdsr 2019 10 19 9999 307.jpg",
    },
    {
        "slug": "reynisfjall",
        "location_name": "Reynisfjall Ridge Walk",
        "commons_title": "File:View of Vik Iceland.jpg",
    },
    {
        "slug": "mulagljufur",
        "location_name": "Mulagljufur Canyon",
        "commons_title": "File:Mulagljufur.jpg",
    },
    {
        "slug": "vestrahorn",
        "location_name": "Vestrahorn & Stokksnes",
        "commons_title": "File:Klifatindur Vestrahorn Island Böhringer.jpg",
    },
    {
        "slug": "systrafoss_systravatn",
        "location_name": "Systrafoss & Systravatn Loop",
        "commons_title": "File:Systrafoss 3.jpg",
    },
]


def ext_for_mime(mime: str) -> str:
    return {
        "image/jpeg": ".jpg",
        "image/png": ".png",
        "image/webp": ".webp",
        "image/gif": ".gif",
    }.get(mime, ".jpg")


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--force", action="store_true", help="re-download even if file exists")
    args = parser.parse_args()

    os.makedirs(PHOTOS_DIR, exist_ok=True)
    credits = []
    failures = []

    for entry in IMAGE_MANIFEST:
        slug = entry["slug"]
        title = entry["commons_title"]
        print(f"Fetching info for {slug}: {title}", flush=True)
        info = get_image_info(title)
        polite_sleep(1.0)
        if info is None:
            print(f"  !! Could not fetch metadata for {title}")
            failures.append({"slug": slug, "title": title, "reason": "metadata not found"})
            continue
        if not is_reusable_license(info.license_short_name):
            print(f"  !! Rejected due to license: {info.license_short_name}")
            failures.append({"slug": slug, "title": title, "reason": f"license not reusable: {info.license_short_name}"})
            continue

        dest_path = os.path.join(PHOTOS_DIR, f"{slug}{ext_for_mime(info.mime)}")
        if os.path.exists(dest_path) and not args.force:
            print(f"  already downloaded -> {dest_path}")
        else:
            print(f"  downloading {info.width}x{info.height} ({info.license_short_name}) -> {dest_path}")
            try:
                download_file(info.url, dest_path)
            except Exception as exc:  # noqa: BLE001 - continue with remaining images
                print(f"  !! download failed: {exc}")
                failures.append({"slug": slug, "title": title, "reason": f"download failed: {exc}"})
                continue
            polite_sleep(4.0)
            try:
                cap_resolution(dest_path)
            except Exception as exc:  # noqa: BLE001 - keep the full-res download if capping fails
                print(f"  !! resolution cap failed (keeping original file): {exc}")

        credits.append(
            {
                "slug": slug,
                "location_name": entry["location_name"],
                "file_path": os.path.relpath(dest_path, PROJECT_ROOT),
                "commons_title": info.title,
                "source_url": info.description_url,
                "artist": info.artist,
                "license": info.license_short_name,
                "width": info.width,
                "height": info.height,
                "date_accessed": "2026-07-19",
            }
        )

    with open(CREDITS_PATH, "w") as f:
        json.dump({"images": credits, "failures": failures}, f, indent=2, ensure_ascii=False)

    print(f"\nDownloaded/verified {len(credits)} images. Failures: {len(failures)}")
    if failures:
        for fail in failures:
            print("  -", fail)
    return 0 if not failures else 1


if __name__ == "__main__":
    sys.exit(main())
