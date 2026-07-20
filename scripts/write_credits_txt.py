"""Generate the human-readable output/image_credits.txt from
data/image_credits.json (photos) and data/sources.json (maps + research).

Run:
    python3 scripts/write_credits_txt.py
"""
from __future__ import annotations

import json
import os
import sys

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_ROOT = os.path.dirname(SCRIPT_DIR)
DATA_DIR = os.path.join(PROJECT_ROOT, "data")
OUTPUT_DIR = os.path.join(PROJECT_ROOT, "output")
OUT_PATH = os.path.join(OUTPUT_DIR, "image_credits.txt")


def load_json(name):
    with open(os.path.join(DATA_DIR, name)) as f:
        return json.load(f)


def main():
    credits = load_json("image_credits.json")
    sources = load_json("sources.json")

    lines = []
    lines.append("TOM & PAM'S ICELAND ADVENTURE - IMAGE & MAP CREDITS")
    lines.append("September 8-18, 2026")
    lines.append("=" * 78)
    lines.append("")
    lines.append("All photographs below are sourced from Wikimedia Commons under a")
    lines.append("verifiable, reusable Creative Commons or public-domain license. No")
    lines.append("images were taken from Reddit, Google Images, or any site without a")
    lines.append("clear reuse license. Photographer/uploader names are shown exactly as")
    lines.append("credited on the Commons file page.")
    lines.append("")
    lines.append("-" * 78)
    lines.append("PHOTOGRAPHS")
    lines.append("-" * 78)

    for c in credits["images"]:
        lines.append("")
        lines.append(f"Location:        {c['location_name']}")
        lines.append(f"Used as:          assets/sourced_photos/{os.path.basename(c['file_path'])}")
        lines.append(f"Commons file:    {c['commons_title']}")
        lines.append(f"Photographer:    {c['artist']}")
        lines.append(f"License:         {c['license']}")
        lines.append(f"Source URL:      {c['source_url']}")
        lines.append(f"Original size:   {c['width']} x {c['height']} px")
        lines.append(f"Date accessed:   {c['date_accessed']}")

    if credits.get("failures"):
        lines.append("")
        lines.append("-" * 78)
        lines.append("IMAGES THAT COULD NOT BE DOWNLOADED (not used in the final deck)")
        lines.append("-" * 78)
        for f in credits["failures"]:
            lines.append(f"  - {f.get('slug')} ({f.get('title', 'n/a')}): {f.get('reason')}")

    lines.append("")
    lines.append("-" * 78)
    lines.append("MAPS")
    lines.append("-" * 78)
    lines.append("")
    lines.append("All maps in this presentation (location locator maps, area/cluster maps,")
    lines.append("and daily driving-route maps) are generated from OpenStreetMap map tile")
    lines.append("data and OpenStreetMap road-network data, rendered with the open-source")
    lines.append("'staticmap' Python library. Driving routes are calculated with the OSRM")
    lines.append("(Open Source Routing Machine) routing engine over the OpenStreetMap road")
    lines.append("network, so route lines follow real roads (e.g. Route 1 / Hringvegur)")
    lines.append("rather than straight lines across mountains or water.")
    lines.append("")
    lines.append("Every map image includes a small on-image attribution line reading")
    lines.append('"(c) OpenStreetMap contributors", as required by the OpenStreetMap')
    lines.append("license (https://www.openstreetmap.org/copyright).")
    lines.append("")
    lines.append("Map tile source:   https://www.openstreetmap.org/copyright")
    lines.append("Geocoding source:  https://nominatim.openstreetmap.org/")
    lines.append("Routing source:    https://project-osrm.org/")

    lines.append("")
    lines.append("-" * 78)
    lines.append("RESEARCH SOURCES BY TOPIC")
    lines.append("-" * 78)
    for topic in sources["research_sources"]:
        lines.append("")
        lines.append(f"Topic:     {topic['topic']}")
        lines.append(f"Accessed:  {topic['accessed']}")
        for url in topic["sources"]:
            lines.append(f"     - {url}")

    lines.append("")
    lines.append("-" * 78)
    lines.append("NOTES")
    lines.append("-" * 78)
    for note in sources.get("notes", []):
        lines.append(f"  - {note}")

    lines.append("")

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    with open(OUT_PATH, "w") as f:
        f.write("\n".join(lines) + "\n")
    print(f"Wrote {OUT_PATH}")


if __name__ == "__main__":
    sys.exit(main())
