"""Generate every map image used in the presentation: single-location
locator maps, small multi-point area/cluster maps, and numbered driving
route maps that follow real roads (via OSRM) between stops.

Run:
    python3 scripts/generate_maps.py
"""
from __future__ import annotations

import os
import sys

from map_utils import Stop, render_location_pin_map, render_route_map

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_ROOT = os.path.dirname(SCRIPT_DIR)
MAPS_DIR = os.path.join(PROJECT_ROOT, "assets", "maps")

KEF = (63.9950, -22.6239)
REYKJAVIK = (64.1466, -21.9426)
VIK = (63.4188, -19.0055)
JOKULSARLON = (64.0783, -16.2274)

PIN_MAPS = [
    ("reykjavik_harbor", 64.1517, -21.9421, 13),
    ("hallgrimskirkja", 64.1418, -21.9267, 14),
    ("thingvellir", 64.2591, -21.1213, 12),
    ("geysir", 64.3138, -20.2995, 13),
    ("gullfoss", 64.3145, -20.1496, 13),
    ("seljalandsfoss", 63.6155, -19.9882, 13),
    ("gljufrabui", 63.6208, -19.9863, 14),
    ("skogafoss", 63.5321, -19.5113, 13),
    ("dyrholaey", 63.3988, -19.1266, 12),
    ("reynisfjara", 63.4044, -19.0588, 12),
    ("jokulsarlon", 64.0783, -16.2274, 11),
    ("diamond_beach", 64.0431, -16.1782, 12),
    ("skaftafell_svartifoss", 64.0277, -16.9753, 12),
    ("blue_lagoon", 63.8792, -22.4443, 13),
    ("vik", 63.4188, -19.0055, 12),
    # Anchor Experience redesign additions
    ("reynisfjall", 63.42175, -19.01333, 13),
    ("mulagljufur", 64.0090, -16.3660, 13),
    ("vestrahorn", 64.2515, -14.9743, 12),
    ("systrafoss_systravatn", 63.7893, -18.0562, 13),
    ("fjadrargljufur", 63.7697, -18.1719, 13),
    ("thakgil", 63.5304, -18.8888, 13),
    ("hjorleifshofdi", 63.4151, -18.7434, 13),
]


def build_pin_maps():
    for slug, lat, lon, zoom in PIN_MAPS:
        out_path = os.path.join(MAPS_DIR, f"{slug}.png")
        print(f"Pin map: {slug} (zoom {zoom})")
        render_location_pin_map(lat, lon, out_path, zoom=zoom)


def build_cluster_maps():
    print("Cluster map: reykjavik_relaxed")
    render_route_map(
        [
            Stop(1, "Hallgrimskirkja", 64.1418, -21.9267),
            Stop(2, "Reykjavik Harbour", 64.1517, -21.9421),
            Stop(3, "Sky Lagoon", 64.1108, -21.9098, optional=True),
        ],
        os.path.join(MAPS_DIR, "reykjavik_relaxed.png"),
        width=1100,
        height=750,
    )

    print("Cluster map: vik_flexible (Day 6 anchor choice - Thakgil vs Hjorleifshofdi)")
    render_route_map(
        [
            Stop(1, "Vik", *VIK),
            Stop(2, "Thakgil", 63.5304, -18.8888),
            Stop(3, "Hjorleifshofdi", 63.4151, -18.7434),
        ],
        os.path.join(MAPS_DIR, "vik_flexible.png"),
        width=1200,
        height=820,
    )

    print("Cluster map: glacier_flexible (Day 9 anchor choice - Mulagljufur vs Vestrahorn)")
    render_route_map(
        [
            Stop(1, "Jokulsarlon area", *JOKULSARLON),
            Stop(2, "Mulagljufur Canyon", 64.0090, -16.3660),
            Stop(3, "Vestrahorn & Stokksnes (day-trip east)", 64.2515, -14.9743),
        ],
        os.path.join(MAPS_DIR, "glacier_flexible.png"),
        width=1280,
        height=820,
        route_label="Mulagljufur is a short drive; Vestrahorn is a full-day extension east via Hofn",
    )


def build_route_maps():
    print("Route map: overview")
    render_route_map(
        [
            Stop(1, "Keflavik", *KEF),
            Stop(2, "Reykjavik", *REYKJAVIK),
            Stop(3, "Vik", *VIK),
            Stop(4, "Jokulsarlon", *JOKULSARLON),
            Stop(5, "Keflavik", *KEF),
        ],
        os.path.join(MAPS_DIR, "overview_route.png"),
        width=1280,
        height=900,
        route_label="Route 1 (Hringvegur) and connecting roads",
    )

    print("Route map: golden circle")
    render_route_map(
        [
            Stop(1, "Reykjavik", *REYKJAVIK),
            Stop(2, "Thingvellir", 64.2591, -21.1213),
            Stop(3, "Geysir", 64.3138, -20.2995),
            Stop(4, "Gullfoss", 64.3145, -20.1496),
        ],
        os.path.join(MAPS_DIR, "golden_circle_route.png"),
        width=1200,
        height=820,
        route_label="Optional day plan",
    )

    print("Route map: reykjavik to vik (via the one waterfall pairing)")
    render_route_map(
        [
            Stop(1, "Reykjavik", *REYKJAVIK),
            Stop(2, "Seljalandsfoss & Gljufrabui", 63.6155, -19.9882),
            Stop(3, "Skogafoss", 63.5321, -19.5113, optional=True),
            Stop(4, "Vik", *VIK),
        ],
        os.path.join(MAPS_DIR, "reykjavik_to_vik_route.png"),
        width=1280,
        height=820,
        route_label="Route 1 (Hringvegur)",
    )

    print("Route map: vik to the glacier region (via Systrafoss & Systravatn)")
    render_route_map(
        [
            Stop(1, "Vik", *VIK),
            Stop(2, "Systrafoss & Systravatn", 63.7893, -18.0562),
            Stop(3, "Fjadrargljufur Canyon", 63.7697, -18.1719, optional=True),
            Stop(4, "Jokulsarlon", *JOKULSARLON),
            Stop(5, "Diamond Beach", 64.0431, -16.1782),
        ],
        os.path.join(MAPS_DIR, "vik_to_jokulsarlon_route.png"),
        width=1280,
        height=820,
        route_label="Route 1 (Hringvegur)",
    )

    print("Route map: return to keflavik")
    render_route_map(
        [
            Stop(1, "Jokulsarlon", *JOKULSARLON),
            Stop(2, "Vik", *VIK),
            Stop(3, "Reykjavik", *REYKJAVIK),
            Stop(4, "Blue Lagoon", 63.8792, -22.4443, optional=True),
            Stop(5, "Keflavik", *KEF),
        ],
        os.path.join(MAPS_DIR, "return_to_keflavik_route.png"),
        width=1280,
        height=900,
        route_label="Route 1 (Hringvegur) and connecting roads",
    )


def main():
    os.makedirs(MAPS_DIR, exist_ok=True)
    build_pin_maps()
    build_cluster_maps()
    build_route_maps()
    print("\nAll maps generated in", MAPS_DIR)


if __name__ == "__main__":
    sys.exit(main())
