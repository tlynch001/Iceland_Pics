"""Main build script: assembles Tom & Pam's Iceland Adventure presentation
from the JSON data files and the pre-generated photos/maps, using the
composite slide builders in deck_helpers.py.

Run:
    python3 scripts/build_presentation.py

Produces:
    output/Tom_and_Pam_Iceland_Adventure_2026.pptx
"""
from __future__ import annotations

import json
import os
import sys

from pptx import Presentation
from pptx.util import Inches, Pt

import deck_helpers as dh
import deck_theme as theme

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_ROOT = os.path.dirname(SCRIPT_DIR)
DATA_DIR = os.path.join(PROJECT_ROOT, "data")
OUTPUT_DIR = os.path.join(PROJECT_ROOT, "output")
OUTPUT_PPTX = os.path.join(OUTPUT_DIR, "Tom_and_Pam_Iceland_Adventure_2026.pptx")


def load_json(name):
    with open(os.path.join(DATA_DIR, name)) as f:
        return json.load(f)


def main():
    itinerary = load_json("itinerary.json")
    locations = {loc["slug"]: loc for loc in load_json("locations.json")}
    credits_data = load_json("image_credits.json")
    image_credits = credits_data["images"]

    days = {d["day_number"]: d for d in itinerary["days"]}

    prs = Presentation()
    prs.slide_width = theme.SLIDE_W
    prs.slide_height = theme.SLIDE_H

    slide_notes = []  # (slide_index_placeholder, notes_text) filled as we go

    def note(slide, text):
        slide.notes_slide.notes_text_frame.text = text

    # ---------------------------------------------------------------
    # 1. Cover
    # ---------------------------------------------------------------
    s = dh.cover_slide(
        prs,
        ["Tom & Pam's", "Iceland Adventure"],
        "September 8 - 18, 2026  \u2022  Reykjavik \u2022 the South Coast \u2022 the Glacier Lagoon",
        photo_slug="cover",
    )
    note(s, "Cover image: Jokulsarlon Glacier Lagoon at sunset (Hansueli Krapf, Wikimedia Commons, CC BY-SA 3.0). "
             "Full source list in image_credits.txt / the final Photo & Map Credits slide.")

    # ---------------------------------------------------------------
    # 2. How to use this guide
    # ---------------------------------------------------------------
    s = dh.how_to_use_slide(
        prs,
        [
            "This guide is built to work two ways: read it once at home to plan, then bring it along as a quick-reference roadbook each day.",
            "Each stop lists a typical visit time, walking distance, difficulty, and practical notes \u2013 enough to plan the day without over-scheduling it.",
            "Every major stop includes a small locator map. Route-day slides show the real driving route between stops, numbered in order.",
            "Blue \"Planned\" pills mark confirmed itinerary stops. Green \"Optional\" pills mark choices \u2013 the Golden Circle day, Kvernufoss, the Blue Lagoon, and the two flexible days.",
            "Seasonal or weather-dependent details (boat tours, lagoon hours, road conditions) are flagged for a quick recheck close to the trip \u2013 September in Iceland can shift week to week.",
            "Safety notes are called out directly on the slides where they matter most \u2013 Reynisfjara and Dyrholaey especially deserve a careful read.",
        ],
    )
    note(s, "Design notes: 16:9 widescreen, Aptos font family, deep charcoal / slate blue / glacier blue / moss palette. "
             "Source research notes are in data/sources.json.")

    # ---------------------------------------------------------------
    # 3. Trip-at-a-glance itinerary
    # ---------------------------------------------------------------
    s = dh.itinerary_table_slide(prs, itinerary["days"])
    hotel_lines = "; ".join(f"{h['region']}: {h['nights']} nights ({h['options'][0]})" for h in itinerary["hotels"])
    note(s, f"Hotel plan (planning reference, reconfirm before travel): {hotel_lines}. "
             "Golden Circle on Day 3 is an optional alternative to a relaxed Reykjavik day; Sep 13 and Sep 16 are intentionally flexible.")

    # ---------------------------------------------------------------
    # 4. Iceland route overview map
    # ---------------------------------------------------------------
    s = dh.route_map_slide(
        prs,
        "Iceland Route Overview",
        "The whole trip in one loop: out along the south coast to the glacier lagoon, then back the same way",
        "overview_route",
        [
            {"number": 1, "name": "Keflavik \u2013 arrival & departure"},
            {"number": 2, "name": "Reykjavik \u2013 2 nights"},
            {"number": 3, "name": "Vik \u2013 3 nights"},
            {"number": 4, "name": "Jokulsarlon area \u2013 3 nights"},
            {"number": 5, "name": "Keflavik \u2013 1 night before the flight home"},
        ],
        note="The south coast is a there-and-back drive on Route 1 (Hringvegur), not a full ring-road loop \u2013 the return trip retraces the outbound road. Total one-way distance Reykjavik-to-Jokulsarlon is roughly 235 miles (380 km).",
    )
    note(s, "Route line generated from OSRM road routing over OpenStreetMap data; see scripts/generate_maps.py.")

    # ---------------------------------------------------------------
    # 5. Practical September travel notes
    # ---------------------------------------------------------------
    s = dh.bullet_slide(
        prs,
        "Practical September Travel Notes",
        [
            "Weather is genuinely variable \u2013 sun, wind, and rain can all happen in the same day. Pack layers and a real waterproof outer shell.",
            "Daylight is shorter than summer but still generous: roughly 11-13 hours across the trip, shrinking day by day.",
            "Temperatures typically run cool, roughly 40-50\u00b0F (4-10\u00b0C) \u2013 bring a warm layer for evenings and waterfalls.",
            "Northern lights are possible on clear, dark nights this time of year, but never guaranteed \u2013 treat any sighting as a bonus.",
            "Puffin season is ending or already over by September; don't plan around seeing one.",
            "Check road.is and safetravel.is each morning \u2013 conditions on mountain and coastal roads can change quickly.",
            "Rental-car basics: full tank pickup/return, gravel-road and one-lane-bridge etiquette, and F-roads are off-limits for standard 2WD cars.",
        ],
        footer_note="These are general seasonal patterns, not a forecast \u2013 recheck vedur.is (Icelandic Met Office) close to the trip.",
    )
    note(s, "Sources: en.vedur.is (Icelandic Met Office), safetravel.is, road.is. See data/sources.json for full citations.")

    # ---------------------------------------------------------------
    # 6. Reykjavik section divider
    # ---------------------------------------------------------------
    s = dh.section_divider_slide(
        prs,
        "Reykjavik",
        "Day 2-3  \u2022  Arrival, an easy harbor walk, and a choice of day 3 plans",
        note="Overnight: Reykjavik, 2 nights",
        photo_slug="reykjavik_harbor",
    )
    note(s, "Hotel plan is a planning placeholder \u2013 pick any well-reviewed central Reykjavik hotel within walking distance of downtown.")

    # ---------------------------------------------------------------
    # 7. Reykjavik overview / harbor
    # ---------------------------------------------------------------
    loc = locations["reykjavik_harbor"]
    s = dh.location_slide(prs, loc, map_slug="reykjavik_harbor", focus=(0.5, 0.55))
    note(s, "Sources: visitreykjavik.is. Good first stop after an overnight flight \u2013 flat, easy, and close to most downtown hotels.")

    # ---------------------------------------------------------------
    # 8. Hallgrimskirkja
    # ---------------------------------------------------------------
    loc = locations["hallgrimskirkja"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.35))
    note(s, "Part of the Day 3 \"relaxed Reykjavik\" alternative to the Golden Circle. Sources: visitreykjavik.is.")

    # ---------------------------------------------------------------
    # 9. Reykjavik relaxed-day options
    # ---------------------------------------------------------------
    s = dh.flexible_day_slide(
        prs,
        "Reykjavik Relaxed-Day Options",
        "Day 3 alternative to the Golden Circle \u2013 a slower morning in the city",
        [
            {"name": "Hallgrimskirkja", "driving": "None \u2013 walk from downtown", "best_for": "Skyline views, architecture", "weather": "Good in any weather (indoor option)"},
            {"name": "Rainbow Street", "driving": "None \u2013 adjoins Hallgrimskirkja", "best_for": "Easy stroll, photos, shops", "weather": "Best in calm, dry weather"},
            {"name": "Sky Lagoon", "driving": "~10 min drive or taxi", "best_for": "Relaxing, scenic soak", "weather": "Good in most weather \u2013 it's a warm lagoon", "optional": True},
            {"name": "Harbor & coffee", "driving": "None \u2013 walk from downtown", "best_for": "Easy wandering, seafood, coffee", "weather": "Good in any weather"},
        ],
        map_slug="reykjavik_relaxed",
    )
    note(s, "This is the Day 3 alternative to the Golden Circle. Sky Lagoon requires advance booking; autumn hours are roughly 9 AM-10 PM (reconfirm before the trip). Source: sundlaugar.is / skylagoon.org.")

    # ---------------------------------------------------------------
    # 10. Optional Golden Circle section divider
    # ---------------------------------------------------------------
    s = dh.section_divider_slide(
        prs,
        "Optional Day Plan: The Golden Circle",
        "Day 3 alternative \u2013 Thingvellir, Geysir, and Gullfoss in a single loop",
        note="Not a confirmed part of the trip \u2013 choose this or the relaxed Reykjavik day",
        photo_slug="gullfoss",
    )
    note(s, "The Golden Circle is presented as a clearly optional choice, per the itinerary \u2013 it is not treated as confirmed.")

    # ---------------------------------------------------------------
    # 11. Golden Circle route map
    # ---------------------------------------------------------------
    s = dh.route_map_slide(
        prs,
        "Golden Circle Route",
        "A classic loop east of Reykjavik \u2013 roughly 4-6 hours with stops, 190 miles (300 km) round trip",
        "golden_circle_route",
        [
            {"number": 1, "name": "Reykjavik \u2013 start"},
            {"number": 2, "name": "Thingvellir National Park"},
            {"number": 3, "name": "Geysir Geothermal Area"},
            {"number": 4, "name": "Gullfoss"},
        ],
        note="Return to Reykjavik retraces the same road network. This entire day is optional \u2013 see the previous slide.",
        optional_day=True,
    )
    note(s, "Source: thingvellir.is, visiticeland.com. This day competes with the relaxed Reykjavik alternative on the itinerary \u2013 only one is needed.")

    # ---------------------------------------------------------------
    # 12. Thingvellir & Oxarafoss
    # ---------------------------------------------------------------
    loc = locations["thingvellir"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.5))
    note(s, "Combine with the short walk to Oxarafoss, a small waterfall inside the same rift valley (about 15-30 extra minutes). Source: thingvellir.is.")

    # ---------------------------------------------------------------
    # 13. Geysir
    # ---------------------------------------------------------------
    loc = locations["geysir"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.5))
    note(s, "Strokkur is the reliable performer here; the historic Great Geysir itself erupts far less predictably. Source: visiticeland.com.")

    # ---------------------------------------------------------------
    # 14. Gullfoss
    # ---------------------------------------------------------------
    loc = locations["gullfoss"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.45))
    note(s, "Last stop on the Golden Circle loop before returning to Reykjavik. Source: visiticeland.com.")

    # ---------------------------------------------------------------
    # 15. South Coast section divider
    # ---------------------------------------------------------------
    s = dh.section_divider_slide(
        prs,
        "The South Coast",
        "Day 4-6  \u2022  Waterfalls on the drive to Vik, then black-sand coastline and a flexible day",
        note="Overnight: Vik, 3 nights (Hotel Katla by Keahotels or Hotel Vik i Myrdal)",
        photo_slug="reynisfjara",
    )
    note(s, "Hotel names are known lodging possibilities to check availability against \u2013 not a confirmed booking.")

    # ---------------------------------------------------------------
    # 16. Reykjavik-to-Vik driving-day map
    # ---------------------------------------------------------------
    s = dh.route_map_slide(
        prs,
        "Reykjavik to Vik",
        "Day 4  \u2022  Route 1 south coast drive with three (or four) waterfall stops, about 120 miles (195 km) total",
        "reykjavik_to_vik_route",
        [
            {"number": 1, "name": "Reykjavik \u2013 depart"},
            {"number": 2, "name": "Seljalandsfoss & Gljufrabui"},
            {"number": 3, "name": "Skogafoss"},
            {"number": 4, "name": "Kvernufoss", "optional": True},
            {"number": 5, "name": "Vik \u2013 overnight"},
        ],
        note="Gljufrabui is a 5-minute walk from the Seljalandsfoss parking area. Kvernufoss is a short detour near Skogafoss.",
    )
    note(s, "Driving time without stops is about 2.5 hours; with all four waterfalls, plan a relaxed 5-7 hour day.")

    # ---------------------------------------------------------------
    # 17-20. Waterfalls
    # ---------------------------------------------------------------
    loc = locations["seljalandsfoss"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.4))
    note(s, "Bring a real waterproof layer \u2013 the loop behind the falls guarantees a soaking in any wind. Source: south.is.")

    loc = locations["gljufrabui"]
    s = dh.location_slide(prs, loc, focus=(0.45, 0.4))
    note(s, "Easy to miss \u2013 it's tucked behind a rock face a short walk north of the Seljalandsfoss car park. Source: south.is.")

    loc = locations["skogafoss"]
    s = dh.location_slide(prs, loc, map_slug="skogafoss", focus=(0.5, 0.42))
    note(s, "The staircase to the top is optional but gives a great coastal-plain view. Source: south.is.")

    loc = locations["kvernufoss"]
    s = dh.location_slide(prs, loc, map_slug="skogafoss", focus=(0.5, 0.32))
    note(s, "Optional add-on near Skogafoss \u2013 park at the Skogar Museum and walk east along the river. Source: south.is.")

    # ---------------------------------------------------------------
    # 21. Vik-area map & village
    # ---------------------------------------------------------------
    s = dh.route_map_slide(
        prs,
        "Vik Area Overview",
        "Home base for 3 nights \u2013 Reynisfjara and Dyrholaey are short drives away; the flexible-day options sit further inland",
        "vik_area",
        [
            {"number": 1, "name": "Vik i Myrdal \u2013 overnight base"},
            {"number": 2, "name": "Reynisfjara"},
            {"number": 3, "name": "Dyrholaey"},
            {"number": 4, "name": "Thakgil", "optional": True},
            {"number": 5, "name": "Reynisfjall", "optional": True},
            {"number": 6, "name": "Hjorleifshofdi", "optional": True},
        ],
        note="Vik is Iceland's southernmost village \u2013 a compact, walkable center with the white church on the hill as its landmark.",
    )
    note(s, "Lodging possibilities to check: Hotel Katla by Keahotels, Hotel Vik i Myrdal. Confirm current availability and rates directly with the property.")

    # ---------------------------------------------------------------
    # 22-23. Dyrholaey, Reynisfjara
    # ---------------------------------------------------------------
    loc = locations["dyrholaey"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.45))
    note(s, "Puffins nest here only roughly late April-August; none should be expected in September. Sources: south.is, perlan.is.")

    loc = locations["reynisfjara"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.55))
    note(s, "Read the safety bar on this slide carefully before visiting. Sources: safetravel.is, daytripsfromreykjavik.tours, grapevine.is (Feb 2026 erosion report).")

    # ---------------------------------------------------------------
    # 24. Flexible Vik day
    # ---------------------------------------------------------------
    s = dh.flexible_day_slide(
        prs,
        "Flexible Vik Day",
        "Day 6  \u2022  No fixed plan \u2013 pick what fits the weather and the mood",
        [
            {"name": "Thakgil", "driving": "30-40 min each way, gravel road", "best_for": "Quiet valley walk, calm scenery", "weather": "Best in calm, dry conditions \u2013 skip in poor weather", "optional": True},
            {"name": "Reynisfjall", "driving": "15-20 min, steep gravel road", "best_for": "Elevated photography over the coast", "weather": "Only in calm, clear, dry conditions", "optional": True},
            {"name": "Hjorleifshofdi", "driving": "20-25 min, partly gravel", "best_for": "A quiet, curious landmark; photography", "weather": "Fine for the base viewpoint in most weather", "optional": True},
            {"name": "Relax in Vik", "driving": "None", "best_for": "Rest, laundry, a slow café morning", "weather": "Always a good backup"},
        ],
    )
    note(s, "This day intentionally has no fixed schedule. See data/locations.json entries for thakgil, reynisfjall, hjorleifshofdi for full detail fields.")

    # ---------------------------------------------------------------
    # 25. Glacier region section divider
    # ---------------------------------------------------------------
    s = dh.section_divider_slide(
        prs,
        "The Glacier Region",
        "Day 7-9  \u2022  Jokulsarlon, Diamond Beach, and Skaftafell, with a flexible third day",
        note="Overnight: Jokulsarlon area, 3 nights (Hotel Jokulsarlon - Glacier Lagoon Hotel)",
        photo_slug="jokulsarlon",
        focus=(0.5, 0.72),
    )
    note(s, "Longest driving day of the trip getting here (~235 miles / 380 km from Reykjavik over two travel days); pace it comfortably.")

    # ---------------------------------------------------------------
    # 26. Vik-to-Jokulsarlon route map
    # ---------------------------------------------------------------
    s = dh.route_map_slide(
        prs,
        "Vik to Jokulsarlon",
        "Day 7  \u2022  A longer Route 1 drive east, about 110 miles (175 km) one-way",
        "vik_to_jokulsarlon_route",
        [
            {"number": 1, "name": "Vik \u2013 depart"},
            {"number": 2, "name": "Jokulsarlon Glacier Lagoon"},
            {"number": 3, "name": "Diamond Beach"},
        ],
        note="Skaftafell sits along this same stretch of Route 1 and is visited the next day (Day 8) rather than en route.",
    )
    note(s, "Driving time is roughly 2.5-3 hours without stops; plan a relaxed half-day with the lagoon and beach.")

    # ---------------------------------------------------------------
    # 27-29. Jokulsarlon, Diamond Beach, Skaftafell/Svartifoss
    # ---------------------------------------------------------------
    loc = locations["jokulsarlon"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.5))
    note(s, "Boat tours are seasonal and weather-dependent \u2013 confirm operating status close to the trip. Sources: icelagoon.is.")

    loc = locations["diamond_beach"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.55))
    note(s, "Just south of the Jokulsarlon bridge on Route 1 \u2013 easy to combine with the lagoon in one stop.")

    loc = locations["skaftafell_svartifoss"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.45))
    note(s, "Vatnajokull National Park visitor center; the Svartifoss trail is the classic hike here. Sources: vatnajokulsthjodgardur.is.")

    # ---------------------------------------------------------------
    # 30. Flexible glacier-region day
    # ---------------------------------------------------------------
    s = dh.flexible_day_slide(
        prs,
        "Flexible Glacier-Region Day",
        "Day 9  \u2022  A second, unhurried day near Jokulsarlon",
        [
            {"name": "Return to Diamond Beach", "driving": "5-10 min from most area hotels", "best_for": "Different light, different ice \u2013 changes daily", "weather": "Fine in most weather; skip in high wind"},
            {"name": "Additional Skaftafell walk", "driving": "20-30 min", "best_for": "A shorter loop than Svartifoss, or a repeat visit", "weather": "Best in calm, dry conditions"},
            {"name": "Photography morning or evening", "driving": "None required", "best_for": "Soft light at the lagoon or beach", "weather": "Overcast is often best for ice detail"},
            {"name": "Relax at the hotel", "driving": "None", "best_for": "Rest before the long drive west", "weather": "Always a good backup"},
        ],
        map_slug="glacier_flexible",
    )
    note(s, "No fixed schedule for this day \u2013 the point is to slow down after a long push east.")

    # ---------------------------------------------------------------
    # 31. Return-to-Keflavik route
    # ---------------------------------------------------------------
    s = dh.route_map_slide(
        prs,
        "Return to Keflavik",
        "Day 10  \u2022  The long drive back west, about 235 miles (380 km) \u2013 an early start pays off",
        "return_to_keflavik_route",
        [
            {"number": 1, "name": "Jokulsarlon area \u2013 depart"},
            {"number": 2, "name": "Vik \u2013 pass through"},
            {"number": 3, "name": "Reykjavik \u2013 pass through"},
            {"number": 4, "name": "Blue Lagoon", "optional": True},
            {"number": 5, "name": "Keflavik \u2013 overnight"},
        ],
        note="Overnight: Keflavik airport area, 1 night, for an easy departure the next morning.",
    )
    note(s, "This is the single longest drive of the trip \u2013 consider splitting stops or starting early. Blue Lagoon requires advance booking if included.")

    # ---------------------------------------------------------------
    # 32. Blue Lagoon option
    # ---------------------------------------------------------------
    loc = locations["blue_lagoon"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.55))
    note(s, "Book a timed entry well ahead \u2013 the Blue Lagoon regularly sells out, and the site has a history of temporary closures tied to Reykjanes volcanic activity. Source: bluelagoon.com.")

    # ---------------------------------------------------------------
    # 33. Driving, Weather & Safety Essentials
    # ---------------------------------------------------------------
    s = dh.bullet_slide(
        prs,
        "Driving, Weather & Safety Essentials",
        [
            ("Wind:", "Iceland's wind can be severe \u2013 hold car doors carefully and slow down in gusts."),
            ("Roads:", "One-lane bridges, gravel transitions, and sheep on the road are all normal on Route 1."),
            ("Photos:", "Never stop on the roadway for a photo \u2013 use a pull-off or parking area."),
            ("Daily check:", "Review road.is and safetravel.is each morning before driving."),
            ("Glaciers:", "Never walk on glacier ice without an authorized, equipped guide; keep back from unstable ice margins."),
            ("Waterfalls:", "Spray makes paths slick \u2013 waterproof outer layer and real tread on your shoes."),
            ("Emergency number:", "112 works nationwide for police, fire, and medical emergencies, and has an app with GPS location sharing."),
            ("Fuel:", "Many rural stations are pay-at-pump \u2013 a chip-and-PIN card is more reliable than a US swipe card."),
        ],
        two_column=True,
    )
    note(s, "Sources: safetravel.is, road.is, en.vedur.is. This slide intentionally consolidates safety and general driving guidance to keep total slide count reasonable.")

    # ---------------------------------------------------------------
    # 34. Final trip summary
    # ---------------------------------------------------------------
    s = dh.closing_slide(
        prs,
        "Have a Wonderful Trip",
        [
            "11 days, 4 overnight bases, and a pace built for two people \u2013 not a checklist.",
            "The two optional days (Golden Circle, Blue Lagoon) and two flexible days (Sep 13, Sep 16) are there to bend around weather and energy, not to be maximized.",
            "Recheck safetravel.is, road.is, and vedur.is in the days before departure \u2013 September conditions can shift quickly.",
            "Save the Reynisfjara and Dyrholaey safety notes for a re-read the morning of Day 5.",
            "Safe travels, Tom & Pam \u2013 enjoy Iceland.",
        ],
        photo_slug="diamond_beach",
    )
    note(s, "Closing image: Diamond Beach (Moyan Brenn, Wikimedia Commons, CC BY 2.0).")

    # ---------------------------------------------------------------
    # 35. Photo & Map credits
    # ---------------------------------------------------------------
    s = dh.credits_slide(
        prs,
        image_credits,
        "All maps: base tiles and road data \u00a9 OpenStreetMap contributors (openstreetmap.org/copyright), rendered via the staticmap Python library. "
        "Driving routes calculated with the OSRM routing engine over OpenStreetMap road data. Full URLs and access dates for every source are in data/sources.json and image_credits.txt.",
    )
    note(s, "This slide summarizes image_credits.txt; that file has the full page URLs for every photograph.")

    # ---------------------------------------------------------------
    # Footer / page numbers on every slide
    # ---------------------------------------------------------------
    total = len(prs.slides._sldIdLst)
    for i, slide in enumerate(prs.slides, start=1):
        theme.add_footer(slide, i, total)

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    prs.save(OUTPUT_PPTX)
    print(f"Saved {OUTPUT_PPTX} with {total} slides.")


if __name__ == "__main__":
    sys.exit(main())
