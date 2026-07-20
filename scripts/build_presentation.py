"""Main build script: assembles Tom & Pam's Iceland Adventure -- Anchor
Experience Edition -- from the JSON data files and the pre-generated
photos/maps, using the composite slide builders in deck_helpers.py.

This is the "entirely new deck" built from the Anchor Experience itinerary
redesign (see ANCHOR_EXPERIENCE_ITINERARY.md): every day is built around one
defining hike or place, with light supporting stops, rather than a checklist
of attractions. The Golden Circle is demoted to a clearly optional
alternative, an extra waterfall stop is dropped, and four new researched
anchor hikes (Reynisfjall Ridge Walk, Thakgil, Mulagljufur Canyon, and
Vestrahorn & Stokksnes) plus a new transfer-day anchor (Systrafoss &
Systravatn) are added.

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

    prs = Presentation()
    prs.slide_width = theme.SLIDE_W
    prs.slide_height = theme.SLIDE_H

    def note(slide, text):
        slide.notes_slide.notes_text_frame.text = text

    # ---------------------------------------------------------------
    # 1. Cover
    # ---------------------------------------------------------------
    s = dh.cover_slide(
        prs,
        ["Tom & Pam's", "Iceland Adventure"],
        "September 8 - 18, 2026  \u2022  The Anchor Experience Edition",
        photo_slug="cover",
    )
    note(s, "Cover image: Jokulsarlon Glacier Lagoon at sunset (Hansueli Krapf, Wikimedia Commons, CC BY-SA 3.0). "
             "This edition rebuilds the itinerary around one defining 'Anchor Experience' per day - see "
             "ANCHOR_EXPERIENCE_ITINERARY.md for the full research behind this redesign. "
             "Full photo/map source list in image_credits.txt / the final Photo & Map Credits slide.")

    # ---------------------------------------------------------------
    # 2. How to use this guide
    # ---------------------------------------------------------------
    s = dh.how_to_use_slide(
        prs,
        [
            "This guide is built to work two ways: read it once at home to plan, then bring it along as a quick-reference roadbook each day.",
            "Every day is built around one Anchor Experience - a single memorable hike or place - rather than a checklist of attractions. See the next slide for why.",
            "Each stop lists a typical visit time, walking distance, difficulty, and practical notes \u2013 enough to plan the day without over-scheduling it.",
            "Every major stop includes a small locator map. Route-day slides show the real driving route between stops, numbered in order.",
            "Blue \"Planned\" pills mark confirmed itinerary stops. Green \"Optional\" pills mark choices \u2013 the Golden Circle day, the two flexible-day anchor options, and the Blue Lagoon.",
            "Seasonal or weather-dependent details (boat tours, lagoon hours, road conditions) are flagged for a quick recheck close to the trip \u2013 September in Iceland can shift week to week.",
            "Safety notes are called out directly on the slides where they matter most \u2013 Reynisfjara and Dyrholaey especially deserve a careful read.",
        ],
    )
    note(s, "Design notes: 16:9 widescreen, Aptos font family, deep charcoal / slate blue / glacier blue / moss palette. "
             "Source research notes are in data/sources.json and ANCHOR_EXPERIENCE_ITINERARY.md.")

    # ---------------------------------------------------------------
    # 3. The Anchor Experience Approach (new philosophy slide)
    # ---------------------------------------------------------------
    s = dh.bullet_slide(
        prs,
        "The Anchor Experience Approach",
        [
            "This isn't a 'see everything' Iceland trip. Ten days, four overnight bases, and a pace built for two good walkers who'd rather spend four hours on one great trail than four hours at four roadside stops.",
            "Every day revolves around one Anchor Experience - a hike or place worth building the day around - with a few light supporting stops, not the other way around.",
            "Low crowds are strongly preferred. High crowds are accepted only for the truly iconic: Reynisfjara, Diamond Beach, and Jokulsarlon stay exactly as planned.",
            "One or two spectacular waterfalls are enough. Seljalandsfoss and Gljufrabui are the pairing that stays; a couple of others were quietly cut.",
            "Every hike recommended here was checked against a simple bar: 3-6 miles, moderate elevation is fine, well-marked, no scrambling, no ropes, no dangerous exposure, no river crossings requiring wading.",
            "The Golden Circle and the two flexible days are presented as real choices, not defaults - pick what fits the weather, the energy, and the mood that morning.",
        ],
        footer_note="Full research behind every hike - distance, elevation, difficulty, crowd level, and why it fits - is in ANCHOR_EXPERIENCE_ITINERARY.md.",
    )
    note(s, "This slide summarizes the itinerary-redesign rationale in ANCHOR_EXPERIENCE_ITINERARY.md, written 2026-07-20 in response to a request "
             "to move away from a checklist-style Iceland guide toward one Anchor Experience per day.")

    # ---------------------------------------------------------------
    # 4. Trip-at-a-glance itinerary
    # ---------------------------------------------------------------
    s = dh.itinerary_table_slide(prs, itinerary["days"])
    hotel_lines = "; ".join(f"{h['region']}: {h['nights']} nights ({h['options'][0]})" for h in itinerary["hotels"])
    note(s, f"Hotel plan (planning reference, reconfirm before travel): {hotel_lines}. "
             "Golden Circle on Day 3 is an optional alternative to the relaxed-Reykjavik Anchor day; Sep 13 and Sep 16 each present two Anchor "
             "Experience choices rather than a fixed plan.")

    # ---------------------------------------------------------------
    # 5. Iceland route overview map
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
    # 6. Practical September travel notes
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
    # 7. Reykjavik section divider
    # ---------------------------------------------------------------
    s = dh.section_divider_slide(
        prs,
        "Reykjavik",
        "Day 2-3  \u2022  Arrival, an easy harbor walk, and the relaxed-day Anchor Experience",
        note="Overnight: Reykjavik, 2 nights",
        photo_slug="reykjavik_harbor",
    )
    note(s, "Hotel plan is a planning placeholder \u2013 pick any well-reviewed central Reykjavik hotel within walking distance of downtown.")

    # ---------------------------------------------------------------
    # 8. Reykjavik overview / harbor
    # ---------------------------------------------------------------
    loc = locations["reykjavik_harbor"]
    s = dh.location_slide(prs, loc, map_slug="reykjavik_harbor", focus=(0.5, 0.55))
    note(s, "Sources: visitreykjavik.is. Good first stop after an overnight flight \u2013 flat, easy, and close to most downtown hotels.")

    # ---------------------------------------------------------------
    # 9. Hallgrimskirkja
    # ---------------------------------------------------------------
    loc = locations["hallgrimskirkja"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.35))
    note(s, "Part of the Day 3 relaxed-Reykjavik Anchor Experience. Sources: visitreykjavik.is.")

    # ---------------------------------------------------------------
    # 10. Reykjavik Relaxed Day - the Anchor Experience
    # ---------------------------------------------------------------
    s = dh.flexible_day_slide(
        prs,
        "Reykjavik Relaxed Day \u2013 The Anchor Experience",
        "Day 3  \u2022  A slower morning in the city, chosen over the Golden Circle checklist day",
        [
            {"name": "Hallgrimskirkja", "driving": "None \u2013 walk from downtown", "best_for": "Skyline views, architecture", "weather": "Good in any weather (indoor option)"},
            {"name": "Rainbow Street", "driving": "None \u2013 adjoins Hallgrimskirkja", "best_for": "Easy stroll, photos, shops", "weather": "Best in calm, dry weather"},
            {"name": "Sky Lagoon", "driving": "~10 min drive or taxi", "best_for": "Relaxing, scenic soak", "weather": "Good in most weather \u2013 it's a warm lagoon", "optional": True},
            {"name": "Harbor & coffee", "driving": "None \u2013 walk from downtown", "best_for": "Easy wandering, seafood, coffee", "weather": "Good in any weather"},
        ],
        map_slug="reykjavik_relaxed",
    )
    note(s, "This is now the Day 3 default plan, not just an alternative - see 'The Anchor Experience Approach' slide for why the Golden Circle was "
             "demoted to an optional choice rather than the default. Sky Lagoon requires advance booking; autumn hours are roughly 9 AM-10 PM "
             "(reconfirm before the trip). Source: sundlaugar.is / skylagoon.org.")

    # ---------------------------------------------------------------
    # 11. Golden Circle section divider (optional, lower-priority)
    # ---------------------------------------------------------------
    s = dh.section_divider_slide(
        prs,
        "Optional Day Plan: The Golden Circle",
        "Day 3 alternative \u2013 Thingvellir, Geysir, and Gullfoss in a single loop",
        note="A classic checklist day, not the trip's default plan \u2013 see it as a fine option, but the relaxed Reykjavik day is the better match for this trip's style",
        photo_slug="gullfoss",
    )
    note(s, "The Golden Circle is presented as a clearly optional, lower-priority alternative, consistent with the Anchor Experience philosophy: it's a "
             "classic tourist loop rather than a hike-to-somewhere-special day. It is not treated as confirmed.")

    # ---------------------------------------------------------------
    # 12. Golden Circle route map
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
    note(s, "Source: thingvellir.is, visiticeland.com. This day competes with the relaxed Reykjavik Anchor Experience on the itinerary \u2013 only one is needed.")

    # ---------------------------------------------------------------
    # 13. Thingvellir & Oxarafoss
    # ---------------------------------------------------------------
    loc = locations["thingvellir"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.5))
    note(s, "Combine with the short walk to Oxarafoss, a small waterfall inside the same rift valley (about 15-30 extra minutes). Source: thingvellir.is.")

    # ---------------------------------------------------------------
    # 14. Geysir
    # ---------------------------------------------------------------
    loc = locations["geysir"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.5))
    note(s, "Strokkur is the reliable performer here; the historic Great Geysir itself erupts far less predictably. Source: visiticeland.com.")

    # ---------------------------------------------------------------
    # 15. Gullfoss
    # ---------------------------------------------------------------
    loc = locations["gullfoss"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.45))
    note(s, "Last stop on the Golden Circle loop before returning to Reykjavik. Source: visiticeland.com.")

    # ---------------------------------------------------------------
    # 16. South Coast section divider
    # ---------------------------------------------------------------
    s = dh.section_divider_slide(
        prs,
        "The South Coast",
        "Day 4-6  \u2022  One waterfall pairing, a ridge-walk Anchor, and a flexible-day hike near Vik",
        note="Overnight: Vik, 3 nights (Hotel Katla by Keahotels or Hotel Vik i Myrdal)",
        photo_slug="reynisfjara",
    )
    note(s, "Hotel names are known lodging possibilities to check availability against \u2013 not a confirmed booking.")

    # ---------------------------------------------------------------
    # 17. Reykjavik-to-Vik driving-day map
    # ---------------------------------------------------------------
    s = dh.route_map_slide(
        prs,
        "Reykjavik to Vik",
        "Day 4  \u2022  Route 1 south coast drive via the one waterfall pairing, about 120 miles (195 km) total",
        "reykjavik_to_vik_route",
        [
            {"number": 1, "name": "Reykjavik \u2013 depart"},
            {"number": 2, "name": "Seljalandsfoss & Gljufrabui"},
            {"number": 3, "name": "Skogafoss", "optional": True},
            {"number": 4, "name": "Vik \u2013 overnight"},
        ],
        note="Seljalandsfoss and Gljufrabui are five minutes apart and together are the trip's 'one or two spectacular waterfalls.' Skogafoss is a quick optional pull-off, not a dedicated stop.",
    )
    note(s, "Driving time without stops is about 2.5 hours; with the waterfall pairing and a quick Skogafoss stop, plan a relaxed 4-5 hour day. "
             "Kvernufoss, an extra waterfall near Skogafoss, was cut in the Anchor Experience redesign - see ANCHOR_EXPERIENCE_ITINERARY.md.")

    # ---------------------------------------------------------------
    # 18. Seljalandsfoss & Gljufrabui - the one waterfall pairing (Anchor)
    # ---------------------------------------------------------------
    seljalandsfoss_pairing = dict(locations["seljalandsfoss"])
    seljalandsfoss_pairing.update({
        "name": "Seljalandsfoss & Gljufrabui",
        "itinerary_day": "Day 4 - Sep 11 (Anchor: the one waterfall pairing)",
        "description": "Two waterfalls five minutes apart: Seljalandsfoss, a 60-meter curtain you can walk around, and Gljufrabui, a hidden falls in a narrow, mossy canyon just north.",
        "why_visit": "This is the trip's 'one or two spectacular waterfalls' \u2013 the grand walk-around plus a quieter hidden-canyon payoff, without a full day of waterfall-hopping.",
        "visit_time": "Typical visit: 60-90 minutes for both",
        "walking_distance": "About 0.5 mile round trip at Seljalandsfoss, plus 0.3 mile to Gljufrabui with a stepping-stone stream crossing",
        "difficulty": "Easy, but slippery in the mist at both",
        "parking": "Shared paid lot; Gljufrabui is a short walk north along the base of the cliff",
        "restrooms": "Available at the shared visitor facilities",
        "safety": "Both paths are wet and slick \u2013 a waterproof jacket is nearly essential, and reaching Gljufrabui usually means wet feet.",
        "photography": "Seljalandsfoss: the behind-the-falls angle. Gljufrabui: the light shaft through the canyon opening above the falls.",
    })
    s = dh.location_slide(prs, seljalandsfoss_pairing, photo_slug="seljalandsfoss", map_slug="seljalandsfoss", focus=(0.5, 0.4))
    note(s, "Gljufrabui photo credit: Jakub Ha\u0142un, Wikimedia Commons, CC BY 4.0 (see gljufrabui in image_credits.txt); the photo shown here is Seljalandsfoss, "
             "with Gljufrabui described in the panel text since the two are treated as one paired Anchor Experience. Source: south.is.")

    # ---------------------------------------------------------------
    # 19. Reynisfjall Ridge Walk (Anchor)
    # ---------------------------------------------------------------
    loc = locations["reynisfjall"]
    s = dh.location_slide(prs, loc, focus=(0.42, 0.55))
    note(s, "New Anchor Experience for Day 5, replacing a beach-level-only day: an elevated, uncrowded hike over Reynisfjara, the sea stacks, and Dyrholaey. "
             "Check the morning wind forecast \u2013 the clifftop sections are narrow and exposed in gusts. Sources: alltrails.com, reynisfjarabeach.org, horizonrando.fr.")

    # ---------------------------------------------------------------
    # 20. Reynisfjara (iconic, kept)
    # ---------------------------------------------------------------
    loc = locations["reynisfjara"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.55))
    note(s, "Kept exactly as planned despite the crowds \u2013 this is one of the trip's explicitly iconic exceptions to the low-crowd preference. "
             "Read the safety bar on this slide carefully before visiting. Sources: safetravel.is, daytripsfromreykjavik.tours, grapevine.is (Feb 2026 erosion report).")

    # ---------------------------------------------------------------
    # 21. Dyrholaey (supporting stop)
    # ---------------------------------------------------------------
    loc = locations["dyrholaey"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.45))
    note(s, "A short supporting stop after the Reynisfjall Ridge Walk and Reynisfjara, not a dedicated Anchor day. "
             "Puffins nest here only roughly late April-August; none should be expected in September. Sources: south.is, perlan.is.")

    # ---------------------------------------------------------------
    # 22. Flexible Vik Day - Anchor choice: Thakgil vs Hjorleifshofdi
    # ---------------------------------------------------------------
    s = dh.flexible_day_slide(
        prs,
        "Flexible Vik Day \u2013 Anchor Experience Choice",
        "Day 6  \u2022  Two researched Anchor options \u2013 pick one, or simply rest",
        [
            {"name": "Thakgil (Anchor option A)", "driving": "30-40 min each way, rough gravel road", "best_for": "The fuller, more dramatic hidden-valley hike \u2013 moss-walled ravines and a short canyon walk to a waterfall", "weather": "Best in calm, dry conditions \u2013 skip in poor weather"},
            {"name": "Hjorleifshofdi (Anchor option B)", "driving": "20-25 min, partly gravel", "best_for": "The shorter, starker option \u2013 a lone sea-cliff monolith on the black sand plain, with a Viking-legend summit", "weather": "Fine in most weather for the marked route"},
            {"name": "Relax in Vik", "driving": "None", "best_for": "Rest, laundry, a slow cafe morning", "weather": "Always a good backup"},
        ],
        map_slug="vik_flexible",
    )
    note(s, "Both options were researched against the trip's hiking-style bar (3-6 miles, no scrambling, no ropes, no exposure, no river fords) and are "
             "detailed on the next two slides. Full comparison in ANCHOR_EXPERIENCE_ITINERARY.md. Reynisfjall (Day 5) remains available as a repeat if weather was poor that day.")

    # ---------------------------------------------------------------
    # 23. Thakgil (Anchor option A)
    # ---------------------------------------------------------------
    loc = locations["thakgil"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.5))
    note(s, "The fuller of the two Day 6 Anchor choices: the easy Blue Trail loop plus a short walk into the Remundargil canyon to a waterfall. "
             "Skip Thakgil's longer Purple/Red/Yellow trails (12-18 km, exposed ridges, a possible river crossing) \u2013 they don't fit this trip's hiking style. "
             "Sources: thephotohikes.com, epiciceland.net, iceland-dream.com.")

    # ---------------------------------------------------------------
    # 24. Hjorleifshofdi (Anchor option B)
    # ---------------------------------------------------------------
    loc = locations["hjorleifshofdi"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.42))
    note(s, "The shorter, starker of the two Day 6 Anchor choices \u2013 pair with a walk out onto the black sand plain for a fuller half-day. "
             "Sources: alltrails.com, fernwehmotive.de, guidetoiceland.is.")

    # ---------------------------------------------------------------
    # 25. Glacier region section divider
    # ---------------------------------------------------------------
    s = dh.section_divider_slide(
        prs,
        "The Glacier Region",
        "Day 7-9  \u2022  A real Anchor on the transfer day, the one waterfall worth keeping, and a big flexible-day choice",
        note="Overnight: Jokulsarlon area, 3 nights (Hotel Jokulsarlon - Glacier Lagoon Hotel)",
        photo_slug="jokulsarlon",
        focus=(0.5, 0.72),
    )
    note(s, "Longest driving day of the trip getting here (~235 miles / 380 km from Reykjavik over two travel days); pace it comfortably.")

    # ---------------------------------------------------------------
    # 26. Vik-to-Jokulsarlon-region route map (via Systrafoss & Systravatn)
    # ---------------------------------------------------------------
    s = dh.route_map_slide(
        prs,
        "Vik to the Glacier Region",
        "Day 7  \u2022  A longer Route 1 drive east, now with a real Anchor Experience along the way",
        "vik_to_jokulsarlon_route",
        [
            {"number": 1, "name": "Vik \u2013 depart"},
            {"number": 2, "name": "Systrafoss & Systravatn"},
            {"number": 3, "name": "Fjadrargljufur Canyon", "optional": True},
            {"number": 4, "name": "Jokulsarlon Glacier Lagoon"},
            {"number": 5, "name": "Diamond Beach"},
        ],
        note="A brief stop at Kirkjugolf (10 minutes) and a roadside photo pull-off at Lomagnupur (viewpoint only \u2013 do not attempt its summit trail) are easy additions along the same stretch.",
    )
    note(s, "Driving time is roughly 2.5-3 hours without stops. The Systrafoss & Systravatn loop turns this transfer day into a real walk instead of a pure "
             "drive - see the next slide. Fjadrargljufur is a popular 20-30 minute rim walk if there's time. Sources: komoot.com, alltrails.com, iceland.org.")

    # ---------------------------------------------------------------
    # 27. Systrafoss & Systravatn Loop (Anchor)
    # ---------------------------------------------------------------
    loc = locations["systrafoss_systravatn"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.35))
    note(s, "New Anchor Experience for the Vik-to-glacier-region transfer day, turning a gas-and-coffee stop into a real walk. Skip the connected route "
             "onward to Systrastapi rock \u2013 it requires wading a river crossing and a rope-assisted climb. Sources: komoot.com, alltrails.com, guidetoiceland.is.")

    # ---------------------------------------------------------------
    # 28. Svartifoss - Sjonarnipa Loop (Anchor)
    # ---------------------------------------------------------------
    loc = locations["skaftafell_svartifoss"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.45))
    note(s, "The one waterfall worth keeping on this trip, precisely because the official S6 trail continues past the crowd to a real Skaftafellsjokull "
             "glacier viewpoint. A slightly shorter backup (route S2, 5.8 km/3.6 mi) ends at an old turf farmhouse instead - a good option if weather or "
             "energy calls for something a bit shorter. Sources: vatnajokulsthjodgardur.is, visitvatnajokull.is.")

    # ---------------------------------------------------------------
    # 29. Jokulsarlon (iconic, kept)
    # ---------------------------------------------------------------
    loc = locations["jokulsarlon"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.5))
    note(s, "Kept exactly as planned \u2013 one of the trip's explicitly iconic exceptions to the low-crowd preference. Boat tours are seasonal and "
             "weather-dependent \u2013 confirm operating status close to the trip. Sources: icelagoon.is.")

    # ---------------------------------------------------------------
    # 30. Diamond Beach (iconic, kept)
    # ---------------------------------------------------------------
    loc = locations["diamond_beach"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.55))
    note(s, "Kept exactly as planned \u2013 the other explicitly iconic exception. Just south of the Jokulsarlon bridge on Route 1 \u2013 easy to combine "
             "with the lagoon in one stop.")

    # ---------------------------------------------------------------
    # 31. Flexible Glacier-Region Day - Anchor choice: Mulagljufur vs Vestrahorn
    # ---------------------------------------------------------------
    s = dh.flexible_day_slide(
        prs,
        "Flexible Glacier Day \u2013 Anchor Choice",
        "Day 9  \u2022  Two researched Anchor options, both named directly in the trip's own 'good anchor' examples",
        [
            {"name": "Mulagljufur Canyon (Anchor option A)", "driving": "15-20 min from the Jokulsarlon-area hotels", "best_for": "The closer, more solitary canyon-and-waterfall hike \u2013 turn back at Hangandifoss rather than the more exposed upper viewpoints", "weather": "Best in dry weather \u2013 the small creek crossing runs higher after rain"},
            {"name": "Vestrahorn & Stokksnes (Anchor option B)", "driving": "1.5-2 hours each way via Hofn \u2013 a full-day extension", "best_for": "The single most dramatic mountain-and-coast view on the trip \u2013 an easy beach/coastal walk once there", "weather": "Calm, clear weather is best for the classic mountain reflection"},
            {"name": "Bigger stretch option: Baejarstadarskogur", "driving": "None once at Skaftafell", "best_for": "A long, remote wilderness-valley walk (~9.5 mi round trip) \u2013 beyond this trip's ideal hike length, so a backup, not the default", "weather": "Only on a settled, dry forecast"},
        ],
        map_slug="glacier_flexible",
    )
    note(s, "Both primary options were named directly among the trip's own 'good anchor experience' examples. Full comparison in "
             "ANCHOR_EXPERIENCE_ITINERARY.md. Returning to Diamond Beach for different light, or simply relaxing at the hotel, are always legitimate choices too.")

    # ---------------------------------------------------------------
    # 32. Mulagljufur Canyon (Anchor option A)
    # ---------------------------------------------------------------
    loc = locations["mulagljufur"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.45))
    note(s, "The closer of the two Day 9 Anchor choices, about 15-20 minutes from the Jokulsarlon-area hotels. Treat Hangandifoss waterfall as the "
             "turnaround point rather than continuing to the more exposed upper viewpoints. Sources: alltrails.com, dreamyadventurers.com, guidetoiceland.is.")

    # ---------------------------------------------------------------
    # 33. Vestrahorn & Stokksnes (Anchor option B)
    # ---------------------------------------------------------------
    loc = locations["vestrahorn"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.62))
    note(s, "The full-day-extension Day 9 Anchor choice, about 1.5-2 hours each way via Hofn. A small entrance fee (~1,100 ISK/person, 2026) is paid at "
             "the Viking Cafe, which also has trail maps for the beach and coastal loops. Sources: hertz.is, vestrahorn.is, planpackexplore.com.")

    # ---------------------------------------------------------------
    # 34. Return-to-Keflavik route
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
        note="Overnight: Keflavik airport area, 1 night, for an easy departure the next morning. No new hike is scheduled today - the drive itself is the day's focus, consistent with this trip's relaxed pacing.",
    )
    note(s, "This is the single longest drive of the trip \u2013 consider splitting stops or starting early. Blue Lagoon requires advance booking if included.")

    # ---------------------------------------------------------------
    # 35. Blue Lagoon option
    # ---------------------------------------------------------------
    loc = locations["blue_lagoon"]
    s = dh.location_slide(prs, loc, focus=(0.5, 0.55))
    note(s, "Book a timed entry well ahead \u2013 the Blue Lagoon regularly sells out, and the site has a history of temporary closures tied to Reykjanes volcanic activity. Source: bluelagoon.com.")

    # ---------------------------------------------------------------
    # 36. Driving, Weather & Safety Essentials
    # ---------------------------------------------------------------
    s = dh.bullet_slide(
        prs,
        "Driving, Weather & Safety Essentials",
        [
            ("Wind:", "Iceland's wind can be severe \u2013 hold car doors carefully and slow down in gusts."),
            ("Roads:", "One-lane bridges, gravel transitions, and sheep on the road are all normal on Route 1."),
            ("Photos:", "Never stop on the roadway for a photo \u2013 use a pull-off or parking area."),
            ("Daily check:", "Review road.is and safetravel.is each morning before driving."),
            ("Glaciers:", "Never walk on glacier ice without an authorized guide; keep back from unstable ice margins."),
            ("Waterfalls:", "Spray makes paths slick \u2013 waterproof outer layer and real tread on your shoes."),
            ("Hike turnarounds:", "Every Anchor Experience hike in this guide has a clear, comfortable turnaround point (e.g. Hangandifoss, not Mulagljufur's upper viewpoints) \u2013 use it if conditions feel off."),
            ("Emergency number:", "112 works nationwide for police, fire, and medical emergencies, and has an app with GPS location sharing."),
        ],
        two_column=True,
    )
    note(s, "Sources: safetravel.is, road.is, en.vedur.is. This slide intentionally consolidates safety and general driving guidance to keep total slide count reasonable.")

    # ---------------------------------------------------------------
    # 37. Final trip summary
    # ---------------------------------------------------------------
    s = dh.closing_slide(
        prs,
        "Have a Wonderful Trip",
        [
            "11 days, 4 overnight bases, and one Anchor Experience per day \u2013 not a checklist.",
            "The optional Golden Circle day and Blue Lagoon, and the two flexible-day Anchor choices (Sep 13, Sep 16), are there to bend around weather and energy, not to be maximized.",
            "Recheck safetravel.is, road.is, and vedur.is in the days before departure \u2013 September conditions can shift quickly.",
            "Save the Reynisfjara and Dyrholaey safety notes for a re-read the morning of Day 5, and remember every hike's recommended turnaround point.",
            "Safe travels, Tom & Pam \u2013 enjoy Iceland, one great trail at a time.",
        ],
        photo_slug="diamond_beach",
    )
    note(s, "Closing image: Diamond Beach (Moyan Brenn, Wikimedia Commons, CC BY 2.0).")

    # ---------------------------------------------------------------
    # 38. Photo & Map credits
    # ---------------------------------------------------------------
    s = dh.credits_slide(
        prs,
        image_credits,
        "All maps: base tiles and road data \u00a9 OpenStreetMap contributors (openstreetmap.org/copyright), rendered via the staticmap Python library. "
        "Driving routes calculated with the OSRM routing engine over OpenStreetMap road data. Full URLs and access dates for every source are in data/sources.json and image_credits.txt.",
    )
    note(s, "This slide summarizes image_credits.txt; that file has the full page URLs for every photograph. Research sources for the newly added "
             "Anchor Experience hikes are also listed in ANCHOR_EXPERIENCE_ITINERARY.md.")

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
