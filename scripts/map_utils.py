"""Map generation helpers built on OpenStreetMap tiles (via the `staticmap`
library) and the public OSRM demo routing API for realistic, road-following
driving routes.

All maps produced here carry an "(c) OpenStreetMap contributors" attribution
baked directly into the image, so every exported map is self-contained.
"""
from __future__ import annotations

import os
import time
from dataclasses import dataclass
from typing import List, Optional, Sequence, Tuple

import requests
from PIL import Image, ImageDraw, ImageFont
from staticmap import CircleMarker, Line, StaticMap

TILE_URL = "https://tile.openstreetmap.org/{z}/{x}/{y}.png"
TILE_HEADERS = {"User-Agent": "TomAndPamIcelandGuide/1.0 (educational travel-guide project)"}
OSRM_URL = "https://router.project-osrm.org/route/v1/driving/{coords}"

PALETTE = {
    "route": "#3a5a78",       # slate blue
    "route_optional": "#8a9aa5",  # soft gray, dashed feel via lighter tone
    "marker_fill": "#2f3b45",     # deep charcoal
    "marker_optional_fill": "#7c8b6f",  # moss accent for optional stops
    "marker_text": "#ffffff",
    "attribution_bg": "#ffffff",
    "attribution_text": "#333333",
}


def _font(size: int) -> ImageFont.FreeTypeFont:
    candidates = [
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    ]
    for path in candidates:
        if os.path.exists(path):
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


def add_attribution(img: Image.Image, extra: Optional[str] = None) -> Image.Image:
    """Bake a small OpenStreetMap attribution bar onto the bottom of a map."""
    draw = ImageDraw.Draw(img)
    text = "\u00a9 OpenStreetMap contributors"
    if extra:
        text = f"{text}  |  {extra}"
    font = _font(13)
    bbox = draw.textbbox((0, 0), text, font=font)
    text_w, text_h = bbox[2] - bbox[0], bbox[3] - bbox[1]
    pad = 5
    bar_h = text_h + pad * 2
    draw.rectangle(
        [0, img.height - bar_h, img.width, img.height],
        fill=(255, 255, 255, 235),
    )
    draw.text((8, img.height - bar_h + pad - bbox[1]), text, font=font, fill=PALETTE["attribution_text"])
    return img


def fetch_osrm_route(points: Sequence[Tuple[float, float]]) -> Optional[List[Tuple[float, float]]]:
    """Fetch a real road-following driving route for a sequence of
    (lat, lon) waypoints from the public OSRM demo server.

    Returns a list of (lon, lat) points along actual roads, or None if the
    routing service is unavailable (caller should fall back to straight
    segments between major-road waypoints only, never across open terrain).
    """
    coord_str = ";".join(f"{lon:.6f},{lat:.6f}" for lat, lon in points)
    url = OSRM_URL.format(coords=coord_str) + "?overview=full&geometries=geojson"
    for attempt in range(3):
        try:
            resp = requests.get(url, timeout=25)
            if resp.status_code == 200:
                data = resp.json()
                if data.get("code") == "Ok" and data.get("routes"):
                    geom = data["routes"][0]["geometry"]["coordinates"]
                    return [(lon, lat) for lon, lat in geom]
            time.sleep(2)
        except requests.exceptions.RequestException:
            time.sleep(2)
    return None


@dataclass
class Stop:
    number: Optional[int]
    name: str
    lat: float
    lon: float
    optional: bool = False


def render_location_pin_map(
    lat: float,
    lon: float,
    out_path: str,
    width: int = 900,
    height: int = 620,
    zoom: int = 12,
) -> str:
    """Render a single-marker locator map centered on (lat, lon)."""
    m = StaticMap(width, height, url_template=TILE_URL, headers=TILE_HEADERS)
    m.add_marker(CircleMarker((lon, lat), "#ffffff", 22))
    m.add_marker(CircleMarker((lon, lat), PALETTE["marker_fill"], 15))
    for attempt in range(3):
        try:
            img = m.render(zoom=zoom, center=(lon, lat))
            break
        except Exception:
            time.sleep(2)
    else:
        raise RuntimeError(f"Failed to render pin map for {lat},{lon}")
    img = img.convert("RGB")
    img = add_attribution(img)
    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    img.save(out_path, "PNG")
    return out_path


def render_route_map(
    stops: Sequence[Stop],
    out_path: str,
    width: int = 1280,
    height: int = 860,
    route_label: Optional[str] = None,
) -> str:
    """Render a numbered multi-stop driving-route map.

    Fetches a real road-following route via OSRM between consecutive stops
    (in the given order) and draws it as a single connected line, then
    overlays numbered circular markers for each stop. Optional stops are
    drawn in a muted moss tone and labelled "optional" in the legend text
    added by the caller (kept off the map image itself to stay uncluttered).
    """
    full_route: List[Tuple[float, float]] = []
    ok = True
    for i in range(len(stops) - 1):
        seg = fetch_osrm_route([(stops[i].lat, stops[i].lon), (stops[i + 1].lat, stops[i + 1].lon)])
        if seg is None:
            ok = False
            break
        if full_route and seg:
            seg = seg[1:]
        full_route.extend(seg)
        time.sleep(0.3)

    if not ok or not full_route:
        # Fall back to straight segments only between consecutive stops -
        # acceptable as an approximation since stops are chosen along the
        # same major road (Route 1 / connecting spur roads), never across
        # mountains or open water.
        full_route = [(s.lon, s.lat) for s in stops]

    m = StaticMap(
        width,
        height,
        padding_x=int(width * 0.12),
        padding_y=int(height * 0.12),
        url_template=TILE_URL,
        headers=TILE_HEADERS,
    )
    m.add_line(Line(full_route, PALETTE["route"], 5))

    for stop in stops:
        color = PALETTE["marker_optional_fill"] if stop.optional else PALETTE["marker_fill"]
        m.add_marker(CircleMarker((stop.lon, stop.lat), "#ffffff", 30))
        m.add_marker(CircleMarker((stop.lon, stop.lat), color, 24))

    for attempt in range(3):
        try:
            img = m.render()
            break
        except Exception:
            time.sleep(2)
    else:
        raise RuntimeError("Failed to render route map")

    img = img.convert("RGB")
    draw = ImageDraw.Draw(img)
    font = _font(20)

    def lonlat_to_tile(lon, lat, zoom):
        import math

        n = 2 ** zoom
        x = (lon + 180.0) / 360.0 * n
        lat_rad = math.radians(lat)
        y = (1.0 - math.log(math.tan(lat_rad) + 1.0 / math.cos(lat_rad)) / math.pi) / 2.0 * n
        return x, y

    for stop in stops:
        if stop.number is None:
            continue
        tx, ty = lonlat_to_tile(stop.lon, stop.lat, m.zoom)
        sx = width / 2 + (tx - m.x_center) * m.tile_size
        sy = height / 2 + (ty - m.y_center) * m.tile_size
        label = str(stop.number)
        bbox = draw.textbbox((0, 0), label, font=font)
        tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
        draw.text((sx - tw / 2 - bbox[0], sy - th / 2 - bbox[1]), label, font=font, fill=PALETTE["marker_text"])

    img = add_attribution(img, extra=route_label)
    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    img.save(out_path, "PNG")
    return out_path
