"""One-off exploration helper: list candidate images per Commons category
with license + dimension info, to help hand-pick good source photos.
Not part of the main build pipeline.
"""
import sys

from wikimedia_utils import get_image_info, is_reusable_license, polite_sleep
import requests

API_URL = "https://commons.wikimedia.org/w/api.php"
HEADERS = {"User-Agent": "TomAndPamIcelandGuide/1.0 (research)"}


def cat_members(cat, limit=15):
    params = {
        "action": "query",
        "format": "json",
        "list": "categorymembers",
        "cmtitle": f"Category:{cat}",
        "cmnamespace": 6,
        "cmlimit": limit,
    }
    r = requests.get(API_URL, params=params, headers=HEADERS, timeout=20).json()
    return [m["title"] for m in r.get("query", {}).get("categorymembers", [])]


def main():
    cat = sys.argv[1]
    limit = int(sys.argv[2]) if len(sys.argv) > 2 else 12
    titles = cat_members(cat, limit)
    for t in titles:
        info = get_image_info(t)
        polite_sleep(1.2)
        if not info:
            continue
        ok = "OK" if is_reusable_license(info.license_short_name) else "no"
        orient = "landscape" if info.width >= info.height else "portrait"
        print(f"{ok:3} {orient:9} {info.width}x{info.height}  {info.license_short_name:20}  {t}")


if __name__ == "__main__":
    main()
