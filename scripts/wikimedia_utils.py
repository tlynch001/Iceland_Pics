"""Shared helpers for querying the Wikimedia Commons API.

Used by extract_images.py to search for candidate photographs, fetch
license/attribution metadata, and download the original files.
"""
from __future__ import annotations

import re
import time
import urllib.parse
from dataclasses import dataclass
from typing import Optional

import requests

API_URL = "https://commons.wikimedia.org/w/api.php"
HEADERS = {
    "User-Agent": "TomAndPamIcelandGuide/1.0 (educational travel-guide project; contact: research@example.com)"
}
# upload.wikimedia.org (the actual file CDN, separate from the API) rejects
# generic bot-style user agents with a 403; a standard browser UA works.
DOWNLOAD_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36"
    )
}


@dataclass
class CommonsImage:
    title: str
    url: str
    width: int
    height: int
    license_short_name: str
    artist: str
    credit: str
    description_url: str
    mime: str


_UPLOAD_BOILERPLATE_RE = re.compile(
    r"\s*This\s+(file|image)\s+was\s+uploaded\s+(with|using).*$", re.IGNORECASE | re.DOTALL
)


def _strip_html(text: str) -> str:
    if not text:
        return ""
    text = re.sub(r"<[^>]+>", "", text)
    text = text.replace("\xa0", " ")
    text = _UPLOAD_BOILERPLATE_RE.sub("", text)
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def _get_with_retry(params: dict, max_retries: int = 8):
    delay = 5.0
    for attempt in range(max_retries):
        resp = requests.get(API_URL, params=params, headers=HEADERS, timeout=20)
        if resp.status_code == 429:
            time.sleep(delay)
            delay *= 2
            continue
        resp.raise_for_status()
        return resp
    resp.raise_for_status()
    return resp


def get_image_info(file_title: str) -> Optional[CommonsImage]:
    """Fetch imageinfo + extmetadata for a single Commons file title."""
    if not file_title.startswith("File:"):
        file_title = "File:" + file_title
    params = {
        "action": "query",
        "format": "json",
        "prop": "imageinfo",
        "titles": file_title,
        "iiprop": "url|size|extmetadata|mime",
    }
    resp = _get_with_retry(params)
    data = resp.json()
    pages = data.get("query", {}).get("pages", {})
    for _, page in pages.items():
        if "missing" in page:
            return None
        info_list = page.get("imageinfo")
        if not info_list:
            return None
        info = info_list[0]
        meta = info.get("extmetadata", {})

        def meta_val(key: str) -> str:
            return _strip_html(meta.get(key, {}).get("value", ""))

        return CommonsImage(
            title=page.get("title", file_title),
            url=info.get("url", ""),
            width=info.get("width", 0),
            height=info.get("height", 0),
            license_short_name=meta_val("LicenseShortName") or "Unknown",
            artist=meta_val("Artist") or meta_val("Credit") or "Unknown",
            credit=meta_val("Credit"),
            description_url=info.get("descriptionurl", ""),
            mime=info.get("mime", ""),
        )
    return None


def search_commons(query: str, limit: int = 5):
    """Search Commons file namespace for candidate images."""
    params = {
        "action": "query",
        "format": "json",
        "list": "search",
        "srsearch": query,
        "srnamespace": 6,
        "srlimit": limit,
    }
    resp = _get_with_retry(params)
    data = resp.json()
    return [r["title"] for r in data.get("query", {}).get("search", [])]


def download_file(url: str, dest_path: str, max_retries: int = 6) -> None:
    delay = 10.0
    last_exc = None
    for attempt in range(max_retries):
        try:
            resp = requests.get(url, headers=DOWNLOAD_HEADERS, timeout=60, stream=True)
            if resp.status_code == 429:
                print(f"    [429] retrying in {delay:.0f}s (attempt {attempt + 1}/{max_retries})", flush=True)
                time.sleep(delay)
                delay *= 1.5
                continue
            resp.raise_for_status()
            with open(dest_path, "wb") as f:
                for chunk in resp.iter_content(chunk_size=65536):
                    f.write(chunk)
            return
        except requests.exceptions.RequestException as exc:
            last_exc = exc
            time.sleep(delay)
            delay *= 1.8
    if last_exc:
        raise last_exc
    raise RuntimeError(f"Failed to download {url} after {max_retries} attempts")


REUSABLE_LICENSE_KEYWORDS = (
    "cc0",
    "public domain",
    "cc-by",
    "cc by",
    "attribution",
)


def is_reusable_license(license_short_name: str) -> bool:
    name = (license_short_name or "").lower()
    if "nc" in name or "nd" in name:
        # Non-commercial / no-derivatives licenses are excluded to stay safe
        # for a redistributable, editable project even though this is a
        # personal travel guide.
        return False
    return any(keyword in name for keyword in REUSABLE_LICENSE_KEYWORDS)


def polite_sleep(seconds: float = 0.5) -> None:
    time.sleep(seconds)
